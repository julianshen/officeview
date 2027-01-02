/**
 * The client side of the §6.2 state machine: HELLO → MANIFEST → READY →
 * STREAM (RENEW)* → CLOSE, with resume after an abnormal drop (§10).
 *
 * Engine- and React-free; the socket comes from a `StreamClient` factory so
 * tests (and hosts) can supply their own. Guards (§7.1/§14): every received
 * message is size-checked against the 1 MiB fragment cap BEFORE reassembly
 * (close 4007), only frames for an issued, still-awaited request are admitted,
 * and unit requests are admitted against the 8-outstanding / 96 MiB caps.
 * Text requests (Stage 3a search/select/copy/a11y, `text()`) keep their own
 * pending map; their answers are checked by `text-wire.ts`. One print job
 * (Stage 3b, `print()`) runs at a time; its pages are checked by `print-wire.ts`.
 * A presenter's notes image (Stage 3c, `notes()`) is one NOTES_RASTER per
 * request, admitted only for that live, sent request.
 * Unit sends (R28) are held to the session's one send log (`unitBudget`), which
 * lives as long as the server sid: a first send waits, first in first out, for
 * room under UNIT_FIRST_CAP; a re-send for room under UNIT_RESEND_CAP; nothing
 * charged is sent while a `rate-limited` refusal blocks the log.
 */
import { PYTHON_NOTICE_CODE, PYTHON_READY_CODE, PYTHON_RUNNING_CODE, PYTHON_STATE_MESSAGE } from '../../core/python'
import { decodeAssets } from '../asset-wire'
import { FRAGMENT_CAP, HEADER_BYTES, Kind, Reassembler, REASSEMBLY_MS, type FrameResult } from '../frame'
import { validateManifest, type Manifest } from '../manifest'
import type { Asset } from '../ops'
import { decodeRasterBody, RASTER_WEBP_FEATURE, UNIT_RASTER_DECODED_CAP } from '../raster'
import { MEDIA_WIRE_LIMITS, parseMediaRefused, parseMediaShowOk, parseMediaStart, type MediaStart } from '../media-wire'
import { decodeShowMessage, MEDIA_ID, SHOW_PLAN_LIMITS } from '../show-plan'
import type { AllocationOwner, Lease } from '../../slideshow/types'
import type { StreamSource } from '../source'
import { decodeUnit } from '../unit'
import { decodeSheetOrder, LAYOUT_PART_BYTES, ORDER_LIMITS, type SheetOrder, type StreamSheetLayout } from '../sheet-wire'
import { closeName, SERVICE_RESTART, StreamSessionError, type StreamErrorCode } from './errors'
import { PRINT_JOB_MAX_BLOB_BYTES, PRINT_JOB_MAX_DECODED, PRINT_REFUSALS, printDecodedBound, printPage, printStart, type PrintedPage, type PrintRefusalCode } from './print-wire'
import { Admission, ASSET_ALLOWANCE, SESSION_TRANSIENT_BYTES, unitCost } from './reservation'
import { MediaSendLog } from './media-pacing'
import { UNIT_FIRST_CAP, UNIT_RESEND_CAP, UNIT_SPAN_MS, UnitSendLog, type UnitBudgetView } from './unit-budget'
import { SheetChannel, type DecodedTile, type TilesRequest, type TilesResult } from './sheet-channel'
import { admit, emptyTally, isTerminal, requestBody, SHEET_ORDER_TYPES, SHEET_SORT_TYPES, SORT_REFUSALS, TEXT_ANSWER_TYPES, TEXT_MESSAGE_BYTES, TEXT_REFUSALS, SHEET_TEXT_TYPES, textMessage, utf8Bytes, viewRefusal, type SortRefusalCode, type TextMessage, type TextRefusalCode, type TextRequest, type TextTally } from './text-wire'

export type { RemoteRange, TextMessage, TextRequest } from './text-wire'
export type { PrintedPage } from './print-wire'
export type { DecodedTile, TilesRequest, TilesResult } from './sheet-channel'

export type StreamClient = Pick<WebSocket, 'send' | 'close' | 'readyState' | 'addEventListener' | 'removeEventListener'> & { binaryType: BinaryType }
export type StreamClientFactory = (source: StreamSource) => StreamClient
export type UnitPayload =
  | { kind: 'raster'; w: number; h: number; png: Uint8Array }
  | { kind: 'commands'; ops: Uint8Array; assets: ReadonlyMap<number, Asset> }
/** A unit payload plus its admission lease: the consumer calls `release()`
 * once it has decoded/replayed the payload (idempotent). Until then the
 * request's §14 reservation stays charged. */
export type UnitLease = UnitPayload & { release(): void }
/** A checked notes image plus its admission lease (released once decoded; idempotent). */
export type NotesLease = { w: number; h: number; png: Uint8Array; release(): void }
/** A show reply's kind-6 payloads in arrival order, plus its admission lease (released once decoded; idempotent). */
export type ShowReply = { messages: Uint8Array[]; release(): void }
export type ShowMotion = 'full' | 'reduced'
/** What a show request needs besides its fields: the show workspace its retained payloads are charged to, and R16's hook. */
export interface ShowRequestOptions {
  /** Each completed message is leased here at its encoded bytes until `decodeBundle` or `release()` frees it (ruling 5). */
  workspace: AllocationOwner
  /** R16: called once per server-charged send. */
  onSend?: () => void
}
/** Manifest notices, plus 'face-missing', 'text-unavailable', 'resumed', 'unit-failed'. */
export type StreamNotice = { code: string; unit?: number }
export type SessionState = 'open' | 'resuming' | 'closed'
export interface SessionOptions {
  client?: StreamClientFactory
  /** Resolves to the missing face ids; unresolved at the READY deadline ⇒ all missing. */
  faces?: (m: Manifest) => Promise<string[]>
  signal?: AbortSignal
  onNotice?: (n: StreamNotice) => void
  onState?: (s: SessionState, error?: StreamSessionError) => void
  /** The monotonic ms clock of reassembly and request deadlines (tests); default performance.now. */
  now?: () => number
  /** Tightens a print job's held-blob ceiling (tests); it never rises past PRINT_JOB_MAX_BLOB_BYTES. */
  printMaxBlobBytes?: number
  /** Stage 4a (S4 §6.10): HELLO capabilities (`sheet-tiles@1`). Sent only when non-empty; a resume sends the same list. */
  features?: readonly string[]
}
export interface PrintOptions { signal?: AbortSignal; onProgress?(done: number, total: number): void }

/** READY must reach the server inside its 2 s window; hashing gets 1.5 s of it. */
export const READY_FACE_BUDGET_MS = 1500
const RESUME_BACKOFF_MS = [250, 500, 1000]
/** PRINT_RASTER encoded cap (§14; twin of the server's PRINT_ENCODED_CAP). */
const PRINT_ENCODED_CAP = 8 << 20
/** NOTES_RASTER encoded cap (§14; twin of the server's NOTES_ENCODED_CAP). */
const NOTES_ENCODED_CAP = 8 << 20
export const CAPS: Partial<Record<Kind, [encoded: number, decoded: number]>> = {
  [Kind.MANIFEST]: [256 << 10, 256 << 10], [Kind.ASSET_DEFINE]: [1 << 20, 8 << 20],
  [Kind.UNIT_RASTER]: [8 << 20, 64 << 20], [Kind.UNIT_COMMANDS]: [8 << 20, 8 << 20],
  [Kind.PRINT_RASTER]: [PRINT_ENCODED_CAP, 64 << 20],
  [Kind.NOTES_RASTER]: [NOTES_ENCODED_CAP, 64 << 20],
  // SHOW_PLAN (piece 4): one message ≤ 8 MiB encoded / 32 MiB decoded (parent §14); a bundle is several messages.
  [Kind.SHOW_PLAN]: [8 << 20, 32 << 20],
  // MEDIA_CHUNK (piece 5, D14): stored, so its decoded cap equals its encoded cap. No request expects one yet.
  [Kind.MEDIA_CHUNK]: [4 << 20, 4 << 20],
  // XLSX_TILE (Stage 4a): one 512² tile per message, ≤ 8 MiB encoded / 64 MiB decoded.
  [Kind.XLSX_TILE]: [8 << 20, 64 << 20],
}
/** The notes image (twins of server/src/notes.ts): exactly 720 × scale device px
 * wide, 1..NOTES_MAX_PX device px tall. */
const NOTES_WIDTH_CSS = 720, NOTES_MAX_PX = 8192
/** The decoded cap of the NOTES_RASTER of a declared `w × h` image (R10): the
 * u32 unit index and the 12-byte raster header plus the image's RGBA (a PNG of
 * text on white is far smaller; one that does not compress fails closed),
 * never over 64 MiB. */
export const notesBodyCap = (w: number, h: number) => Math.min(UNIT_RASTER_DECODED_CAP, 16 + w * h * 4)
/** The admission grant of a declared `w × h` notes image (R10), its true peak
 * as print's: the encoded bound (the body plus deflate/gzip slack, as
 * `unitCost`; `notes-start` declares no encoded size), at most the 8 MiB kind
 * cap, plus 2 × the decoded body (inflated chunks + their contiguous copy).
 * Over the 96 MiB aggregate (the tallest scale-2 images, ≈ 98 MiB) Admission
 * clamps it to the aggregate. */
export const notesGrant = (w: number, h: number) => {
  const body = notesBodyCap(w, h)
  return Math.min(NOTES_ENCODED_CAP, Math.ceil(body * 1.01) + 65536) + 2 * body
}
/** The refusal codes a notes request rejects with; any other is `policy-refused`. */
const NOTES_REFUSALS = new Set<StreamErrorCode>(['policy-refused', 'invalid-unit', 'rate-limited', 'session-rotated'])
/** The refusal codes a show request rejects with (server/src/ws.ts ShowErrorCode); any other is `policy-refused`.
 * `still`, `show-budget`, `show-limits`, `show-plan-timeout`: play the piece-3 still; `morph-fallback`: the fade. */
const SHOW_REFUSALS = new Set<StreamErrorCode>([...NOTES_REFUSALS, 'still', 'show-budget', 'show-limits', 'show-plan-timeout', 'morph-fallback'])
/** A `*-start` header is one text message ≤ 64 KiB (D1). */
const SHOW_START_BYTES = 64 << 10
/** A sent show request with no start yet fails after this (`now()`): the server's build has a 10 s
 * deadline (SHOW_PLAN_DEADLINE_MS) plus queueing and marking, and refuses `show-plan-timeout` itself. */
export const SHOW_REPLY_MS = 30_000
/** The most kind-6 messages a reply may declare (D1, D2): a plan, its entry frame and one asset per
 * layer; a track's frames; a Morph record and its assets (every side and `over` asset) or frames. */
const SHOW_MAX_MESSAGES = {
  plan: 2 + SHOW_PLAN_LIMITS.layers,
  track: SHOW_PLAN_LIMITS.trackFrames,
  morph: 1 + 3 * SHOW_PLAN_LIMITS.morphItems,
} as const
/** Per encoded message, the slack a retained reply may run past its declared decoded bytes (an
 * incompressible PNG is slightly larger than its RGBA). */
const SHOW_MESSAGE_SLACK = 65536
/**
 * The admission grant of a show reply declaring `decodedBytes` (D1): one message is in reassembly at
 * a time, so the grant is one message's true peak, as print's: its encoded bound (≤ the 8 MiB kind
 * cap) plus 2 × its decoded body (inflated chunks + their contiguous copy), the body at most the
 * 32 MiB kind-6 decoded cap. Controller ruling (Task 10 follow-up): it covers only the message in
 * flight — taken at its first fragment, released when it completes reassembly.
 */
export const showGrant = (decodedBytes: number) => showEncodedAllowance(decodedBytes) + 2 * Math.min(CAPS[Kind.SHOW_PLAN]![1], decodedBytes)
/** The grant's encoded part: the most encoded bytes one message of the reply may declare (enforced before buffering). */
export const showEncodedAllowance = (decodedBytes: number) => Math.min(CAPS[Kind.SHOW_PLAN]![0], Math.ceil(decodedBytes * 1.01) + 65536)
/**
 * A print job's peak transient bytes for one page are its encoded fragments
 * (`Reassembler.push`, src/stream/frame.ts:124, ≤ PRINT_ENCODED_CAP) plus the
 * inflated chunks (frame.ts:161) plus their contiguous copy (frame.ts:164-165):
 * encoded + 2 × decoded. The job's grant is that peak, so the decoded page
 * body is clamped to keep the grant inside the session's aggregate admission.
 * A page whose body is larger (a PNG over ~44 MiB) cannot print on the stream path.
 */
export const PRINT_PAGE_BODY_MAX = Math.floor((SESSION_TRANSIENT_BYTES - PRINT_ENCODED_CAP) / 2)
/** The admission grant of a job whose page bodies may decode to `pageCap` bytes (see PRINT_PAGE_BODY_MAX). */
export const printGrant = (pageCap: number) => PRINT_ENCODED_CAP + 2 * pageCap
/** The decoded bytes one page message of `from..to` may inflate to: the u32
 * unit index and 12-byte raster header plus the PNG, bounded as a unit raster
 * is (`unitCost` of the range's largest unit at scale 2), never over 64 MiB
 * nor PRINT_PAGE_BODY_MAX. */
export function printPageCap(units: ReadonlyArray<{ w: number; h: number }>, from: number, to: number): number {
  let worst = 0
  for (let i = from; i <= to; i++) worst = Math.max(worst, unitCost(units[i]!.w, units[i]!.h, 2, false))
  return Math.min(UNIT_RASTER_DECODED_CAP, PRINT_PAGE_BODY_MAX, 16 + worst)
}
const UNIT_KINDS = new Set<Kind>([Kind.ASSET_DEFINE, Kind.UNIT_RASTER, Kind.UNIT_COMMANDS])
const defaultClient: StreamClientFactory = (s) => new WebSocket(s.url)

interface UnitReq {
  index: number; bucket: number; reqId: number
  /** Bytes this request was admitted for: the decoded cap of every response. */
  grant: number
  assets: Map<number, Asset>
  assetBytes: number
  resolve: (u: UnitPayload) => void; reject: (e: unknown) => void
  retried: boolean; rotatedRetry: boolean
  /** R16: called once per server-charged send (not the stale-jti re-send). */
  onSend?: () => void
  /** A charged send of it has gone out (later ones are re-sends, R28). */
  sent: boolean
}

interface TextReq {
  request: TextRequest; reqId: number
  on: (m: TextMessage) => void
  resolve: () => void; reject: (e: unknown) => void
  /** Sent on the current socket (false while it waits out a resume). */
  sent: boolean
  /** The next `seq` expected (copy/a11y answers). */
  seq: number
  /** What the current issue has received (checked against TEXT_LIMITS). */
  tally: TextTally
  rotatedRetry: boolean
  /** Stage 4c (P7): the current issue's `sheet-order` parts, in arrival order (reset when it is re-issued). */
  parts: unknown[]
}
interface PrintJob {
  from: number; n: number; reqId: number
  /** The decoded cap of one page message (u32 index + raster body), and the
   * admission grant the job holds for its life (one page's encoded + decoded bytes). */
  pageCap: number; grant: number
  /** Holds its admission grant (it is sent only once it does). */
  granted: boolean
  /** Sent on the current socket (false while it waits out a resume). */
  sent: boolean
  /** The checked `print-start` scale, once it has arrived. */
  scale?: 1 | 2
  /** Checked pages so far (PNG blobs only), their PNG bytes, and their decoded bytes (Σ w·h·4). */
  pages: PrintedPage[]; bytes: number; decoded: number
  rotatedRetry: boolean
  onProgress?: (done: number, total: number) => void
  resolve: () => void
  /** Settles once; `cancel`: a client-side failure, so the server is told to stop. */
  fail: (e: unknown, cancel: boolean) => void
}

interface NotesReq {
  unit: number; scale: 1 | 2; reqId: number
  /** The decoded cap of its one NOTES_RASTER (see notesBodyCap); 0 until `notes-start` is granted. */
  bodyCap: number
  /** Takes the admission grant of the declared image (released on settle unless leased out). */
  hold: (release: () => void) => void
  /** Sent on the current socket (false while it waits out a resume). */
  sent: boolean
  /** The checked `notes-start` size, once it has arrived. */
  start?: { w: number; h: number }
  rotatedRetry: boolean
  /** While no message for it is in reassembly, it fails at this time (`now()`):
   * REASSEMBLY_MS after the send, restarted at `notes-start`. */
  deadline: number
  resolve: (img: { w: number; h: number; png: Uint8Array }) => void
  fail: (e: unknown) => void
}

type ShowKind = 'plan' | 'track' | 'morph'
interface ShowReq {
  readonly show: ShowKind
  /** The request's own fields (`unit` [+ `step`], or `from`, `to`, `fromStep`), sent and echoed by the start. */
  readonly fields: Readonly<Record<string, number>>
  /** The server unit every asset of the reply carries (a Morph pair: `to`). */
  readonly unit: number
  readonly scale: 1 | 2; readonly motion: ShowMotion
  reqId: number
  /** Sent on the current socket (false while it waits for log room or a resume). */
  sent: boolean
  /** The checked start: declared messages and decoded bytes, one message's decoded cap, the retained-bytes bound. */
  start?: { messages: number; decodedBytes: number; encodedCap: number; bodyCap: number; retainCap: number }
  /** A Morph reply's record says it is composited: its assets are frames (tag 4). */
  composited?: boolean
  /** The checked kind-6 payloads so far, and their bytes. */
  received: Uint8Array[]; bytes: number
  /** Every declared message has arrived: the reply settles once the inbox has drained what was queued with it. */
  complete: boolean
  rotatedRetry: boolean
  /** While no message for it is in reassembly, it fails at this time (`now()`). */
  deadline: number
  /** R16: called once per server-charged send. */
  onSend?: () => void
  readonly workspace: AllocationOwner
  /** The admission grant of the message in flight (one at a time), released when it completes. */
  grant?: () => void
  /** The workspace leases of the completed messages (their encoded bytes). */
  leases: Lease[]
  /** Admission could not fit its next message: its rejection surfaces as `admission`. */
  admissionShort: boolean
  resolve: (messages: Uint8Array[]) => void
  fail: (e: unknown) => void
}
const isShow = (r: UnitReq | ShowReq): r is ShowReq => 'show' in r

/** A piece-5 media answer: the checked chunks of one delivered file and its start, or a typed refusal. */
export type MediaDelivery = { chunks: Uint8Array[]; start: MediaStart } | { refused: string }
export type MediaShowAnswer = { queued: number } | { refused: string }
/** D12: the server's `media` class allows 6 `media-request`s in any 60 s per sid; the client holds its sends to it. */
export const MEDIA_REQUEST_CAP = 6
/** A media send keeps its slot from its first reply for the server's 60 s window plus a 2 s margin (as R29). */
export const MEDIA_SPAN_MS = 62_000
/** Ruling 3: look-ahead requests (a slide other than the viewer's) hold at most this many of the 6 slots; the rest
 * are the current slide's. */
export const MEDIA_AHEAD_CAP = 4
/** D1: `media-cursor` is coalesced to at most one per this many ms (the latest unit wins). */
export const MEDIA_CURSOR_MS = 200
/** After `media-start`, a delivery fails when no chunk arrived for this long (a 1 MiB chunk on a slow link). Before
 * `media-start` there is no deadline: the encode may take minutes (spec §6: up to 2 × duration + 30 s). */
export const MEDIA_CHUNK_MS = 30_000
/** The admission grant a media request holds from its send to its settlement (ruling 4): one kind-9 message of at
 * most 4 MiB in flight, its stored fragments (the payload plus the 4-byte whole CRC) plus their contiguous copy
 * (`Reassembler.unstore`). Held for the whole delivery, so no chunk can find the admission short. */
export const MEDIA_REQUEST_GRANT = 2 * (4 << 20) + 4
/**
 * Ruling 4: where a media request's bytes are charged (the show workspace, via the remote lease). The session reserves
 * the per-file cap before it sends, shrinks it to the file at `media-start`, and gives it back on any settlement
 * without a delivery; a delivered file's reservation passes to the caller.
 */
export interface MediaRoom {
  /** Reserve `bytes` now (it may first evict delivered, unused entries); false: no room yet, the request waits unsent. */
  reserve(bytes: number): boolean
  /** `media-start`: shrink the reservation to `start.bytes` (≤ the reserved cap). */
  fit(start: MediaStart): void
  /** Settled without a delivery: return the reservation (idempotent). */
  release(): void
  /** Calls `wake` after room may have come back (the workspace's `onFree`); returns the unsubscribe. Without it, a
   * request short of room is retried only on the session's own events (a settlement, a reply, a cursor move). */
  onFree?(wake: () => void): () => void
}

interface MediaReq {
  readonly mediaId: string
  /** The slide the request is for (sent as `unit`, plan fix round 1). */
  readonly unit?: number
  reqId: number
  /** Sent on the current socket (false while it waits for a pacing slot). */
  sent: boolean
  rotatedRetry: boolean
  /** The checked `media-start`. */
  start?: MediaStart
  /** The checked chunks so far, and their bytes. */
  chunks: Uint8Array[]; bytes: number
  /** Every declared chunk has arrived: it resolves once the inbox has drained what was queued with it. */
  complete: boolean
  /** The admission grant (MEDIA_REQUEST_GRANT), held from its send to its settlement. */
  grant?: () => void
  /** Its workspace room is reserved (`room.reserve`), until settled or delivered. */
  reserved: boolean
  /** Subscribed to `room.onFree` while it waits for room (review round 1: woken by events, never polled). */
  unwake?: () => void
  /** After `media-start`, while no chunk is in reassembly, it fails at this time (`now()`). */
  deadline: number
  readonly room: MediaRoom
  resolve: (d: MediaDelivery) => void
  fail: (e: unknown) => void
}
interface MediaShowReq {
  readonly unit: number
  reqId: number
  sent: boolean
  rotatedRetry: boolean
  resolve: (a: MediaShowAnswer) => void
}

/** Re-issued after a resume; copy and a11y are not (the server may already
 * have counted them against the copy quota). Stage 4b (P13): `sheet-find` and
 * `sheet-fit` are re-issued; `sheet-copy`, `sheet-a11y` (counted, audited) and
 * `sheet-resize` (it may have advanced the view) are not. Stage 4c (P8): `filter-values`, `range-detect` and
 * `sheet-order` are re-issued; `sheet-sort` and `sheet-filter` (they may have moved the view) are not. */
const REISSUED = new Set<TextRequest['type']>(['search', 'select', 'sheet-find', 'sheet-fit', 'filter-values', 'range-detect', 'sheet-order'])

const abortError = () => Object.assign(new Error('The stream session was closed.'), { name: 'AbortError' })
const isCount = (v: unknown): v is number => Number.isInteger(v) && (v as number) >= 0
export function jtiOf(token: string): string | undefined {
  try {
    const part = token.split('.')[1]!
    const json = JSON.parse(atob(part.replace(/-/g, '+').replace(/_/g, '/')))
    return typeof json.jti === 'string' ? json.jti : undefined
  } catch { return undefined }
}

export class StreamSession {
  manifest!: Manifest
  /** The current session token (rotated by RENEW, reissued by resume). */
  token = ''
  /** Settles once when the session ends: the terminal error, or undefined after close(). */
  readonly ended: Promise<StreamSessionError | undefined>
  private settleEnded!: (e: StreamSessionError | undefined) => void
  private sock?: StreamClient
  private reasm!: Reassembler
  private gen = 0
  private nextReqId = 1
  private helloReqId = 0
  private readonly units = new Map<number, UnitReq>()
  private readonly texts = new Map<number, TextReq>()
  private printJob?: PrintJob
  /** Granted notes requests by their current reqId. */
  private readonly notesReqs = new Map<number, NotesReq>()
  /** Show requests (piece 4) by their current reqId. */
  private readonly shows = new Map<number, ShowReq>()
  private readonly admission = new Admission()
  private missingFaces: string[] = []
  private state: SessionState | 'opening' = 'opening'
  private failure?: StreamSessionError
  private sweeper?: ReturnType<typeof setInterval>
  private handshake?: { resolve: (m: Manifest) => void; reject: (e: unknown) => void }
  private resumeAttempt = 0
  /** Received messages are processed strictly in order (an ASSET_DEFINE's
   * hashing must finish before the UNIT_COMMANDS that references it). */
  private inbox: Promise<void> = Promise.resolve()
  private readonly manifestListeners = new Set<() => void>()
  /** R28: every server-charged unit send of this sid, whoever asked (survives resume). */
  private readonly sendLog = new UnitSendLog(() => this.now(), UNIT_FIRST_CAP, UNIT_SPAN_MS)
  /** Unit and show requests waiting for log room, oldest first (each still in `units` / `shows`). */
  private readonly waiting = new Set<UnitReq | ShowReq>()
  private drainTimer?: ReturnType<typeof setTimeout>
  /** Stage 4a: `sheet-layout` and `tiles` requests (a tiles-mode XLSX session). */
  /** The HELLO lists `raster-webp@1`, so unit rasters and tiles may arrive as lossless WebP. */
  private get webp(): boolean { return this.o.features?.includes(RASTER_WEBP_FEATURE) === true }
  private readonly sheet = new SheetChannel({
    manifest: () => this.manifest,
    token: () => this.token,
    allocId: () => this.allocId(),
    canSend: () => this.state === 'open' && !!this.sock && this.sock.readyState === 1,
    send: (m) => this.send(m),
    webp: () => this.webp,
    dropReassembly: (reqId) => this.reasm?.drop(reqId),
    onSent: () => this.ensureSweeper(),
    now: () => this.now(),
    inReassembly: (reqId) => !!this.reasm?.has(reqId),
  })
  /** Piece 5: `media-request`s by their current reqId, and those waiting for a pacing slot (oldest first). */
  private readonly mediaReqs = new Map<number, MediaReq>()
  private readonly mediaWaiting = new Set<MediaReq>()
  /** D12: every `media-request` the server's `media` class counts, from any caller (survives resume). */
  private readonly mediaLog = new MediaSendLog(() => this.now(), MEDIA_REQUEST_CAP, MEDIA_AHEAD_CAP, MEDIA_SPAN_MS)
  /** Ruling 3: the viewer's slide (the last `mediaShow` or `mediaCursor` unit, before coalescing). */
  private mediaCurrent?: number
  /** Set while `drainMedia` runs: what it frees itself (a grant it could not use) wakes nothing. */
  private mediaDraining = false
  private mediaDrainTimer?: ReturnType<typeof setTimeout>
  /** `media-show`s by their current reqId. */
  private readonly mediaShows = new Map<number, MediaShowReq>()
  /** D1: the last `media-cursor` sent (`now()`), the unit waiting for the trailing edge, and its timer. */
  private cursorAt = -Infinity
  private cursorUnit?: number
  private cursorTimer?: ReturnType<typeof setTimeout>
  /**
   * R28: the session's unit send budget, for callers that pace themselves (the
   * show fetcher). Room is UNIT_FIRST_CAP less the window's charged sends and
   * the first sends already waiting here; `pending` is the caller's own share.
   */
  readonly unitBudget: UnitBudgetView = {
    room: (pending = 0) => this.sendLog.room(pending + this.waitingFirst()),
    waitMs: (pending = 0) => this.sendLog.waitMs(pending + this.waitingFirst()),
  }

  private constructor(private readonly source: StreamSource, private readonly o: SessionOptions) {
    this.ended = new Promise((r) => { this.settleEnded = r })
    // A released admission grant may let a media request waiting for one go out.
    this.admission.onFree = () => this.mediaWake()
  }

  /** Calls `cb` after a resume has replaced `manifest`; returns the unsubscribe. */
  onManifestChange(cb: () => void): () => void {
    this.manifestListeners.add(cb)
    return () => { this.manifestListeners.delete(cb) }
  }

  static async open(source: StreamSource, o: SessionOptions = {}): Promise<StreamSession> {
    const s = new StreamSession(source, o)
    if (o.signal?.aborted) throw abortError()
    // Taken off again when the session ends: a host that opens session after session on one signal (a reopen)
    // would otherwise keep every ended one alive through it.
    const onAbort = () => s.close()
    o.signal?.addEventListener('abort', onAbort, { once: true })
    void s.ended.then(() => o.signal?.removeEventListener('abort', onAbort))
    const manifest = await s.connect(source.token !== undefined ? { token: source.token } : {})
    s.manifest = manifest
    s.token = manifest.session.token
    for (const n of manifest.notices) o.onNotice?.({ code: n })
    s.missingFaces = await s.resolveFaces(manifest)
    // Ended while the fonts were resolving: the session's own failure (a restarting server, say) is the answer,
    // and a caller that closed it gets the abort.
    if (s.state === 'closed') throw s.failure ?? abortError()
    s.ready()
    s.setState('open')
    return s
  }

  stats() {
    return {
      inFlight: this.admission.inFlight, inFlightBytes: this.admission.inFlightBytes, pending: this.units.size,
      printing: !!this.printJob, sheetPending: this.sheet.pending, tilesDropped: this.sheet.dropped, notesPending: this.notesReqs.size, showPending: this.shows.size, mediaPending: this.mediaReqs.size, printHeld: this.printJob?.pages.length ?? 0, printMaxBlobBytes: this.printMaxBlobBytes(),
      /** Encoded bytes held in partial reassembly. */
      reassemblyBytes: this.reasm.bufferedBytes,
    }
  }

  /**
   * Request one unit at a scale bucket. Settles once: payload, typed error, or abort.
   * `onSend` (R16) is called on every send the server charges to the `'unit'` rate
   * class: the first, a validation re-send and a resume re-send — never the
   * stale-jti re-send (refused before it was charged). Every such send is also
   * stamped on the session's send log (R28); over budget, the request waits for room.
   */
  async unit(index: number, bucket: number, signal?: AbortSignal, onSend?: () => void): Promise<UnitLease> {
    if (this.state === 'closed') throw this.failure ?? new StreamSessionError('closed')
    const dims = this.manifest.units.list[index]
    if (!dims || !this.manifest.recorder.scalesBuckets.includes(bucket)) throw new StreamSessionError('policy-refused', `no unit ${index} at bucket ${bucket}`)
    const grant = unitCost(dims.w, dims.h, bucket, this.manifest.recorder.projection !== 'final-raster')
    const release = await this.admission.acquire(grant, signal)
    if (this.isClosed()) { release(); throw this.failure ?? new StreamSessionError('closed') }
    return new Promise<UnitLease>((resolve, reject) => {
      const req: UnitReq = { index, bucket, reqId: 0, grant, assets: new Map(), assetBytes: 0, resolve: () => {}, reject, retried: false, rotatedRetry: false, sent: false, ...(onSend ? { onSend } : {}) }
      // A delivered payload keeps the lease (its consumer releases it after
      // decode/replay); a failed or aborted request releases it here, after
      // any message for it that is still being processed (the inbox is serial).
      req.resolve = (u) => { this.units.delete(req.reqId); this.waiting.delete(req); resolve(Object.assign(u, { release })) }
      req.reject = (e) => { this.units.delete(req.reqId); this.waiting.delete(req); void this.inbox.then(release); reject(e) }
      signal?.addEventListener('abort', () => { if (this.units.get(req.reqId) === req) req.reject(signal.reason ?? abortError()) }, { once: true })
      if (signal?.aborted) return req.reject(signal.reason ?? abortError())
      this.issue(req)
    })
  }

  /**
   * One text request (§4.1). `on` receives each checked answer message in order;
   * the promise resolves after the terminal one (`search-done`, or the message
   * with `last: true`) and rejects with a StreamSessionError on a refusal (with
   * `limit`/`requested` when stated), a malformed answer or session end, and
   * with the abort reason on abort, after which `on` receives nothing more.
   *
   * One select is answered at a time: issuing one rejects any pending older
   * select with code 'closed' (the server sends it nothing more). On resume a
   * sent search/select is re-issued — `on` first receives `{ type: 'restart' }`
   * — while a sent copy/a11y rejects with 'session-rotated' and is never re-issued.
   *
   * Stage 4b: the `sheet-*` ops are sent only on a `sheet-view@1` session (else
   * `unsupported-op`, without sending). A newer `sheet-find` supersedes an older
   * one ('closed'), as the server does. On resume `sheet-find` and `sheet-fit`
   * are re-issued; `sheet-copy`, `sheet-a11y` and `sheet-resize` reject
   * 'session-rotated' (P13).
   *
   * Stage 4c: the sort ops are sent only on a `sheetSort` session (else
   * `unsupported-op`, without sending). A `sheet-sort`, `sheet-filter` or
   * `sheet-order` answer is its `sheet-order` parts (each ≤ 64 KiB, at most
   * 160, in `seq` order), delivered once assembled and decoded as one
   * `{type: 'sheet-order', order}` naming the sheet asked (a sort or filter: at
   * no older viewGen). Aborting a sent sort or filter sends `sheet-cancel
   * {target}`. On resume `filter-values`, `range-detect` and `sheet-order` are
   * re-issued; `sheet-sort` and `sheet-filter` reject 'session-rotated' (P8).
   * `view-refused` rejects with the local `refusal` (P13).
   */
  async text(request: TextRequest, on: (m: TextMessage) => void, signal?: AbortSignal): Promise<void> {
    if (this.state === 'closed') throw this.failure ?? new StreamSessionError('closed')
    if (signal?.aborted) throw signal.reason ?? abortError()
    if (SHEET_TEXT_TYPES.has(request.type) && (this.manifest.sheetMode !== 'tiles' || this.manifest.sheetView !== 1)) throw new StreamSessionError('unsupported-op', 'this session does not serve the sheet-view ops')
    if (SHEET_SORT_TYPES.has(request.type) && (this.manifest.sheetMode !== 'tiles' || this.manifest.sheetView !== 1 || this.manifest.sheetSort !== 1)) throw new StreamSessionError('unsupported-op', 'this session does not serve the sort ops')
    return new Promise<void>((resolve, reject) => {
      // The one settlement path: idempotent, drops the request and its abort listener.
      let settled = false
      const settle = (done: () => void) => {
        if (settled) return
        settled = true
        if (this.texts.get(req.reqId) === req) this.texts.delete(req.reqId)
        signal?.removeEventListener('abort', onAbort)
        done()
      }
      // P8: a sent sort or filter's pool job is cancelled; nothing more of it is delivered.
      const onAbort = () => {
        if (!settled && req.sent && (request.type === 'sheet-sort' || request.type === 'sheet-filter') && this.state === 'open' && this.sock?.readyState === 1) {
          try { this.send({ reqId: this.allocId(), type: 'sheet-cancel', target: req.reqId }) } catch { /* the socket is failing */ }
        }
        req.reject(signal!.reason ?? abortError())
      }
      const req: TextReq = {
        request, reqId: 0, on, sent: false, seq: 0, tally: emptyTally(), rotatedRetry: false, parts: [],
        resolve: () => settle(resolve),
        reject: (e) => settle(() => reject(e)),
      }
      signal?.addEventListener('abort', onAbort, { once: true })
      if (request.type === 'select') {
        for (const r of [...this.texts.values()]) if (r.request.type === 'select') r.reject(new StreamSessionError('closed', 'superseded by a newer select'))
      }
      if (request.type === 'sheet-find') {
        for (const r of [...this.texts.values()]) if (r.request.type === 'sheet-find') r.reject(new StreamSessionError('closed', 'superseded by a newer find'))
      }
      this.issueText(req)
    })
  }

  /**
   * One print job over units `from..to` (0-based, inclusive; §4.2). Resolves
   * with every page in unit order once `print-done` closes a job whose pages
   * all matched it; `onProgress(done, total)` follows each accepted page.
   * Anything that does not match the job exactly — a page for another unit,
   * a duplicate, out of order, outside the size contract, too many, early or
   * wrong `print-done` — fails it `policy-refused`, and nothing is kept. Over
   * PRINT_JOB_MAX_BLOB_BYTES of PNG, or a `print-start` whose scale puts the
   * job's decoded images (Σ w·h·4 from the manifest sizes) over
   * PRINT_JOB_MAX_DECODED, it fails `print-too-large` with no `limit`.
   * A refusal rejects with its code (`limit`/`requested` when stated); abort
   * rejects with the abort reason; a drop mid-job rejects `session-rotated`
   * (the server stopped it; it is never re-issued); a session end rejects with
   * the session failure. Every client-side failure sends `print-cancel`. One
   * job runs at a time: another call rejects `rate-limited` without sending.
   */
  async print(from: number, to: number, opts: PrintOptions = {}): Promise<PrintedPage[]> {
    if (this.state === 'closed') throw this.failure ?? new StreamSessionError('closed')
    const signal = opts.signal
    if (signal?.aborted) throw signal.reason ?? abortError()
    if (!Number.isInteger(from) || !Number.isInteger(to) || from < 0 || from > to || to >= this.manifest.units.count) throw new StreamSessionError('policy-refused', `no print range ${from}..${to}`)
    if (!this.manifest.can.print) throw new StreamSessionError('policy-refused', 'print is off for this session')
    if (this.printJob) throw new StreamSessionError('rate-limited', 'a print job is already running')
    const pageCap = printPageCap(this.manifest.units.list, from, to)
    return new Promise<PrintedPage[]>((resolve, reject) => {
      // The one settlement path: idempotent, frees the slot, the held pages, the
      // abort listener, the job's partial reassembly and (once) its admission grant.
      let settled = false, release: (() => void) | undefined
      const queued = new AbortController()
      const settle = (done: (pages: PrintedPage[]) => void) => {
        if (settled) return
        settled = true
        if (this.printJob === job) this.printJob = undefined
        signal?.removeEventListener('abort', onAbort)
        queued.abort()
        if (job.reqId) this.reasm.drop(job.reqId)
        // After any message for it that is still being processed (the inbox is serial).
        if (release) { const r = release; release = undefined; void this.inbox.then(r) }
        const pages = job.pages
        job.pages = []; job.bytes = 0; job.decoded = 0
        done(pages)
      }
      const onAbort = () => job.fail(signal!.reason ?? abortError(), true)
      const job: PrintJob = {
        from, n: to - from + 1, reqId: 0, pageCap, grant: printGrant(pageCap), granted: false,
        sent: false, pages: [], bytes: 0, decoded: 0, rotatedRetry: false,
        ...(opts.onProgress ? { onProgress: opts.onProgress } : {}),
        resolve: () => settle(resolve),
        fail: (e, cancel) => settle(() => {
          // Best effort: the rejection runs whatever the transport does.
          try { if (cancel && job.sent && this.sock?.readyState === 1) this.send({ reqId: job.reqId, type: 'print-cancel' }) } catch { /* the socket is failing */ } finally { reject(e) }
        }),
      }
      // The slot is claimed at once (one job at a time), before admission.
      this.printJob = job
      signal?.addEventListener('abort', onAbort, { once: true })
      // §14: the job's receive/inflate workspace comes out of the session's aggregate, queued behind units.
      this.admission.acquire(job.grant, queued.signal).then((r) => {
        if (settled) return r()
        release = r; job.granted = true
        this.issuePrint(job)
      }, (e) => job.fail(e, false))
    })
  }

  /**
   * A presenter's notes image of one streamed slide at scale 1 or 2 (§12a.5,
   * §12a.8): `notes-start {w, h, scale}` then one NOTES_RASTER for the unit,
   * both checked against the request (width exactly 720 × scale, height
   * 1..8192, the unit asked, the announced size); anything else rejects
   * `policy-refused`. Refuses without sending when `can.notes` is off
   * (`policy-refused`) or the unit is out of range or hidden (`invalid-unit`).
   * A refusal rejects with its code; a `session-rotated` one (stale jti) is
   * re-issued once. Abort rejects with its reason; a drop with the request
   * sent rejects `session-rotated` (never re-issued: the server audits each);
   * a session end rejects with the session failure. Nothing is reserved until
   * `notes-start` declares the image (R10); its grant (`notesGrant`) is taken
   * then or never: no room rejects `rate-limited`. The lease keeps the grant
   * until `release()`.
   */
  async notes(unit: number, scale: 1 | 2, signal?: AbortSignal): Promise<NotesLease> {
    if (this.state === 'closed') throw this.failure ?? new StreamSessionError('closed')
    if (signal?.aborted) throw signal.reason ?? abortError()
    const m = this.manifest
    if (!m.can.notes) throw new StreamSessionError('policy-refused', 'notes are off for this session')
    if ((scale !== 1 && scale !== 2) || !m.recorder.scalesBuckets.includes(scale)) throw new StreamSessionError('policy-refused', `no notes scale ${scale}`)
    const dims = Number.isInteger(unit) && unit >= 0 ? m.units.list[unit] : undefined
    if (!dims || dims.hidden) throw new StreamSessionError('invalid-unit', `no notes for unit ${unit}`)
    return new Promise<NotesLease>((resolve, reject) => {
      // The one settlement path: idempotent, drops the request, its abort
      // listener, its partial reassembly and — unless leased out — its grant.
      let settled = false, release: (() => void) | undefined
      const settle = (done: () => void, keepGrant = false) => {
        if (settled) return
        settled = true
        if (this.notesReqs.get(req.reqId) === req) this.notesReqs.delete(req.reqId)
        signal?.removeEventListener('abort', onAbort)
        if (req.reqId) this.reasm.drop(req.reqId)
        // After any message for it that is still being processed (the inbox is serial).
        if (release && !keepGrant) { const r = release; release = undefined; void this.inbox.then(r) }
        done()
      }
      const onAbort = () => req.fail(signal!.reason ?? abortError())
      const req: NotesReq = {
        unit, scale, reqId: 0, bodyCap: 0, sent: false, rotatedRetry: false, deadline: 0,
        hold: (r) => { if (settled) r(); else release = r },
        resolve: (img) => settle(() => {
          const r = release!
          resolve({ ...img, release: () => { void this.inbox.then(r) } })
        }, true),
        fail: (e) => settle(() => reject(e)),
      }
      signal?.addEventListener('abort', onAbort, { once: true })
      this.issueNotes(req)
    })
  }

  /**
   * Piece 4 (D1): one slide bundle of a streamed show. The reply is `show-plan-start {unit, messages,
   * decodedBytes}` (any `diag` before it is tolerated), then exactly `messages` SHOW_PLAN (kind 6)
   * payloads: the plan record, the entry frame, the layers. Each is checked against the request (the
   * tag order of its kind, an asset's unit) and kept as received; `decodeBundle` (show-bundle.ts)
   * turns them into bitmaps. Refuses without sending when `can.present` is off, the scale or motion
   * is not one the server takes (`policy-refused`), or the unit is out of range or hidden
   * (`invalid-unit`). A refusal rejects with its code: `still`, `show-budget`, `show-limits` and
   * `show-plan-timeout` mean "play the piece-3 still"; an unknown code is `policy-refused`; a
   * `session-rotated` one (stale jti, uncharged) is re-sent once. Anything else that does not match
   * the request — a start over 64 KiB, for another unit or kind, declaring over 128 MiB or an
   * impossible count; a message before the start, past the declared count, out of order or for
   * another unit — rejects `policy-refused`, and everything it holds is released. Admission
   * (`showGrant`) covers only the message in flight: taken at its first fragment (now or never: no
   * room fails the reply with the local, transient `admission`, never a server rate pause) and
   * released once it completes. A completed message is leased in `o.workspace` at its encoded bytes
   * (no room: `workspace-full`) until `decodeBundle` or the reply's `release()` frees it.
   * The send is charged to the `'unit'` class: it is held to the session's send log like a unit
   * request (R28), recorded once, and `onSend` (R16) is called once. Abort rejects with its reason;
   * a drop with the request sent rejects `session-rotated` (never re-issued: the server charged and
   * audited it); a session end rejects with the session failure.
   */
  showPlan(unit: number, scale: 1 | 2, motion: ShowMotion, signal: AbortSignal, o: ShowRequestOptions): Promise<ShowReply> {
    return this.showRequest('plan', unit, { unit }, scale, motion, signal, o)
  }
  /**
   * One keyframe track of `step` (D1, D4): `show-track-start {unit, step, messages, decodedBytes, encodedBytes}`, then
   * tag-4 frames only. D23 (final review finding 1): the frames are never all decoded together, so `decodedBytes` is
   * the live window's bound (at most 8 frames' `w·h·4`) and `encodedBytes` is Σ the encoded payloads, which stay
   * retained while the track plays: each ≤ 128 MiB, the encoded total also ≤ `messages` × 8 MiB, and the payloads
   * received never past it. Otherwise as `showPlan`; a track or Morph start of any other key set is refused.
   */
  showTrack(unit: number, step: number, scale: 1 | 2, motion: ShowMotion, signal: AbortSignal, o: ShowRequestOptions): Promise<ShowReply> {
    const bad = !Number.isInteger(step) || step < 0 || step >= SHOW_PLAN_LIMITS.steps
    return this.showRequest('track', unit, { unit, step }, scale, motion, signal, o, bad ? `no step ${step}` : undefined)
  }
  /**
   * One Morph pair (D1, D11): `show-morph-start`, then the tag-5 record, whose `from`, `to` and
   * `fromStep` must be the request's, then its tag-2 assets or, for a composited record, exactly its
   * `count` tag-4 frames. Every asset carries `to`'s unit. `morph-fallback` means play the fade. The start also declares
   * `encodedBytes`, as a track's; a composited pair's `decodedBytes` is its window bound plus the record, a layered
   * pair's Σ its assets plus the record (all held together). As `showPlan`.
   */
  showMorph(from: number, to: number, fromStep: number, scale: 1 | 2, motion: ShowMotion, signal: AbortSignal, o: ShowRequestOptions): Promise<ShowReply> {
    const bad = !this.shownUnit(from) || from === to || !Number.isInteger(fromStep) || fromStep < 0 || fromStep > SHOW_PLAN_LIMITS.steps
    return this.showRequest('morph', to, { from, to, fromStep }, scale, motion, signal, o, bad ? `no Morph pair ${from} → ${to} at ${fromStep}` : undefined)
  }

  /**
   * Piece 5 (D1): the show started at server unit `unit`. Sends `media-show {reqId, token, unit}` (message rate only)
   * and answers the server's `media-show-ok {queued}` or `media-refused {reason}` as `{refused}`. A stale-token
   * `refused session-rotated` is re-sent once with the fresh token. Never sends while `can.media` is off
   * (`media-unavailable`) or for a unit that is not shown (`invalid-unit`); a drop with it sent is `session-rotated`
   * (a socket close is the server's implicit `media-end`); `mediaEnd()` settles it `media-unavailable`. Never rejects.
   */
  mediaShow(unit: number): Promise<MediaShowAnswer> {
    if (this.state === 'closed') return Promise.resolve({ refused: this.failure?.code ?? 'closed' })
    if (this.manifest.can.media !== true) return Promise.resolve({ refused: 'media-unavailable' })
    if (!this.shownUnit(unit)) return Promise.resolve({ refused: 'invalid-unit' })
    this.mediaCurrent = unit
    return new Promise<MediaShowAnswer>((resolve) => {
      let settled = false
      const req: MediaShowReq = {
        unit, reqId: 0, sent: false, rotatedRetry: false,
        resolve: (a) => {
          if (settled) return
          settled = true
          if (this.mediaShows.get(req.reqId) === req) this.mediaShows.delete(req.reqId)
          resolve(a)
        },
      }
      this.issueMediaShow(req)
    })
  }
  /**
   * D1: the viewer is on server unit `unit` (every slide change and jump). Sends `media-cursor {unit}`, coalesced to at
   * most one per MEDIA_CURSOR_MS: a call inside the window is sent on its trailing edge, the latest unit winning.
   * No reply. A no-op while `can.media` is off, the session is not open, or for a unit out of range.
   */
  mediaCursor(unit: number): void {
    if (this.state === 'closed' || this.manifest.can.media !== true) return
    if (!Number.isInteger(unit) || unit < 0 || unit >= this.manifest.units.count) return
    this.cursorUnit = unit
    // Ruling 3: queued look-ahead goes behind the new current slide's requests.
    if (this.mediaCurrent !== unit) { this.mediaCurrent = unit; if (this.mediaWaiting.size) this.drainMedia() }
    if (this.cursorTimer) return
    const wait = this.cursorAt + MEDIA_CURSOR_MS - this.now()
    if (wait <= 0) return this.flushCursor()
    this.cursorTimer = setTimeout(() => this.flushCursor(), wait)
  }
  /**
   * D12: one media file of the show, delivered whole: `media-request {reqId, token, mediaId, unit?}` (`unit`: the slide
   * it is for; send it, especially for look-ahead), then `media-start` and its `chunks` stored kind-9 messages, or
   * `media-refused {reason}` (also after the start: a revoked document).
   * Ruling 4, reserve before sending: a request goes out only once `room.reserve` holds the 32 MiB per-file cap and
   * the session admission holds MEDIA_REQUEST_GRANT (one of its 8 outstanding); until then it waits unsent and spends
   * no pacing slot. `media-start` shrinks the reservation to the file (`room.fit`); every settlement without a
   * delivery returns it (`room.release`); a delivery hands it to the caller. Holding the grant for the whole delivery,
   * no chunk can find the admission short (`resource-limit` stays only as a defensive path).
   * Kind 9 is admitted only for this live, started request, short of its declared chunks and bytes; Σ chunk bytes
   * must equal `bytes`. Anything that does not match — a start over 64 KiB, for another id, over the 32 MiB audio cap
   * or not audio/mp4; a chunk before the start, past the count or the bytes — is `policy-refused`.
   * Ruling 3, pacing: sends are held to the session's `media` log (6 per 60 s); look-ahead (`unit` other than the
   * viewer's slide) holds at most 4 slots, and the current slide's requests go first. A stale-token
   * `refused session-rotated` is re-sent once on the same slot. Answers, never rejects, with `{refused}`, except: abort
   * rejects with its reason, and a session end rejects with the session failure. `can.media` off answers
   * `media-unavailable` without sending; a drop (or a call while resuming) answers `session-rotated`; `mediaEnd()`
   * answers `media-unavailable`.
   */
  async mediaRequest(mediaId: string, signal: AbortSignal, room: MediaRoom, unit?: number): Promise<MediaDelivery> {
    if (this.state === 'closed') throw this.failure ?? new StreamSessionError('closed')
    if (signal?.aborted) throw signal.reason ?? abortError()
    if (this.manifest.can.media !== true) return { refused: 'media-unavailable' }
    if (typeof mediaId !== 'string' || !MEDIA_ID.test(mediaId)) return { refused: 'invalid-media' }
    if (unit !== undefined && !this.shownUnit(unit)) return { refused: 'invalid-unit' }
    // A drop ended the server's media for this sid (its implicit media-end): nothing is held for the new socket.
    if (this.state === 'resuming') return { refused: 'session-rotated' }
    return new Promise<MediaDelivery>((resolve, reject) => {
      let settled = false
      const settle = (done: () => void) => {
        if (settled) return
        settled = true
        if (this.mediaReqs.get(req.reqId) === req) this.mediaReqs.delete(req.reqId)
        this.mediaWaiting.delete(req)
        signal?.removeEventListener('abort', onAbort)
        if (req.reqId) this.reasm.drop(req.reqId)
        if (req.grant) { const r = req.grant; req.grant = undefined; void this.inbox.then(r) }
        if (req.unwake) { const u = req.unwake; req.unwake = undefined; u() }
        if (req.reserved && !delivered) { req.reserved = false; try { room.release() } catch { /* the caller's */ } }
        done()
        // A slot, a grant or room may have come free for a waiting request.
        if (this.mediaWaiting.size) this.scheduleMediaDrain(0)
      }
      let delivered = false
      const onAbort = () => req.fail(signal!.reason ?? abortError())
      const req: MediaReq = {
        mediaId, ...(unit !== undefined ? { unit } : {}), reqId: 0, sent: false, rotatedRetry: false,
        chunks: [], bytes: 0, complete: false, reserved: false, deadline: Infinity, room,
        resolve: (d) => { delivered = !('refused' in d); settle(() => { if ('refused' in d) req.chunks = []; resolve(d) }) },
        fail: (e) => settle(() => { req.chunks = []; reject(e) }),
      }
      signal?.addEventListener('abort', onAbort, { once: true })
      this.issueMedia(req)
    })
  }
  /**
   * D1: the show ended. Sends `media-end {}` (no reply), drops a pending cursor, and settles every live media request
   * and show `media-unavailable`: after `media-end` the server stops their deliveries without a reply. Pacing slots
   * still waiting for a reply are taken as answered now. A no-op while `can.media` is off.
   */
  mediaEnd(): void {
    if (this.state === 'closed' || this.manifest.can.media !== true) return
    this.cancelCursor()
    this.mediaCurrent = undefined
    if (this.state === 'open' && this.sock?.readyState === 1) { try { this.send({ type: 'media-end' }) } catch { /* the close ends it too */ } }
    for (const req of [...this.mediaReqs.values()]) req.resolve({ refused: 'media-unavailable' })
    for (const req of [...this.mediaShows.values()]) req.resolve({ refused: 'media-unavailable' })
    this.mediaLog.settleAll()
  }

  private shownUnit(u: number) {
    const d = Number.isInteger(u) && u >= 0 ? this.manifest.units.list[u] : undefined
    return !!d && !d.hidden
  }
  /** The one show request path (see `showPlan`); `invalid`: why the request's own fields name nothing (`invalid-unit`). */
  private async showRequest(show: ShowKind, unit: number, fields: Record<string, number>, scale: 1 | 2, motion: ShowMotion, signal: AbortSignal, o: ShowRequestOptions, invalid?: string): Promise<ShowReply> {
    if (this.state === 'closed') throw this.failure ?? new StreamSessionError('closed')
    if (signal?.aborted) throw signal.reason ?? abortError()
    const m = this.manifest
    if (!m.can.present) throw new StreamSessionError('policy-refused', 'presenting is off for this session')
    if ((scale !== 1 && scale !== 2) || !m.recorder.scalesBuckets.includes(scale)) throw new StreamSessionError('policy-refused', `no show scale ${scale}`)
    if (motion !== 'full' && motion !== 'reduced') throw new StreamSessionError('policy-refused', `no show motion ${String(motion)}`)
    if (invalid || !this.shownUnit(unit)) throw new StreamSessionError('invalid-unit', invalid ?? `no show unit ${unit}`)
    // D13: under reduced motion a Morph plays as a fade; the server refuses the pair (`invalid-unit`), so it is never sent.
    if (show === 'morph' && motion === 'reduced') throw new StreamSessionError('invalid-unit', 'a Morph pair under reduced motion plays as a fade')
    return new Promise<ShowReply>((resolve, reject) => {
      // The one settlement path: idempotent, drops the request, its place in the send queue, its
      // abort listener, its partial reassembly, its message grant and — unless handed out — its payload leases.
      let settled = false
      const settle = (done: () => void, keepLeases = false) => {
        if (settled) return
        settled = true
        if (this.shows.get(req.reqId) === req) this.shows.delete(req.reqId)
        this.waiting.delete(req)
        signal?.removeEventListener('abort', onAbort)
        if (req.reqId) this.reasm.drop(req.reqId)
        // After any message for it that is still being processed (the inbox is serial).
        if (req.grant) { const r = req.grant; req.grant = undefined; void this.inbox.then(r) }
        if (!keepLeases) for (const l of req.leases.splice(0)) l.release()
        req.received = []; req.bytes = 0
        done()
      }
      const onAbort = () => req.fail(signal!.reason ?? abortError())
      const req: ShowReq = {
        show, fields, unit, scale, motion, reqId: 0, sent: false, received: [], bytes: 0, complete: false, rotatedRetry: false, deadline: 0,
        workspace: o.workspace, leases: [], admissionShort: false,
        ...(o.onSend ? { onSend: o.onSend } : {}),
        resolve: (messages) => settle(() => {
          const leases = req.leases.splice(0)
          let freed = false
          resolve({ messages, release: () => { if (freed) return; freed = true; for (const l of leases) l.release() } })
        }, true),
        fail: (e) => settle(() => reject(e)),
      }
      signal?.addEventListener('abort', onAbort, { once: true })
      this.issueShow(req)
    })
  }

  /** Idempotent: closes the socket once (1000), rejects everything pending. */
  /**
   * Stage 4a (S4 §6.4): the paint-facing layout of one visible sheet of a tiles-mode session, every part checked
   * (each ≤ 64 KiB, at most 64) and decoded by `decodeSheetLayout`, for the sheet asked. A refusal rejects with its
   * code (`layout-too-large`, `rate-limited`, …; a stale-token one is re-sent once); a malformed answer or another
   * sheet's rejects `policy-refused`; a units-mode session rejects `unsupported-op` without sending. A resume
   * re-requests it under the new token. Abort rejects with its reason.
   */
  async sheetLayout(sheetId: string, signal?: AbortSignal): Promise<StreamSheetLayout> {
    if (this.state === 'closed') throw this.failure ?? new StreamSessionError('closed')
    return this.sheet.sheetLayout(sheetId, signal)
  }

  /**
   * Stage 4a (S4 §6.5): one batch of at most 64 distinct tiles of a tiles-mode session. `onTile` receives each
   * checked tile once (see sheet-channel.ts for what is dropped); the promise resolves at `tiles-done` with every
   * coordinate not delivered in `refused` (a whole-request refusal refuses them all under its code), and
   * `retryAfterMs` whenever one is `rate-limited` (the server's, clamped to TILE_RETRY_MAX_MS, else
   * TILE_RETRY_FALLBACK_MS). Abort sends `sheet-cancel` and resolves `{refused: [], cancelled: true}` at once. A
   * resume re-sends exactly the pending coordinates once under the new token. A malformed request rejects
   * `policy-refused`, a units-mode session `unsupported-op`, both without sending; a session end rejects.
   */
  async tiles(req: TilesRequest, onTile: (t: DecodedTile) => void, signal?: AbortSignal): Promise<TilesResult> {
    if (this.state === 'closed') throw this.failure ?? new StreamSessionError('closed')
    return this.sheet.tiles(req, onTile, signal)
  }

  close(): void { this.end(undefined, 1000) }

  // ── internals ──────────────────────────────────────────────────────────

  private isClosed() { return this.state === 'closed' }
  private setState(s: SessionState, e?: StreamSessionError) { if (this.state === s) return; this.state = s; this.o.onState?.(s, e) }

  /** `charged` false only for the stale-jti re-send (R16: refused before the server charged it). */
  private issue(req: UnitReq, charged = true) {
    this.units.delete(req.reqId)
    const prev = req.reqId
    req.reqId = this.allocId(); req.assets = new Map(); req.assetBytes = 0
    // R30: the uncharged re-send takes over the refused send's slot (one charge, aged from its own reply).
    if (!charged) this.sendLog.transfer(prev, req.reqId)
    this.units.set(req.reqId, req)
    // While resuming, the request waits; resume() re-issues it on the new socket.
    if (this.state === 'resuming' || !this.sock || this.sock.readyState !== 1) return
    // R28: a first send queues behind any already waiting; a re-send needs only room.
    if (charged && ((!req.sent && this.waiting.size) || !this.hasRoom(req))) { this.waiting.add(req); return this.scheduleDrain() }
    this.transmit(req, charged)
  }
  private transmit(req: UnitReq, charged: boolean) {
    this.waiting.delete(req)
    this.send({ reqId: req.reqId, type: 'unit', token: this.token, unitIndex: req.index, scale: req.bucket })
    if (charged) {
      req.sent = true
      // R29: it holds its slot until the server's first reply for this reqId, then a span.
      this.sendLog.record(req.reqId)
      try { req.onSend?.() } catch { /* a hook never breaks the send */ }
    }
    this.ensureSweeper()
  }
  /** R29: the first server reply for a unit send starts its span; a waiting send may now get a timed slot. */
  private unitAnswered(reqId: number) {
    if (!this.sendLog.has(reqId)) return
    this.sendLog.answered(reqId)
    if (this.drainTimer && this.waiting.size) { clearTimeout(this.drainTimer); this.drainTimer = undefined; this.scheduleDrain() }
  }
  /** A `session-rotated` refusal of a live unit request that onText re-sends once. */
  private rotatedResend(m: Record<string, unknown>) {
    if (m.code !== 'session-rotated') return false
    // A show request's stale-token refusal comes as `error` (R30: its slot passes to the re-send).
    if (m.type === 'error') { const s = this.liveShow(m.reqId); return !!s && !s.start && !s.rotatedRetry }
    if (m.type !== 'refused') return false
    const req = this.units.get(m.reqId as number)
    return !!req && !req.rotatedRetry
  }
  private hasRoom(req: UnitReq | ShowReq) { return this.sendLog.room(0, req.sent ? UNIT_RESEND_CAP : UNIT_FIRST_CAP) > 0 }
  private waitingFirst() { let n = 0; for (const r of this.waiting) if (!r.sent) n++; return n }
  /** Sends what the log now has room for, oldest first, then waits for the next slot. */
  private drain() {
    this.drainTimer = undefined
    // While resuming, resume() re-issues every request (waiting ones included).
    if (this.state !== 'open' || !this.sock || this.sock.readyState !== 1) return
    for (const req of this.waiting) {
      if ((isShow(req) ? this.shows : this.units).get(req.reqId) !== req) { this.waiting.delete(req); continue }
      if (!this.hasRoom(req)) break
      if (isShow(req)) this.transmitShow(req, true)
      else this.transmit(req, true)
    }
    this.scheduleDrain()
  }
  private scheduleDrain() {
    const head = this.waiting.values().next().value
    if (this.drainTimer || !head) return
    const ms = this.sendLog.waitMs(0, head.sent ? UNIT_RESEND_CAP : UNIT_FIRST_CAP)
    this.drainTimer = setTimeout(() => this.drain(), Number.isFinite(ms) ? ms : 1_000)
  }
  private issueText(req: TextReq) {
    this.texts.delete(req.reqId)
    req.reqId = this.allocId(); req.seq = 0; req.sent = false; req.tally = emptyTally(); req.parts = []
    this.texts.set(req.reqId, req)
    if (this.state === 'resuming' || !this.sock || this.sock.readyState !== 1) return
    req.sent = true
    this.send({ ...requestBody(req.request), reqId: req.reqId, type: req.request.type, token: this.token })
  }
  /** Sends the job under a fresh reqId (the retired one's partial reassembly is
   * dropped). A send that throws fails the job `policy-refused`. */
  private issuePrint(job: PrintJob) {
    if (job.reqId) this.reasm.drop(job.reqId)
    job.reqId = this.allocId(); job.sent = false
    if (this.state === 'resuming' || !this.sock || this.sock.readyState !== 1) return
    try {
      this.send({ reqId: job.reqId, type: 'print', token: this.token, from: job.from, to: job.from + job.n - 1 })
    } catch { return job.fail(new StreamSessionError('policy-refused', 'the print request could not be sent'), false) }
    job.sent = true
    this.ensureSweeper()
  }
  private printMaxBlobBytes() {
    const v = this.o.printMaxBlobBytes
    return typeof v === 'number' && v >= 0 && v < PRINT_JOB_MAX_BLOB_BYTES ? v : PRINT_JOB_MAX_BLOB_BYTES
  }
  /** The text messages of the running job: a refusal, `print-start`, `print-done`. */
  private onPrintText(job: PrintJob, m: Record<string, unknown>, data: string) {
    if (m.type === 'refused') {
      // A RENEW race (refused before the job was checked or charged): re-issued once.
      if (m.code === 'session-rotated' && !job.scale && !job.rotatedRetry) { job.rotatedRetry = true; return this.issuePrint(job) }
      const code: PrintRefusalCode = PRINT_REFUSALS.has(m.code as PrintRefusalCode) ? m.code as PrintRefusalCode : 'policy-refused'
      const limit = isCount(m.limit) ? m.limit : undefined, requested = isCount(m.requested) ? m.requested : undefined
      return job.fail(new StreamSessionError(code, code, { ...(limit !== undefined ? { limit } : {}), ...(requested !== undefined ? { requested } : {}) }), false)
    }
    const hostile = (why: string) => job.fail(new StreamSessionError('policy-refused', why), true)
    const tooLarge = (why: string) => job.fail(new StreamSessionError('print-too-large', why), true)
    if (utf8Bytes(data) > TEXT_MESSAGE_BYTES) return hostile(`${String(m.type)} message over 48 KiB of UTF-8`)
    if (m.type === 'print-start') {
      if (job.scale) return hostile('a second print-start')
      const scale = printStart(m, job.n)
      if (!scale) return hostile('print-start does not match the job')
      // The whole job's decoded images, from the manifest sizes at the announced
      // scale, must fit PRINT_JOB_MAX_DECODED before any page is kept.
      if (printDecodedBound(this.manifest.units.list, job.from, job.from + job.n - 1, scale) > PRINT_JOB_MAX_DECODED) return tooLarge('the print job is over the decoded budget')
      job.scale = scale
      return
    }
    if (m.type === 'print-done') {
      if (!job.scale || job.pages.length !== job.n || m.pages !== job.n) return hostile('print-done does not close the job')
      return job.resolve()
    }
    return hostile(`unexpected ${String(m.type)} on a print job`)
  }
  /** One PRINT_RASTER of the running job: checked against the page expected next, then kept as a PNG Blob. */
  private onPrintPage(job: PrintJob, payload: Uint8Array) {
    const hostile = (why: string) => job.fail(new StreamSessionError('policy-refused', why), true)
    if (!job.scale) return hostile('a page before print-start')
    if (job.pages.length >= job.n) return hostile('more pages than announced')
    const index = job.from + job.pages.length, dims = this.manifest.units.list[index]!
    let page: ReturnType<typeof printPage>
    try { page = printPage(payload, index, dims, job.scale) } catch (e) { return hostile((e as Error).message) }
    const { png } = page
    job.bytes += png.byteLength
    if (job.bytes > this.printMaxBlobBytes()) return job.fail(new StreamSessionError('print-too-large', 'the print job is over the blob ceiling'), true)
    // Defence in depth behind the print-start preflight: the checked raster sizes.
    job.decoded += page.w * page.h * 4
    if (job.decoded > PRINT_JOB_MAX_DECODED) return job.fail(new StreamSessionError('print-too-large', 'the print job is over the decoded budget'), true)
    job.pages.push({ unitIndex: index, widthPx: dims.w, heightPx: dims.h, scale: job.scale, png: new Blob([png as BlobPart], { type: 'image/png' }) })
    try { job.onProgress?.(job.pages.length, job.n) } catch (e) { job.fail(e, true) }
  }

  /** Sends the notes request under a fresh reqId (the retired one's partial
   * reassembly is dropped), unless `can.notes` went off meanwhile. A send that
   * throws fails it `policy-refused`. */
  private issueNotes(req: NotesReq) {
    if (req.reqId) { if (this.notesReqs.get(req.reqId) === req) this.notesReqs.delete(req.reqId); this.reasm.drop(req.reqId) }
    req.reqId = this.allocId(); req.sent = false; req.start = undefined; req.bodyCap = 0
    this.notesReqs.set(req.reqId, req)
    if (this.state === 'resuming' || !this.sock || this.sock.readyState !== 1) return
    if (!this.manifest.can.notes) return req.fail(new StreamSessionError('policy-refused', 'notes are off for this session'))
    try {
      this.send({ reqId: req.reqId, type: 'notes', token: this.token, unit: req.unit, scale: req.scale })
    } catch { return req.fail(new StreamSessionError('policy-refused', 'the notes request could not be sent')) }
    req.sent = true
    req.deadline = this.now() + REASSEMBLY_MS
    this.ensureSweeper()
  }
  /** The sent notes request `reqId` names on the current socket. */
  private liveNotes(reqId: unknown): NotesReq | undefined {
    const req = typeof reqId === 'number' ? this.notesReqs.get(reqId) : undefined
    return req?.sent ? req : undefined
  }
  /** The text messages of a notes request: a refusal (`error`, or the rate gate's `refused`), `notes-start`. */
  private onNotesText(req: NotesReq, m: Record<string, unknown>, data: string) {
    if (m.type === 'error' || m.type === 'refused') {
      // A RENEW race (stale jti, refused before anything was charged): re-issued once.
      if (m.code === 'session-rotated' && !req.start && !req.rotatedRetry) { req.rotatedRetry = true; return this.issueNotes(req) }
      const code = NOTES_REFUSALS.has(m.code as StreamErrorCode) ? m.code as StreamErrorCode : 'policy-refused'
      return req.fail(new StreamSessionError(code))
    }
    const hostile = (why: string) => req.fail(new StreamSessionError('policy-refused', why))
    if (utf8Bytes(data) > TEXT_MESSAGE_BYTES) return hostile(`${String(m.type)} message over 48 KiB of UTF-8`)
    if (m.type !== 'notes-start') return hostile(`unexpected ${String(m.type)} on a notes request`)
    if (req.start) return hostile('a second notes-start')
    const h = m.h
    if (m.scale !== req.scale || m.w !== NOTES_WIDTH_CSS * req.scale || !Number.isInteger(h) || (h as number) < 1 || (h as number) > NOTES_MAX_PX) return hostile('notes-start does not match the request')
    const w = m.w as number
    // §14/R10: the declared image's grant, now or never — its frame is already
    // on its way, and waiting in the serial inbox would block the messages whose leases free the room.
    const release = this.admission.tryAcquire(notesGrant(w, h as number))
    if (!release) return req.fail(new StreamSessionError('rate-limited', 'no admission room for the notes image'))
    req.hold(release)
    req.start = { w, h: h as number }
    req.bodyCap = notesBodyCap(w, h as number)
    // A declared image holds its grant: its frame must start arriving in time too.
    req.deadline = this.now() + REASSEMBLY_MS
  }
  /** The one NOTES_RASTER of a notes request: the unit asked, at the announced size. */
  private onNotesFrame(req: NotesReq, payload: Uint8Array) {
    const hostile = (why: string) => req.fail(new StreamSessionError('policy-refused', why))
    if (!req.start) return hostile('a notes image before notes-start')
    if (payload.length < 4) return hostile('truncated notes image')
    const unitIndex = new DataView(payload.buffer, payload.byteOffset, payload.byteLength).getUint32(0, true)
    if (unitIndex !== req.unit) return hostile(`notes image for unit ${unitIndex}, expected ${req.unit}`)
    let r: ReturnType<typeof decodeRasterBody>
    try { r = decodeRasterBody(payload.subarray(4), { maxRgbaBytes: UNIT_RASTER_DECODED_CAP }) } catch (e) { return hostile(`notes raster: ${(e as Error).message}`) }
    if (r.w !== req.start.w || r.h !== req.start.h) return hostile('notes image size is not the announced one')
    req.resolve(r)
  }

  /**
   * Sends the show request under a fresh reqId (the retired one's partial reassembly is dropped),
   * unless `can.present` went off meanwhile. `charged` false only for the stale-jti re-send, whose
   * log slot moves to the new reqId (R30). A charged send waits behind any queued one and for log room.
   */
  private issueShow(req: ShowReq, charged = true) {
    const prev = req.reqId
    if (prev) { if (this.shows.get(prev) === req) this.shows.delete(prev); this.reasm.drop(prev) }
    req.reqId = this.allocId(); req.sent = false; req.start = undefined; req.composited = undefined; req.received = []; req.bytes = 0; req.complete = false; req.admissionShort = false
    if (!charged) this.sendLog.transfer(prev, req.reqId)
    this.shows.set(req.reqId, req)
    if (this.state === 'resuming' || !this.sock || this.sock.readyState !== 1) return
    if (!this.manifest.can.present) return req.fail(new StreamSessionError('policy-refused', 'presenting is off for this session'))
    if (charged && (this.waiting.size || !this.hasRoom(req))) { this.waiting.add(req); return this.scheduleDrain() }
    this.transmitShow(req, charged)
  }
  private transmitShow(req: ShowReq, charged: boolean) {
    this.waiting.delete(req)
    try {
      this.send({ reqId: req.reqId, type: `show-${req.show}`, token: this.token, ...req.fields, scale: req.scale, motion: req.motion })
    } catch { return req.fail(new StreamSessionError('policy-refused', 'the show request could not be sent')) }
    req.sent = true
    req.deadline = this.now() + SHOW_REPLY_MS
    if (charged) {
      // R28/R29: one record per charged send; it holds its slot until the server's first reply.
      this.sendLog.record(req.reqId)
      try { req.onSend?.() } catch { /* a hook never breaks the send */ }
    }
    this.ensureSweeper()
  }
  /** The sent show request `reqId` names on the current socket. */
  private liveShow(reqId: unknown): ShowReq | undefined {
    const req = typeof reqId === 'number' ? this.shows.get(reqId) : undefined
    return req?.sent ? req : undefined
  }
  /**
   * Kind 6 is admitted only for a live show request with its start, short of its declared count, and
   * holding the grant of the message in flight: taken at a message's first fragment, now or never
   * (§14/R10: waiting in the serial inbox would block the messages whose completion frees the room).
   */
  private showAdmits(reqId: number): boolean {
    const req = this.liveShow(reqId)
    if (!req?.start || req.complete || req.received.length >= req.start.messages) return false
    if (req.grant) return true
    const grant = this.admission.tryAcquire(showGrant(req.start.decodedBytes))
    if (!grant) { req.admissionShort = true; return false }
    req.grant = grant
    return true
  }
  /** The text messages of a show request: a refusal, a `diag`, the `*-start`. */
  private onShowText(req: ShowReq, m: Record<string, unknown>, data: string) {
    if (m.type === 'error' || m.type === 'refused') {
      // A RENEW race (stale jti, refused before the rate gate): re-sent once, uncharged.
      if (m.code === 'session-rotated' && !req.start && !req.rotatedRetry) { req.rotatedRetry = true; return this.issueShow(req, false) }
      const code = SHOW_REFUSALS.has(m.code as StreamErrorCode) ? m.code as StreamErrorCode : 'policy-refused'
      return req.fail(new StreamSessionError(code))
    }
    const hostile = (why: string) => req.fail(new StreamSessionError('policy-refused', why))
    if (utf8Bytes(data) > SHOW_START_BYTES) return hostile(`${String(m.type)} message over 64 KiB of UTF-8`)
    // Task 7: diagnostics (forensic-unmarked, morph-composited, step-truncated) may precede the start.
    if (m.type === 'diag') return
    if (m.type !== `show-${req.show}-start`) return hostile(`unexpected ${String(m.type)} on a show-${req.show} request`)
    if (req.start) return hostile('a second start')
    if (m.unit !== req.unit || Object.entries(req.fields).some(([k, v]) => m[k] !== v)) return hostile(`show-${req.show}-start does not match the request`)
    // A closed key set per kind: a track or Morph start also declares its encoded bytes (D23), a plan start never.
    const windowed = req.show !== 'plan'
    const keys = new Set(['reqId', 'type', 'unit', 'messages', 'decodedBytes', ...Object.keys(req.fields), ...(windowed ? ['encodedBytes'] : [])])
    if (Object.keys(m).length !== keys.size || Object.keys(m).some((k) => !keys.has(k))) return hostile(`show-${req.show}-start has another key set`)
    const n = m.messages, decoded = m.decodedBytes, encoded = m.encodedBytes
    if (!Number.isInteger(n) || (n as number) < 1 || (n as number) > SHOW_MAX_MESSAGES[req.show]) return hostile('the declared message count is out of range')
    // §5 admission: the reply's decoded bytes held at once never exceed the show budget. A plan's are all its
    // assets together; a track's (and a Morph pair's) are its live D23 window, at most 8 decoded frames (plus the record).
    if (!Number.isInteger(decoded) || (decoded as number) < 1 || (decoded as number) > SHOW_PLAN_LIMITS.showDecoded) return hostile('the declared decoded bytes are out of range')
    // D23: a windowed reply's encoded PNGs stay retained (and charged) while it plays: within the show budget, and
    // within the kind-6 per-message encoded cap for every declared message.
    if (windowed && (!Number.isInteger(encoded) || (encoded as number) < 1 || (encoded as number) > SHOW_PLAN_LIMITS.showDecoded || (encoded as number) > (n as number) * CAPS[Kind.SHOW_PLAN]![0])) return hostile('the declared encoded bytes are out of range')
    // Nothing is reserved here: each message takes its grant at its first fragment (`showAdmits`).
    req.start = {
      messages: n as number, decodedBytes: decoded as number,
      encodedCap: showEncodedAllowance(decoded as number),
      bodyCap: Math.min(CAPS[Kind.SHOW_PLAN]![1], decoded as number),
      // A plan's retained bytes are bounded by its decoded total; a windowed reply's are exactly its declared encoded bytes.
      retainCap: windowed ? encoded as number : (decoded as number) + (n as number) * SHOW_MESSAGE_SLACK,
    }
    // A declared reply's messages must start arriving in time too.
    req.deadline = this.now() + REASSEMBLY_MS
  }
  /** One kind-6 message of a show request: in its kind's order, for the request's unit (a Morph record: the request's pair). */
  private onShowFrame(req: ShowReq, payload: Uint8Array) {
    const hostile = (why: string) => req.fail(new StreamSessionError('policy-refused', why))
    // Ruling 1: the message is reassembled, so its admission grant is done.
    if (req.grant) { const r = req.grant; req.grant = undefined; r() }
    const start = req.start
    if (!start || req.complete || req.received.length >= start.messages) return hostile('a show message past the declared reply')
    const i = req.received.length, tag = payload[0]
    const want = req.show === 'plan' ? (i === 0 ? 1 : i === 1 ? 3 : 2)
      : req.show === 'track' ? 4
      : i === 0 ? 5 : req.composited ? 4 : 2
    if (tag !== want) return hostile(`show message ${i} has tag ${String(tag)}, expected ${want}`)
    if (tag === 5) {
      let rec: ReturnType<typeof decodeShowMessage>
      try { rec = decodeShowMessage(payload, { unit: req.unit, maxDecoded: start.decodedBytes }) } catch (e) { return hostile(`Morph record: ${(e as Error).message}`) }
      if (rec.tag !== 5) return hostile('not a Morph record')
      const f = req.fields
      // Task 4 ruling: the record is the pair asked for, never another one.
      if (rec.morph.from !== f.from || rec.morph.to !== f.to || rec.morph.fromStep !== f.fromStep) return hostile('the Morph record is not the pair requested')
      if (rec.morph.composited && start.messages !== 1 + rec.morph.composited.count) return hostile('the composited Morph does not match the declared reply')
      req.composited = !!rec.morph.composited
    } else if (tag !== 1) {
      // An asset: `u32 LE unit` right after the tag must be the request's (the codec re-checks it all in decodeBundle).
      if (payload.length < 21) return hostile('a truncated show asset')
      const unit = new DataView(payload.buffer, payload.byteOffset, payload.byteLength).getUint32(1, true)
      if (unit !== req.unit) return hostile(`show asset for unit ${unit}, expected ${req.unit}`)
    }
    req.bytes += payload.length
    if (req.bytes > start.retainCap) return hostile('the show reply is over its declared bytes')
    // Ruling 5: a retained payload is charged to the show workspace at its encoded bytes.
    const lease = req.workspace.lease(payload.length, 'remote-show:message')
    if (!lease) return req.fail(new StreamSessionError('workspace-full', 'no workspace room for a show message'))
    req.leases.push(lease)
    req.received.push(payload)
    req.deadline = this.now() + REASSEMBLY_MS
    if (req.received.length < start.messages) return
    // Complete. It settles once the inbox has processed what was queued with it, so a surplus
    // message already received rejects the whole reply (D1 has no terminator: a later one is unsolicited).
    req.complete = true
    void this.inbox.then(() => { if (this.shows.get(req.reqId) === req) req.resolve(req.received) })
  }

  // ── piece 5 media ──────────────────────────────────────────────────────

  private flushCursor() {
    this.cursorTimer = undefined
    const unit = this.cursorUnit
    this.cursorUnit = undefined
    if (unit === undefined || this.state !== 'open' || this.sock?.readyState !== 1) return
    try { this.send({ type: 'media-cursor', unit }) } catch { return }
    this.cursorAt = this.now()
  }
  private cancelCursor() {
    if (this.cursorTimer) { clearTimeout(this.cursorTimer); this.cursorTimer = undefined }
    this.cursorUnit = undefined
  }
  private issueMediaShow(req: MediaShowReq) {
    if (req.reqId && this.mediaShows.get(req.reqId) === req) this.mediaShows.delete(req.reqId)
    req.reqId = this.allocId(); req.sent = false
    this.mediaShows.set(req.reqId, req)
    if (this.state === 'resuming' || !this.sock || this.sock.readyState !== 1) return
    if (this.manifest.can.media !== true) return req.resolve({ refused: 'media-unavailable' })
    try { this.send({ reqId: req.reqId, type: 'media-show', token: this.token, unit: req.unit }) } catch { return req.resolve({ refused: 'policy-refused' }) }
    req.sent = true
  }
  private liveMediaShow(reqId: unknown): MediaShowReq | undefined {
    const req = typeof reqId === 'number' ? this.mediaShows.get(reqId) : undefined
    return req?.sent ? req : undefined
  }
  private onMediaShowText(req: MediaShowReq, m: Record<string, unknown>, data: string) {
    if (m.type === 'error' || m.type === 'refused') {
      // The server's shared `refused session-rotated` (ws.ts mediaOp): re-sent once.
      if (m.type === 'refused' && m.code === 'session-rotated' && !req.rotatedRetry) { req.rotatedRetry = true; return this.issueMediaShow(req) }
      return req.resolve({ refused: m.code === 'rate-limited' || m.code === 'session-rotated' ? m.code : 'policy-refused' })
    }
    try {
      if (utf8Bytes(data) > MEDIA_WIRE_LIMITS.textBytes) throw new Error('over 64 KiB')
      if (m.type === 'media-show-ok') return req.resolve({ queued: parseMediaShowOk(m).queued })
      if (m.type === 'media-refused') return req.resolve({ refused: parseMediaRefused(m).reason })
    } catch { /* fail closed below */ }
    req.resolve({ refused: 'policy-refused' })
  }

  /** Sends the media request under a fresh reqId (the retired one's partial reassembly is dropped). `charged` false
   * only for the stale-jti re-send, whose pacing slot moves to the new reqId (as R30). */
  private issueMedia(req: MediaReq, charged = true) {
    const prev = req.reqId
    if (prev) { if (this.mediaReqs.get(prev) === req) this.mediaReqs.delete(prev); this.reasm.drop(prev) }
    req.reqId = this.allocId(); req.sent = false; req.start = undefined; req.chunks = []; req.bytes = 0; req.complete = false; req.deadline = Infinity
    if (!charged) this.mediaLog.transfer(prev, req.reqId)
    this.mediaReqs.set(req.reqId, req)
    if (this.state !== 'open' || !this.sock || this.sock.readyState !== 1) return req.resolve({ refused: 'session-rotated' })
    if (this.manifest.can.media !== true) return req.resolve({ refused: 'media-unavailable' })
    // The stale-token re-send keeps its slot, its grant and its room.
    if (!charged) return this.transmitMedia(req, false)
    this.mediaWaiting.add(req)
    this.drainMedia()
  }
  /** Ruling 3: a request for a slide other than the viewer's (a request without `unit` is the viewer's). */
  private mediaAhead(req: MediaReq) { return req.unit !== undefined && this.mediaCurrent !== undefined && req.unit !== this.mediaCurrent }
  /** Ruling 4: the request's admission grant and workspace room, now or not yet (it waits unsent, spending nothing). */
  private mediaReserve(req: MediaReq): boolean {
    if (!req.grant) {
      const grant = this.admission.tryAcquire(MEDIA_REQUEST_GRANT)
      if (!grant) return false
      req.grant = grant
    }
    if (!req.reserved) {
      let ok = false
      try { ok = req.room.reserve(MEDIA_WIRE_LIMITS.audioBytes) === true } catch { ok = false }
      if (!ok) {
        const r = req.grant; req.grant = undefined; r()
        // Woken when the workspace gives bytes back, never polled.
        if (!req.unwake) { try { req.unwake = req.room.onFree?.(() => this.mediaWake()) } catch { req.unwake = undefined } }
        return false
      }
      req.reserved = true
      if (req.unwake) { const u = req.unwake; req.unwake = undefined; u() }
    }
    return true
  }
  /** An event that may have freed a slot, a grant or room: drain once, soon (coalesced). */
  private mediaWake() {
    if (this.mediaDraining || !this.mediaWaiting.size) return
    this.scheduleMediaDrain(0)
  }
  private transmitMedia(req: MediaReq, charged: boolean) {
    this.mediaWaiting.delete(req)
    if (req.unwake) { const u = req.unwake; req.unwake = undefined; u() }
    try {
      this.send({ reqId: req.reqId, type: 'media-request', token: this.token, mediaId: req.mediaId, ...(req.unit !== undefined ? { unit: req.unit } : {}) })
    } catch { return req.resolve({ refused: 'policy-refused' }) }
    req.sent = true
    // D12: one slot per counted send; it holds until the server's first reply for this reqId, then a span.
    if (charged) this.mediaLog.record(req.reqId, this.mediaAhead(req))
    this.ensureSweeper()
  }
  /** The first server reply for a media send starts its span; a waiting send may now get a timed slot. */
  private mediaAnswered(reqId: number) {
    if (this.mediaLog.answered(reqId) && this.mediaWaiting.size) this.scheduleMediaDrain(0)
  }
  /** Sends what has a slot and room: the current slide's requests first, then look-ahead, each oldest first. */
  private drainMedia() {
    if (this.mediaDrainTimer) { clearTimeout(this.mediaDrainTimer); this.mediaDrainTimer = undefined }
    if (this.state !== 'open' || !this.sock || this.sock.readyState !== 1) return
    this.mediaDraining = true
    try {
      const order = [...this.mediaWaiting].sort((a, b) => Number(this.mediaAhead(a)) - Number(this.mediaAhead(b)))
      for (const req of order) {
        if (this.mediaReqs.get(req.reqId) !== req) { this.mediaWaiting.delete(req); continue }
        const ahead = this.mediaAhead(req)
        if (!this.mediaLog.room(ahead)) { if (!ahead) break; continue }
        // Short of a grant or room: it waits for the event that frees them (`mediaWake`).
        if (!this.mediaReserve(req)) continue
        this.transmitMedia(req, true)
      }
    } finally { this.mediaDraining = false }
    // A timer only for a request waiting on a pacing slot that will age out; one short of room or a grant has a slot
    // now and waits for its event, and a slot still awaiting its reply is freed by `mediaAnswered`.
    let ms = Infinity
    for (const req of this.mediaWaiting) {
      const ahead = this.mediaAhead(req)
      if (!this.mediaLog.room(ahead)) ms = Math.min(ms, this.mediaLog.waitMs(ahead))
    }
    if (Number.isFinite(ms)) this.scheduleMediaDrain(Math.max(ms, 0))
  }
  private scheduleMediaDrain(ms: number) {
    if (!this.mediaWaiting.size) return
    if (this.mediaDrainTimer) clearTimeout(this.mediaDrainTimer)
    this.mediaDrainTimer = setTimeout(() => this.drainMedia(), ms)
  }
  private liveMedia(reqId: unknown): MediaReq | undefined {
    const req = typeof reqId === 'number' ? this.mediaReqs.get(reqId) : undefined
    return req?.sent ? req : undefined
  }
  /** A stale-token refusal of a live media request (or show) that onText re-sends: the server never counted it. */
  private mediaRotatedResend(m: Record<string, unknown>) {
    if (m.code !== 'session-rotated' || m.type !== 'refused') return false
    const req = this.liveMedia(m.reqId)
    return !!req && !req.start && !req.rotatedRetry
  }
  /** The bytes a started request may still receive. */
  private mediaLeft(req: MediaReq | undefined) { return req?.start ? req.start.bytes - req.bytes : 0 }
  /** Kind 9 is admitted only for a live, started request short of its declared chunks and bytes. It holds its
   * admission grant from its send (ruling 4), so a chunk never finds the admission short. */
  private mediaAdmits(reqId: number): boolean {
    const req = this.liveMedia(reqId)
    return !!req?.start && !!req.grant && !req.complete && req.chunks.length < req.start.chunks && this.mediaLeft(req) > 0
  }
  /** The text messages of a media request: `media-start`, `media-refused`, the shared stale-token refusal. */
  private onMediaText(req: MediaReq, m: Record<string, unknown>, data: string) {
    if (m.type === 'error' || m.type === 'refused') {
      // A RENEW race (stale jti, refused before the media rate): the server's shared `refused session-rotated`
      // (ws.ts mediaOp), re-sent once on the same pacing slot. The same test as `mediaRotatedResend`.
      if (this.mediaRotatedResend(m)) { req.rotatedRetry = true; return this.issueMedia(req, false) }
      return req.resolve({ refused: m.code === 'rate-limited' || m.code === 'session-rotated' ? m.code : 'policy-refused' })
    }
    const hostile = () => req.resolve({ refused: 'policy-refused' })
    if (utf8Bytes(data) > MEDIA_WIRE_LIMITS.textBytes) return hostile()
    if (m.type === 'media-refused') {
      let r: ReturnType<typeof parseMediaRefused>
      try { r = parseMediaRefused(m) } catch { return hostile() }
      if (r.mediaId !== undefined && r.mediaId !== req.mediaId) return hostile()
      return req.resolve({ refused: r.reason })
    }
    if (m.type !== 'media-start' || req.start) return hostile()
    let start: MediaStart
    try { start = parseMediaStart(m) } catch { return hostile() }
    if (start.mediaId !== req.mediaId) return hostile()
    // The reserved cap shrinks to the file (start.bytes ≤ the 32 MiB cap, parseMediaStart).
    try { req.room.fit(start) } catch { return req.resolve({ refused: 'resource-limit' }) }
    if (this.liveMedia(req.reqId) !== req) return
    req.start = start
    req.deadline = this.now() + MEDIA_CHUNK_MS
  }
  /** One kind-9 chunk of a started request; at the declared count Σ must be exactly the declared bytes. */
  private onMediaFrame(req: MediaReq, payload: Uint8Array) {
    const hostile = () => req.resolve({ refused: 'policy-refused' })
    const start = req.start
    if (!start || req.complete || req.chunks.length >= start.chunks) return hostile()
    if (payload.length > this.mediaLeft(req)) return hostile()
    req.chunks.push(payload)
    req.bytes += payload.length
    req.deadline = this.now() + MEDIA_CHUNK_MS
    if (req.chunks.length < start.chunks) return
    if (req.bytes !== start.bytes) return hostile()
    // Complete. It settles once the inbox has processed what was queued with it, so a surplus chunk already
    // received refuses the whole delivery.
    req.complete = true
    void this.inbox.then(() => { if (this.mediaReqs.get(req.reqId) === req) req.resolve({ chunks: req.chunks, start }) })
  }

  /** A re-issued request's consumer first learns its earlier answer is void. */
  private reissueText(req: TextReq) {
    if (req.sent && !this.deliver(req, { type: 'restart' })) return
    this.issueText(req)
  }
  /** Hands `m` to the request's consumer; false once the request has settled
   * (a throwing consumer rejects it, a consumer may abort it). */
  private deliver(req: TextReq, m: TextMessage): boolean {
    try { req.on(m) } catch (e) { req.reject(e) }
    return this.texts.get(req.reqId) === req
  }
  private onTextAnswer(req: TextReq, m: Record<string, unknown>, bytes: number) {
    if (m.type === 'refused') {
      // A RENEW race (refused before the op ran): a search/select is retried once.
      if (m.code === 'session-rotated' && REISSUED.has(req.request.type) && !req.rotatedRetry) { req.rotatedRetry = true; return this.reissueText(req) }
      if (SHEET_SORT_TYPES.has(req.request.type)) return req.reject(this.sortRefusal(m))
      // Task 14a fix round 1: a sheet text op under a view whose sort data could not be prepared.
      if (m.code === 'view-refused' && m.reason === 'too-large' && SHEET_TEXT_TYPES.has(req.request.type)) return req.reject(this.sortRefusal(m))
      const code: TextRefusalCode = TEXT_REFUSALS.has(m.code as TextRefusalCode) ? m.code as TextRefusalCode : 'policy-refused'
      const limit = isCount(m.limit) ? m.limit : undefined, requested = isCount(m.requested) ? m.requested : undefined
      return req.reject(new StreamSessionError(code, code, { ...(limit !== undefined ? { limit } : {}), ...(requested !== undefined ? { requested } : {}) }))
    }
    if (m.type === 'sheet-order' && SHEET_ORDER_TYPES.has(req.request.type)) return this.onOrderPart(req, m, bytes)
    // Over-limit answers fail closed (never truncated); the session carries on.
    if (bytes > TEXT_MESSAGE_BYTES) return req.reject(new StreamSessionError('policy-refused', `${String(m.type)} message over 48 KiB of UTF-8`))
    const msg = textMessage(req.request, m, req.seq, { unitCount: this.manifest.units.count, sheetCount: this.manifest.sheets?.length ?? 0 })
    if (!msg) return req.reject(new StreamSessionError('policy-refused', `malformed ${String(m.type)} answer`))
    const over = admit(req.tally, msg)
    if (over) return req.reject(new StreamSessionError('policy-refused', over))
    if ('seq' in msg) req.seq++
    if (this.deliver(req, msg) && isTerminal(msg)) req.resolve()
  }

  /** A Stage 4c refusal: its code when it is one (SORT_REFUSALS), with the local refusal of a `view-refused` (P13);
   * a `view-refused` off the P13 contract, or any other code, is `policy-refused`. A local refusal that carries a
   * message is the error's message, so a caller that shows the error (the value-list dropdown) shows the local text. */
  private sortRefusal(m: Record<string, unknown>): StreamSessionError {
    const code: SortRefusalCode = SORT_REFUSALS.has(m.code as SortRefusalCode) ? m.code as SortRefusalCode : 'policy-refused'
    if (code !== 'view-refused') return new StreamSessionError(code)
    const refusal = viewRefusal(m)
    if (!refusal) return new StreamSessionError('policy-refused', 'malformed view-refused')
    return new StreamSessionError('view-refused', 'message' in refusal ? refusal.message : `view-refused: ${refusal.reason}`, { refusal })
  }
  /** One `sheet-order` part (P7). Fail closed on arrival: over 64 KiB, a `seq` that is not the next, past 160 parts.
   * On `last: true` the parts decode as one answer (`decodeSheetOrder`), which must name the sheet asked and, for a
   * sort or filter, no older viewGen than the request's. */
  private onOrderPart(req: TextReq, m: Record<string, unknown>, bytes: number) {
    const r = req.request as Extract<TextRequest, { type: 'sheet-sort' | 'sheet-filter' | 'sheet-order' }>
    const hostile = (why: string) => req.reject(new StreamSessionError('policy-refused', why))
    if (bytes > LAYOUT_PART_BYTES) return hostile('a sheet-order part over 64 KiB')
    if (m.seq !== req.parts.length) return hostile(`sheet-order part ${String(m.seq)} out of order`)
    if (req.parts.length >= ORDER_LIMITS.parts) return hostile(`more than ${ORDER_LIMITS.parts} sheet-order parts`)
    req.parts.push(m)
    if (m.last !== true) return
    let order: SheetOrder
    try { order = decodeSheetOrder(req.parts) } catch (e) { return hostile((e as Error).message) } finally { req.parts = [] }
    if (order.head.sheetId !== r.sheetId) return hostile(`an order of sheet ${order.head.sheetId}, asked for ${r.sheetId}`)
    if (r.type !== 'sheet-order' && order.head.viewGen < r.viewGen) return hostile(`an order at viewGen ${order.head.viewGen}, below ${r.viewGen}`)
    if (this.deliver(req, { type: 'sheet-order', order })) req.resolve()
  }

  private now() { return (this.o.now ?? (() => performance.now()))() }
  /** True once the session has ended: read synchronously at paint time (nothing paints after end). */
  isEnded(): boolean { return this.state === 'closed' }

  private allocId() { const id = this.nextReqId; this.nextReqId = id >= 0xfffffffe ? 1 : id + 1; return id }
  private send(m: object) { this.sock?.send(JSON.stringify(m)) }

  private connect(extra: object): Promise<Manifest> {
    const gen = ++this.gen
    this.reasm = new Reassembler({
      acceptedVersions: new Set([1]),
      now: () => this.now(),
      expects: (reqId, kind) => (kind === Kind.MANIFEST ? reqId === this.helloReqId && !!this.handshake
        // PRINT_RASTER only ever for the running, sent print job.
        : kind === Kind.PRINT_RASTER ? this.livePrint(reqId) !== undefined
        // NOTES_RASTER only ever for a live, sent notes request holding its declared grant.
        : kind === Kind.NOTES_RASTER ? this.liveNotes(reqId)?.start !== undefined
        // SHOW_PLAN only ever for a live, sent show request holding its declared grant, short of its declared count.
        : kind === Kind.SHOW_PLAN ? this.showAdmits(reqId)
        // MEDIA_CHUNK only ever for a live, started media request short of its declared chunks and bytes.
        : kind === Kind.MEDIA_CHUNK ? this.mediaAdmits(reqId)
        // XLSX_TILE only ever for a live, sent tile batch with tiles still pending.
        : kind === Kind.XLSX_TILE ? this.sheet.expectsTile(reqId)
        : this.units.has(reqId) && UNIT_KINDS.has(kind)),
      // A show message's declared total is held to its request's encoded allowance (the grant's encoded
      // part) as well as the kind cap, before any fragment of it is copied.
      encodedCap: (k, reqId) => Math.min(CAPS[k]?.[0] ?? 0, k === Kind.SHOW_PLAN ? this.liveShow(reqId)?.start?.encodedCap ?? 0
        // A stored chunk is its payload plus the 4-byte whole CRC: never past the bytes its start still declares.
        : k === Kind.MEDIA_CHUNK ? this.mediaLeft(this.liveMedia(reqId)) + 4 : Infinity),
      // A unit response may never decode past the bytes its request was admitted for.
      decodedCap: (k, reqId) => Math.min(CAPS[k]?.[1] ?? 0, k === Kind.MANIFEST ? Infinity
        : k === Kind.PRINT_RASTER ? this.livePrint(reqId)?.pageCap ?? 0
        : k === Kind.NOTES_RASTER ? this.liveNotes(reqId)?.bodyCap ?? 0
        : k === Kind.SHOW_PLAN ? this.liveShow(reqId)?.start?.bodyCap ?? 0
        : k === Kind.MEDIA_CHUNK ? this.mediaLeft(this.liveMedia(reqId))
        // A tile is held to the kind cap (its body is checked against 512² before anyone decodes it).
        : k === Kind.XLSX_TILE ? (this.sheet.expectsTile(reqId) ? Infinity : 0)
        : this.units.get(reqId)?.grant ?? 0),
    })
    return new Promise<Manifest>((resolve, reject) => {
      this.handshake = { resolve, reject }
      let sock: StreamClient
      try { sock = (this.o.client ?? defaultClient)(this.source) } catch {
        this.handshake = undefined
        reject(new StreamSessionError('connect-failed'))
        // A resume whose transport cannot even be built retries like a drop.
        if (this.state === 'resuming') this.scheduleResume()
        return
      }
      this.sock = sock
      sock.binaryType = 'arraybuffer'
      const live = () => gen === this.gen
      sock.addEventListener('open', () => {
        if (!live()) return
        this.helloReqId = this.allocId()
        // S4 §6.10: `features` only when the host opted in, on the first HELLO and on every resume.
        const features = this.o.features?.length ? { features: [...this.o.features] } : {}
        this.send({ reqId: this.helloReqId, type: 'hello', client: 'officeview/1.0', recVersions: [1], ...extra, ...features })
      })
      sock.addEventListener('message', (e) => { if (live()) void this.onMessage((e as MessageEvent).data) })
      sock.addEventListener('close', (e) => { if (live()) this.onClose((e as CloseEvent).code) })
    })
  }

  private async resolveFaces(m: Manifest): Promise<string[]> {
    const all = m.recorder.requiredFaces.map((f) => f.id)
    if (!all.length) return []
    if (!this.o.faces) return all
    let timer: ReturnType<typeof setTimeout> | undefined
    const deadline = new Promise<string[]>((r) => { timer = setTimeout(() => r(all), READY_FACE_BUDGET_MS) })
    try {
      const missing = await Promise.race([this.o.faces(m).catch(() => all), deadline])
      return all.filter((id) => missing.includes(id))
    } finally { clearTimeout(timer) }
  }

  private ready() {
    this.send({ reqId: this.allocId(), type: 'ready', tokenJti: jtiOf(this.token) ?? '', ...(this.missingFaces.length ? { missingFaces: this.missingFaces } : {}) })
    if (this.missingFaces.length) this.o.onNotice?.({ code: 'face-missing' })
  }

  /** The running print job when `reqId` names it on the current socket. */
  private livePrint(reqId: unknown): PrintJob | undefined {
    const job = this.printJob
    return job && job.sent && job.reqId === reqId ? job : undefined
  }

  private onMessage(data: unknown) {
    // The receipt guard runs on arrival, before anything is queued or buffered.
    const size = typeof data === 'string' ? data.length : data instanceof ArrayBuffer ? data.byteLength : (data as Blob).size
    if (size > FRAGMENT_CAP) return this.end(new StreamSessionError('oversized-frame'), 4007, 'oversized-frame')
    // R29: any fragment for a unit send is evidence the server received it (also for an aborted request).
    if (data instanceof ArrayBuffer && data.byteLength >= HEADER_BYTES) { const id = new DataView(data).getUint32(6, true); this.unitAnswered(id); this.mediaAnswered(id); this.sheet.touch(id) }
    const gen = this.gen
    this.inbox = this.inbox.then(async () => {
      if (gen !== this.gen) return
      if (typeof data === 'string') return this.onText(data)
      if (!(data instanceof ArrayBuffer)) return
      const res = await this.reasm.push(new Uint8Array(data))
      if (gen !== this.gen || !res) return
      await this.onFrame(res)
    }).catch(() => {})
  }

  private onText(data: string) {
    let m: Record<string, unknown>
    try { m = JSON.parse(data) } catch { return }
    // R29: any reply starts its send's span — except a stale-token refusal about to be
    // re-sent (R30): the server never counted it, and its slot passes to the re-send.
    if (typeof m.reqId === 'number' && !this.rotatedResend(m)) this.unitAnswered(m.reqId)
    // D12: likewise for a media send's pacing slot; a `rate-limited` media refusal blocks the media log (also when the
    // request was aborted meanwhile).
    if (typeof m.reqId === 'number' && !this.mediaRotatedResend(m)) this.mediaAnswered(m.reqId)
    if (m.type === 'media-refused' && m.reason === 'rate-limited' && typeof m.reqId === 'number' && this.mediaLog.has(m.reqId)) this.mediaLog.refused()
    // R28: a show refusal (`error`) of a charged send blocks the log before the caller hears of it —
    // also when the request was aborted meanwhile (a notes refusal's reqId is never in the log).
    if (m.type === 'error' && m.code === 'rate-limited' && typeof m.reqId === 'number' && this.sendLog.has(m.reqId)) this.sendLog.refused()
    if (m.type === 'renew' && typeof m.token === 'string' && typeof m.jti === 'string' && jtiOf(m.token) === m.jti) {
      this.send({ reqId: this.allocId(), type: 'renew-ack', jti: m.jti })
      this.token = m.token
      return
    }
    // The run this session's workbook was waiting for has ended. The manifest's notice follows: fresh results are
    // ready for the next open, or the saved ones stand. Nothing this session shows changes under the viewer.
    if (m.type === PYTHON_STATE_MESSAGE && m.reqId === undefined) {
      if ((m.state !== 'ready' && m.state !== 'saved') || !this.manifest.notices.includes(PYTHON_RUNNING_CODE)) return
      const now = m.state === 'ready' ? PYTHON_READY_CODE : PYTHON_NOTICE_CODE
      this.manifest = { ...this.manifest, notices: this.manifest.notices.map((n) => n === PYTHON_RUNNING_CODE ? now : n) }
      this.o.onNotice?.({ code: now })
      for (const l of [...this.manifestListeners]) { try { l() } catch { /* a listener never breaks the session */ } }
      return
    }
    // Stage 4a: a live `sheet-layout` or `tiles` request's answer.
    if (this.sheet.onText(m, data)) return
    const job = this.livePrint(m.reqId)
    if (job) return this.onPrintText(job, m, data)
    const notes = this.liveNotes(m.reqId)
    if (notes) return this.onNotesText(notes, m, data)
    const show = this.liveShow(m.reqId)
    if (show) return this.onShowText(show, m, data)
    const media = this.liveMedia(m.reqId)
    if (media) return this.onMediaText(media, m, data)
    const mediaShow = this.liveMediaShow(m.reqId)
    if (mediaShow) return this.onMediaShowText(mediaShow, m, data)
    const text = typeof m.reqId === 'number' ? this.texts.get(m.reqId) : undefined
    // Only text-service answers are held to 48 KiB (refused/diag are control messages).
    if (text) return this.onTextAnswer(text, m, TEXT_ANSWER_TYPES.has(m.type as string) || m.type === 'sheet-order' ? utf8Bytes(data) : 0)
    if (m.type === 'refused' && typeof m.reqId === 'number') {
      const req = this.units.get(m.reqId)
      // R28: the log blocks every charged unit send (any caller) before the caller
      // hears of it — also when the refused request was aborted meanwhile.
      if (m.code === 'rate-limited' && (this.sendLog.has(m.reqId) || req)) this.sendLog.refused()
      if (!req) return
      if (m.code === 'session-rotated' && !req.rotatedRetry) { req.rotatedRetry = true; return this.issue(req, false) }
      const code = m.code === 'rate-limited' || m.code === 'session-rotated' ? m.code : 'policy-refused'
      req.reject(new StreamSessionError(code))
    }
  }

  private async onFrame(res: FrameResult) {
    if (!res.ok) {
      // Fail closed: any rejected frame on the print job fails the job.
      const job = this.livePrint(res.reqId)
      if (job) return job.fail(new StreamSessionError('policy-refused', `print frame rejected: ${res.reason}`), true)
      const notes = this.liveNotes(res.reqId)
      if (notes) return notes.fail(new StreamSessionError('policy-refused', `notes frame rejected: ${res.reason}`))
      // Fail closed: a kind-6 message before the start or past the declared count, over a cap, or malformed.
      const show = this.liveShow(res.reqId)
      if (show) return show.fail(show.admissionShort ? new StreamSessionError('admission', 'no admission room for a show message') : new StreamSessionError('policy-refused', `show frame rejected: ${res.reason}`))
      // Fail closed: a chunk before the start, past the declared count or bytes, over a cap, or malformed.
      const media = this.liveMedia(res.reqId)
      // Its grant is held from the send (ruling 4): a rejection is never an admission shortfall.
      if (media) return media.resolve({ refused: 'policy-refused' })
      // A rejected tile message is dropped: the batch goes on (its tiles-done refuses what never arrived).
      if (res.reqId !== undefined && this.sheet.expectsTile(res.reqId)) return
      const req = res.reqId !== undefined ? this.units.get(res.reqId) : undefined
      if (req) this.retryOrFail(req)
      else if (res.reqId !== undefined && res.reqId === this.helloReqId && this.handshake) this.end(new StreamSessionError('manifest-invalid'), 1000)
      return
    }
    if (res.kind === Kind.MANIFEST) return this.onManifest(res.payload)
    if (res.kind === Kind.PRINT_RASTER) {
      // A message that completed after its job settled is dropped.
      const job = this.livePrint(res.reqId)
      return job && this.onPrintPage(job, res.payload)
    }
    if (res.kind === Kind.NOTES_RASTER) {
      // A message that completed after its request settled is dropped.
      const notes = this.liveNotes(res.reqId)
      return notes && this.onNotesFrame(notes, res.payload)
    }
    if (res.kind === Kind.SHOW_PLAN) {
      // A message that completed after its request settled is dropped.
      const show = this.liveShow(res.reqId)
      return show && this.onShowFrame(show, res.payload)
    }
    if (res.kind === Kind.MEDIA_CHUNK) {
      // A chunk that completed after its request settled is dropped.
      const media = this.liveMedia(res.reqId)
      return media && this.onMediaFrame(media, res.payload)
    }
    // Checked (and dropped when it is not a pending tile of its batch) by the channel.
    if (res.kind === Kind.XLSX_TILE) return this.sheet.onTileFrame(res.reqId, res.payload)
    const req = this.units.get(res.reqId)
    if (!req) return
    try {
      if (res.kind === Kind.ASSET_DEFINE) {
        // §14: one request's assets stay inside the allowance it was admitted for.
        req.assetBytes += res.payload.length
        if (req.assetBytes > ASSET_ALLOWANCE) throw new Error('asset allowance exceeded')
        const defined = await decodeAssets(res.payload, req.assets)
        if (this.units.get(res.reqId) !== req) return
        for (const a of defined) req.assets.set(a.id, a)
        return
      }
      const u = decodeUnit(res.payload)
      if (u.unitId !== req.index) throw new Error('unit id mismatch')
      if (res.kind === Kind.UNIT_RASTER && u.discriminator === 2) {
        const dims = this.manifest.units.list[req.index]!
        const r = decodeRasterBody(u.body, { maxRgbaBytes: Math.min(UNIT_RASTER_DECODED_CAP, req.grant), webp: this.webp })
        // The raster must be the unit at the requested bucket (server surfaces are ceil(w·bucket) ≤ w·bucket).
        if (r.w > dims.w * req.bucket || r.h > dims.h * req.bucket) throw new Error('raster larger than the requested unit')
        return req.resolve({ kind: 'raster', w: r.w, h: r.h, png: r.png })
      }
      if (res.kind === Kind.UNIT_COMMANDS && u.discriminator === 1) return req.resolve({ kind: 'commands', ops: u.body, assets: req.assets })
      throw new Error('unexpected unit kind')
    } catch {
      if (this.units.get(res.reqId) === req) this.retryOrFail(req)
    }
  }

  /** §7.6/§10: a unit that fails validation is re-requested once, then fails. */
  private retryOrFail(req: UnitReq) {
    if (req.retried) { this.o.onNotice?.({ code: 'unit-failed', unit: req.index }); return req.reject(new StreamSessionError('unit-failed')) }
    req.retried = true
    this.issue(req)
  }

  private onManifest(payload: Uint8Array) {
    const hs = this.handshake
    if (!hs) return
    this.handshake = undefined
    let v: ReturnType<typeof validateManifest>
    try { v = validateManifest(JSON.parse(new TextDecoder().decode(payload))) } catch { v = { ok: false, field: '$' } }
    if (!v.ok) { hs.reject(new StreamSessionError('manifest-invalid', `manifest field ${v.field}`)); return this.end(new StreamSessionError('manifest-invalid'), 1000) }
    hs.resolve(v.manifest)
  }

  private onClose(code: number) {
    const hs = this.handshake
    const name = closeName(code)
    if (this.state === 'closed') return
    // A resume the server refuses: it no longer knows the session (another instance took over, or it restarted
    // without a drain). The viewer and the document are what they were, so a new session may open.
    if (name && name !== 'oversized-frame') return this.end(new StreamSessionError(name, name, { reopen: name === 'auth-failed' && this.state === 'resuming' }))
    // The server is shutting down and says so. Its sessions go with it: nothing to resume, a new session to open.
    if (code === SERVICE_RESTART && this.manifest) return this.end(new StreamSessionError('connect-failed', 'the server is restarting', { reopen: true }))
    const abnormal = code === 1001 || code === 1006 || code === 1000 || code === 1005
    // Before the first MANIFEST there is nothing to resume.
    if (!this.manifest) { hs?.reject(new StreamSessionError('connect-failed')); this.handshake = undefined; return this.end(new StreamSessionError('connect-failed')) }
    if (!abnormal) return this.end(new StreamSessionError('connect-failed'))
    if (hs) { this.handshake = undefined; hs.reject(new StreamSessionError('connect-failed')) }
    this.sock = undefined
    this.setState('resuming')
    // A sent copy/a11y may already have been answered and counted: never re-issued.
    for (const req of [...this.texts.values()]) {
      if (req.sent && !REISSUED.has(req.request.type)) req.reject(new StreamSessionError('session-rotated', 'the session resumed with this request in flight'))
    }
    // The server stops (and keeps charged) a job whose socket went: never re-issued.
    if (this.printJob?.sent) this.printJob.fail(new StreamSessionError('session-rotated', 'the session resumed with a print job in flight'), false)
    // Likewise a sent notes request (the server audits each one): never re-issued.
    for (const req of [...this.notesReqs.values()]) if (req.sent) req.fail(new StreamSessionError('session-rotated', 'the session resumed with a notes request in flight'))
    // Likewise a sent show request (the server charged and audited it; a re-issue is a second charge).
    for (const req of [...this.shows.values()]) if (req.sent) req.fail(new StreamSessionError('session-rotated', 'the session resumed with a show request in flight'))
    // D1: a socket close is the server's implicit media-end: every media request, sent or waiting, is void.
    this.cancelCursor()
    if (this.mediaDrainTimer) { clearTimeout(this.mediaDrainTimer); this.mediaDrainTimer = undefined }
    for (const req of [...this.mediaReqs.values()]) req.resolve({ refused: 'session-rotated' })
    for (const req of [...this.mediaShows.values()]) if (req.sent) req.resolve({ refused: 'session-rotated' })
    // Review Focus 1: tile batches and layouts in flight wait for the resume, which re-sends what is still pending.
    this.sheet.onDrop()
    this.scheduleResume()
  }

  /** Next bounded resume attempt, or the terminal failure once they are spent. */
  private scheduleResume() {
    // The server cannot be reached to resume (it stopped without a drain and is not back yet, or the network is
    // down): the session is gone from here, and a new one may open once it can be reached.
    if (this.resumeAttempt >= RESUME_BACKOFF_MS.length) return this.end(new StreamSessionError('connect-failed', 'connect-failed', { reopen: true }))
    const delay = RESUME_BACKOFF_MS[this.resumeAttempt++]!
    setTimeout(() => { if (this.state === 'resuming') void this.resume() }, delay)
  }

  private async resume() {
    const prior = this.manifest
    let m: Manifest
    // The viewer's own token goes again with the resume: the server re-runs `authorize`, and a host that knows the
    // viewer by that token (the HTTP callback, say) has nothing else to know them by.
    try { m = await this.connect({ ...(this.source.token !== undefined ? { token: this.source.token } : {}), resume: { sid: prior.session.sid, resumeProof: this.token } }) } catch { return }
    if (this.state !== 'resuming') return
    if (m.docRef !== prior.docRef || m.layoutFingerprint !== prior.layoutFingerprint || m.session.sid !== prior.session.sid || m.units.count !== prior.units.count
      // Stage 4a: the sheet mode and its sheet list are fixed for the sid.
      || m.sheetMode !== prior.sheetMode || JSON.stringify(m.sheets ?? null) !== JSON.stringify(prior.sheets ?? null)
      // Stage 4b: so are the sheet-view ops (`RemoteSheets.view` is read once).
      || m.sheetView !== prior.sheetView) {
      return this.end(new StreamSessionError('layout-changed'), 1000)
    }
    this.manifest = m
    this.token = m.session.token
    this.resumeAttempt = 0
    // R29: a send still unanswered from the old socket is taken as received now (the resume reply).
    this.sendLog.settleAll()
    this.mediaLog.settleAll()
    this.ready()
    this.setState('open')
    this.o.onNotice?.({ code: 'resumed' })
    // R3: a resume may change copy and text a11y; viewers re-derive what they gate on the manifest.
    for (const l of [...this.manifestListeners]) { try { l() } catch { /* a listener never breaks the resume */ } }
    for (const req of [...this.units.values()]) this.issue(req)
    // In issue order, so the newest search is the one the server keeps.
    for (const req of [...this.texts.values()]) this.reissueText(req)
    // A job called while resuming was never sent: it goes out now.
    if (this.printJob?.granted && !this.printJob.sent) this.issuePrint(this.printJob)
    // Notes requested while resuming go out now, if the new manifest still offers notes.
    for (const req of [...this.notesReqs.values()]) if (!req.sent) this.issueNotes(req)
    // Show requests asked for while resuming (or waiting for log room) go out now, through the log.
    for (const req of [...this.shows.values()]) if (!req.sent) this.issueShow(req)
    // A media-show asked for while resuming goes out now (it starts the new socket's media queue).
    for (const req of [...this.mediaShows.values()]) if (!req.sent) this.issueMediaShow(req)
    // Tile batches re-send exactly their pending coordinates; layouts are re-requested.
    this.sheet.onResumed()
  }

  private ensureSweeper() {
    if (this.sweeper) return
    this.sweeper = setInterval(() => {
      for (const r of this.reasm.sweep()) {
        const job = this.livePrint(r.reqId)
        if (job) { job.fail(new StreamSessionError('policy-refused', 'a print page timed out in reassembly'), true); continue }
        const notes = this.liveNotes(r.reqId)
        if (notes) { notes.fail(new StreamSessionError('policy-refused', 'a notes image timed out in reassembly')); continue }
        const show = this.liveShow(r.reqId)
        if (show) { show.fail(new StreamSessionError('policy-refused', 'a show message timed out in reassembly')); continue }
        const media = this.liveMedia(r.reqId)
        if (media) { media.resolve({ refused: 'policy-refused' }); continue }
        const req = r.reqId !== undefined ? this.units.get(r.reqId) : undefined
        if (req) this.retryOrFail(req)
      }
      // A notes request with nothing in reassembly (no declaration, or a declaration and silence) expires on its own deadline.
      const now = this.now()
      for (const req of [...this.notesReqs.values()]) {
        if (req.sent && now >= req.deadline && !this.reasm.has(req.reqId)) req.fail(new StreamSessionError('policy-refused', 'the notes request timed out'))
      }
      for (const req of [...this.shows.values()]) {
        if (req.sent && !req.complete && now >= req.deadline && !this.reasm.has(req.reqId)) req.fail(new StreamSessionError('policy-refused', 'the show request timed out'))
      }
      // A started delivery with nothing in reassembly fails on its chunk deadline (none before its start).
      for (const req of [...this.mediaReqs.values()]) {
        if (req.sent && req.start && !req.complete && now >= req.deadline && !this.reasm.has(req.reqId)) req.resolve({ refused: 'policy-refused' })
      }
      // Stage 4a: a tile batch or layout with nothing arriving for SHEET_REPLY_MS expires (sheet-channel.ts).
      this.sheet.sweep(now)
      if (!this.units.size && !this.printJob && !this.notesReqs.size && !this.shows.size && !this.mediaReqs.size && !this.sheet.pending && this.sweeper) { clearInterval(this.sweeper); this.sweeper = undefined }
    }, 1000)
  }

  private end(error: StreamSessionError | undefined, closeCode?: number, reason?: string) {
    if (this.state === 'closed') return
    this.gen++
    this.failure = error
    if (this.sweeper) { clearInterval(this.sweeper); this.sweeper = undefined }
    if (this.drainTimer) { clearTimeout(this.drainTimer); this.drainTimer = undefined }
    if (this.mediaDrainTimer) { clearTimeout(this.mediaDrainTimer); this.mediaDrainTimer = undefined }
    this.cancelCursor()
    const sock = this.sock
    this.sock = undefined
    if (sock && closeCode !== undefined && sock.readyState < 2) sock.close(closeCode, reason)
    const err = error ?? abortError()
    if (this.handshake) { this.handshake.reject(err); this.handshake = undefined }
    for (const req of [...this.units.values()]) req.reject(err)
    for (const req of [...this.texts.values()]) req.reject(err)
    this.printJob?.fail(err, false)
    for (const req of [...this.notesReqs.values()]) req.fail(err)
    for (const req of [...this.shows.values()]) req.fail(err)
    for (const req of [...this.mediaReqs.values()]) req.fail(err)
    for (const req of [...this.mediaShows.values()]) req.resolve({ refused: error?.code ?? 'closed' })
    this.sheet.end(err)
    this.admission.drain(err)
    this.setState('closed', error)
    this.settleEnded(error)
  }
}
