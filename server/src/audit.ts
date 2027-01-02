/** Audit table (§9.3/§13.4): write-once per sid, deleted on expiry.
 * Stage 2a also issues the Layer-1 token, salt and keyed message (§13.2).
 * Backed by the durable AuditStore (Stage 2b). Stage 3a adds the resolved
 * text services (open row + append-only changes) and per-copy records. */
import type { PythonJobReport } from './python/job'
import { extendedCodeword } from './mark/bch'
import { insertMessage } from './mark/message'
import { CODEC_ID } from './mark/params'
import { AUDIT_RETENTION_SEC, AuditStore, type CopyRecord, type DeliveryRecord, type MediaDeliveryRecord, type NotesMarkRecord, type NotesRecord, type PrintRecord, type SheetOpRecord, type SheetViewRecord, type ShowDeliveryRecord, type StoredRow, type TileDeliveryRecord } from './audit-store'
import type { A11yMode, CopyPolicy, PrintPolicy } from './hooks'

export { AUDIT_RETENTION_SEC }

export interface ForensicRecord { codec: typeof CODEC_ID; token24: number; salt8: number; /** 40-bit keyed message, hex (10 chars). */ msg40: string }

export interface AuditRow {
  viewerId?: string
  ip: string
  startedAt: number
  keyGeneration: number
  policyId: string
  /** `forensic` means applied, not requested. */
  markSettings: { visible: 'fixed' | 'viewer' | 'off'; forensic: boolean; forensicRequested: boolean }
  relaxed: boolean
  /** Issuance (write-once at HELLO): the code this sid's units carry when marked. */
  forensic: ForensicRecord | null
  /** Layers actually delivered on ≥ 1 unit (append-only, never from issuance alone). */
  forensicLayers: Array<'l1'>
  /** Raster units (and notes images, Stage 3c) delivered marked / shipped unmarked (capacity, all-masked). */
  delivered: { marked: number; unmarked: number }
  /** Both marks off (§19.2): visible off and no forensic layer delivered. */
  untraceable: boolean
  /** Resolved text services at open (Stage 3a; R4: they do not set `relaxed`). A row stored before Stage 3a reads as off. */
  services: TextServices
  /** Every later value from a resume that changed them, in order, with when (the open row stays write-once). */
  servicesChanged: Array<TextServices & { at: number }>
  /** Copy events recorded for this sid and the paragraphs they carried (a11y records excluded). */
  copied: { events: number; paragraphs: number }
  /** Print jobs recorded for this sid and the pages they carried. */
  printed: { jobs: number; pages: number }
  /** Notes images recorded for this sid (Stage 3c) and the notes characters they drew. */
  notesShown: { images: number; chars: number }
  /** Show sends recorded for this sid (piece 4): charged sends, assets sent, and assets shipped without Layer-1. */
  showSent: { sends: number; assets: number; unmarked: number }
  /** Stage 4a: the sid's sheet mode, fixed at open (`'tiles'` only for an XLSX client that sent `sheet-tiles@1`). A row
   * stored before Stage 4a has none (units). */
  sheetMode?: 'units' | 'tiles'
  /**
   * Python cells, for a workbook that has them on a server with `OV_PYTHON` on. `shown`: what this session was
   * opened with: `fresh` (a run's results, described by `run`), `saved` while a run was started or awaited
   * (`running`), or `saved` with nothing run for it (`not-run`, with why). No script text and no cell value is kept.
   */
  python?: { shown: 'fresh'; run: PythonJobReport } | { shown: 'saved'; state: 'running' } | { shown: 'saved'; state: 'not-run'; why: string }
  /** The build that served the session: its version, and the container image when the deployment names one
   * (`OV_IMAGE`). The trace tool must re-render with the same build. A row stored before this has none. */
  server?: { version: string; image?: string }
}
/** `notes` is whether this sid may get speaker notes (`canNotes`: presenter role and policy), Stage 3c. `media`
 * (piece 5): whether the sid is served media in shows (`can.media`). */
export interface TextServices { copy: CopyPolicy; textA11y: A11yMode; print: PrintPolicy; notes: boolean; media: boolean }
export type AuditRowInput = Omit<AuditRow, 'untraceable' | 'forensicLayers' | 'delivered' | 'markSettings' | 'servicesChanged' | 'copied' | 'printed' | 'notesShown' | 'showSent'> & { markSettings: Omit<AuditRow['markSettings'], 'forensic'> & { forensic?: boolean } }

export interface Issued { token24: number; salt8: number; msg40: Uint8Array; code: Int8Array }

/** Token space spent or no collision-free salt: refuse marked sessions (§13.2). */
export class ForensicExhausted extends Error { constructor(why: string) { super(`forensic issuance refused: ${why}`); this.name = 'ForensicExhausted' } }

const TOKEN_SPACE = 2 ** 24

export const msgHex = (bits: Uint8Array) => Array.from({ length: 5 }, (_, i) => bits.subarray(i * 8, i * 8 + 8).reduce((a, b) => a * 2 + b, 0).toString(16).padStart(2, '0')).join('')
const hexBits = (hex: string) => Array.from({ length: 40 }, (_, i) => (parseInt(hex.slice((i >> 3) * 2, (i >> 3) * 2 + 2), 16) >> (7 - i % 8)) & 1).join('')

export class AuditTable {
  private readonly store: AuditStore
  private readonly firstToken: number | undefined
  /** gen → live keyed messages as insertMessage's bit-string ids (a cache of the store; reloaded after expiry). */
  private used = new Map<number, Set<string>>()
  /** `firstToken` (TEST-ONLY) raises every generation's counter to at least that value before issuing. */
  constructor(o: { store?: AuditStore; firstToken?: number } = {}) {
    this.store = o.store ?? AuditStore.open(':memory:')
    this.firstToken = o.firstToken
  }
  private usedOf(gen: number): Set<string> {
    let u = this.used.get(gen)
    if (!u) this.used.set(gen, u = new Set(this.store.liveMessages(gen).map(hexBits)))
    return u
  }

  issue(kMsg: Uint8Array, keyGeneration: number, draw?: () => number): Issued {
    if (this.firstToken !== undefined) this.store.raiseToken(keyGeneration, this.firstToken)
    if (this.store.nextToken(keyGeneration) >= TOKEN_SPACE) throw new ForensicExhausted('24-bit token space exhausted')
    const token24 = this.store.takeToken(keyGeneration) // durable: never rewinds, even if the draw below fails
    let r: { salt8: number; msg40: Uint8Array }
    try { r = insertMessage(kMsg, keyGeneration, token24, this.usedOf(keyGeneration), draw) } catch { throw new ForensicExhausted('no collision-free salt') }
    return { token24, salt8: r.salt8, msg40: r.msg40, code: extendedCodeword(r.msg40) }
  }

  /** Write-once, durable before it returns. */
  record(sid: string, row: StoredRow): void {
    if (this.store.getRow(sid)) throw new Error(`audit row for ${sid} is write-once`)
    this.store.putRow(sid, row)
    if (row.forensic) this.usedOf(row.keyGeneration).add(hexBits(row.forensic.msg40))
  }
  /** A unit is about to go to `sid`'s socket: durable before the send. Throws for an unknown or expired sid
   * (no row behind it), so the caller refuses rather than sends unrecorded. */
  recordDelivery(d: Omit<DeliveryRecord, 'at'>): void {
    if (!this.store.getRow(d.sid)) throw new Error(`no audit row for ${d.sid}`)
    this.store.putDelivery({ ...d, at: Math.floor(Date.now() / 1000) })
  }
  /** A sheet tile is about to go to `sid`: durable before the send (F24: its palette is part of the record). Throws for an unknown or expired sid. */
  recordTileDelivery(r: Omit<TileDeliveryRecord, 'at'>): void {
    if (!this.store.getRow(r.sid)) throw new Error(`no audit row for ${r.sid}`)
    this.store.putTileDelivery({ ...r, at: Math.floor(Date.now() / 1000) })
  }
  /** The sheet view (identity in 4a) and clock `sid`'s tiles of `(sheetId, viewGen)` are drawn under: durable before the first tile; a repeat is ignored. Throws for an unknown or expired sid. */
  recordSheetView(r: Omit<SheetViewRecord, 'at'>): void {
    if (!this.store.getRow(r.sid)) throw new Error(`no audit row for ${r.sid}`)
    this.store.putSheetView({ ...r, at: Math.floor(Date.now() / 1000) })
  }
  /** Stage 4c (P12): one sort, filter, value-list or range-detect request of `sid`, durable before its answer. Throws
   * for an unknown or expired sid, or a rule word that is not a kind (the caller refuses `policy-refused`). */
  recordSheetOp(r: Omit<SheetOpRecord, 'at'>): void {
    if (!this.store.getRow(r.sid)) throw new Error(`no audit row for ${r.sid}`)
    this.store.putSheetOp({ ...r, at: Math.floor(Date.now() / 1000) })
  }
  /** One copy (or counted a11y answer) is about to go to `sid`: durable before the send (a sheet copy with its `sheetId` and
   * bounding `rect`, Stage 4b P8). Throws for an unknown or expired sid. */
  recordCopy(r: Omit<CopyRecord, 'at'>): void {
    if (!this.store.getRow(r.sid)) throw new Error(`no audit row for ${r.sid}`)
    this.store.putCopy({ ...r, at: Math.floor(Date.now() / 1000) })
  }
  /** One print job is about to go to `sid`: durable before the send. Throws for an unknown or expired sid. */
  recordPrint(r: Omit<PrintRecord, 'at'>): void {
    if (!this.store.getRow(r.sid)) throw new Error(`no audit row for ${r.sid}`)
    this.store.putPrint({ ...r, at: Math.floor(Date.now() / 1000) })
  }
  /** One notes image is about to be drawn for `sid`: durable before the draw and the send. Throws for an unknown or expired sid. */
  recordNotes(r: Omit<NotesRecord, 'at'>): void {
    if (!this.store.getRow(r.sid)) throw new Error(`no audit row for ${r.sid}`)
    this.store.putNotes({ ...r, at: Math.floor(Date.now() / 1000) })
  }
  /** One notes image is about to go to `sid` Layer-1 marked: durable before the send. Throws for an unknown or expired sid. */
  recordNotesMark(r: Omit<NotesMarkRecord, 'at'>): void {
    if (!this.store.getRow(r.sid)) throw new Error(`no audit row for ${r.sid}`)
    this.store.putNotesMark({ ...r, at: Math.floor(Date.now() / 1000) })
  }
  /** One show send (bundle, track or Morph pair) is about to go to `sid`, its assets marked: durable before `*-start`. Throws for an unknown or expired sid. */
  recordShow(r: Omit<ShowDeliveryRecord, 'at'>): void {
    if (!this.store.getRow(r.sid)) throw new Error(`no audit row for ${r.sid}`)
    this.store.putShow({ ...r, at: Math.floor(Date.now() / 1000) })
  }
  /** One media answer (piece 5: a delivery, or a refusal of a bound mediaId) to `sid`: durable before `media-start`
   * or `media-refused`. Throws for an unknown or expired sid. */
  recordMedia(r: Omit<MediaDeliveryRecord, 'at'>): void {
    if (!this.store.getRow(r.sid)) throw new Error(`no audit row for ${r.sid}`)
    this.store.putMedia({ ...r, at: Math.floor(Date.now() / 1000) })
  }
  mediaDeliveries(sid: string): MediaDeliveryRecord[] { return this.store.mediaDeliveries(sid) }
  mediaDeliveryById(mediaId: string): MediaDeliveryRecord | undefined { return this.store.mediaDeliveryById(mediaId) }
  /** The `media_deliveries` columns, in order (schema checks). */
  mediaColumns(): string[] { return this.store.columnsOf('media_deliveries') }
  /** A resume changed `sid`'s resolved text services: durable before they take effect. Throws for an unknown or expired sid. */
  recordServices(sid: string, s: TextServices): void {
    if (!this.store.getRow(sid)) throw new Error(`no audit row for ${sid}`)
    this.store.putServices({ sid, copy: s.copy, textA11y: s.textA11y, print: s.print, notes: s.notes, media: s.media, at: Math.floor(Date.now() / 1000) })
  }
  /** Frozen view: issuance plus what has been delivered so far (distinct delivery records). */
  get(sid: string): AuditRow | undefined {
    const r = this.store.getRow(sid)
    if (!r) return undefined
    const ds = this.store.deliveries(sid)
    // Marked notes images count as marked deliveries (they are always marked: an unmarkable one is never sent).
    const notesMarked = this.store.notesMarks(sid).length
    const marked = ds.filter((d) => d.status === 'l1').length + notesMarked
    // A show asset carrying Layer-1 is a delivered layer too (a show-only session is forensically marked).
    const shows = this.store.showDeliveries(sid)
    const showMarked = shows.reduce((n, x) => n + x.assetCount - x.unmarked, 0)
    const forensicLayers: Array<'l1'> = marked || showMarked ? ['l1'] : []
    const copies = this.store.copies(sid).filter((c) => c.kind === 'copy')
    const prints = this.store.prints(sid)
    const notes = this.store.notesDeliveries(sid)
    // A row stored before Stage 3a reads as off; one stored before 3b has no print record and reads as print off;
    // one stored before 3c has no notes record and reads as notes off; one stored before piece 5 reads as media off.
    const stored = (r as Partial<StoredRow>).services as Partial<TextServices> | undefined
    const services: TextServices = stored ? { ...stored as TextServices, print: stored.print ?? false, notes: stored.notes ?? false, media: stored.media ?? false } : { copy: false, textA11y: 'off', print: false, notes: false, media: false }
    return Object.freeze({
      ...r, visibleMark: Object.freeze({ ...r.visibleMark }), markSettings: Object.freeze({ ...r.markSettings, forensic: forensicLayers.length > 0 }), forensic: r.forensic && Object.freeze({ ...r.forensic }),
      forensicLayers: Object.freeze(forensicLayers) as Array<'l1'>, delivered: Object.freeze({ marked, unmarked: ds.length + notesMarked - marked }),
      untraceable: r.markSettings.visible === 'off' && forensicLayers.length === 0,
      services: Object.freeze({ ...services }),
      servicesChanged: Object.freeze(this.store.services(sid).map((x) => Object.freeze({ copy: x.copy, textA11y: x.textA11y, print: x.print, notes: x.notes, media: x.media, at: x.at }))) as AuditRow['servicesChanged'],
      copied: Object.freeze({ events: copies.length, paragraphs: copies.reduce((n, c) => n + c.paragraphs, 0) }),
      printed: Object.freeze({ jobs: prints.length, pages: prints.reduce((n, p) => n + p.pages, 0) }),
      notesShown: Object.freeze({ images: notes.length, chars: notes.reduce((n, x) => n + x.charsDrawn, 0) }),
      showSent: Object.freeze({ sends: shows.length, assets: shows.reduce((n, x) => n + x.assetCount, 0), unmarked: shows.reduce((n, x) => n + x.unmarked, 0) }),
    })
  }
  expire(nowSec: number): number {
    const n = this.store.expire(nowSec)
    if (n) this.used.clear()
    return n
  }
  liveMessages(gen: number): number { return this.store.liveMessages(gen).length }
  /** The token the next issue() on `gen` will try. */
  nextToken(gen: number): number { return this.store.nextToken(gen) }
}
