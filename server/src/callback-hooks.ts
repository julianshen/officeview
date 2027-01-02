/**
 * `authorize` / `resolveDocument` over an HTTP callback (`OV_AUTH_URL`), for a host that runs the server as it ships.
 *
 * At each open and each resume the server POSTs to the host's endpoint:
 *
 *   POST <OV_AUTH_URL>      authorization: Bearer <OV_AUTH_SECRET>      content-type: application/json
 *   { "v": 1, "token"?: string, "ip": string, "origin": string, "url": string,
 *     "resume"?: { "sid": string, "verified": boolean } }
 *
 * `token` is the viewer's `token`, `url` the stream URL the viewer opened, query included. The viewer sends its token
 * again on a resume, so the host can admit the same viewer; the server has already refused a resume whose URL is not
 * the one the session was opened with. `resume.verified` is true when the server checked the viewer's proof against
 * the live session token. When it is false, `token` is that unverified proof instead of the viewer's token, and only
 * a host that issued the proof itself answers `resumeGranted: true`. The host answers 200 with
 *
 *   { "viewerId"?: string, "role"?: "presenter" | "audience", "resumeGranted"?: boolean, "policy"?: { … },
 *     "document"?: { "url": string, "headers"?: { name: value }, "name"?: string } }
 *
 * `policy` holds the fields of `AuthDecision.policy` (`hooks.ts`); left out, the protected defaults apply. A field
 * of the wrong type, and a field that is not one of them, refuses the answer.
 * `document` says where the server fetches the file: required at an open, ignored on a resume. Without `name` the
 * viewer is shown "document": nothing of the storage URL reaches it.
 *
 * Everything fails closed. Any other status, a timeout, a body that is not this shape, a document URL whose host is
 * not in `OV_DOC_HOSTS`, a redirect, or a file over `OV_DOC_MAX_MB` refuses the session (`auth-failed`). Neither hook
 * throws, and neither ever falls back to another policy or another document.
 */
import type { AuthDecision, AuthRequest, Authorize, ResolveDocument } from './hooks'
import { log as serverLog } from './log'

export interface CallbackOptions {
  url: string
  secret: string
  /** Where a document may be fetched from, as `loadConfig` normalises `OV_DOC_HOSTS`: see `allowedDocumentUrl`. */
  docHosts: readonly string[]
  docMaxBytes: number
  /** Tests inject. */
  fetch?: typeof fetch
  /** The callback's deadline, default 5 s. */
  timeoutMs?: number
  /** The document fetch's deadline, default 30 s. */
  docTimeoutMs?: number
  /** One line per refusal, with no token, secret or document URL in it. Default: the server log, as a warning. */
  log?: (line: string) => void
}

interface DocumentRef { url: string; headers: Record<string, string>; name?: string }

const CALLBACK_BODY_BYTES = 64 * 1024
const HEADER_NAME = /^[A-Za-z0-9-]{1,64}$/
const FORBIDDEN_HEADERS = new Set(['host', 'content-length', 'connection', 'transfer-encoding', 'upgrade', 'proxy-authorization', 'proxy-connection', 'keep-alive', 'te', 'trailer'])
/** A header value: no control character (a tab is allowed). */
const HEADER_VALUE = /^[\t\x20-\x7e\x80-\uffff]*$/

const isRecord = (v: unknown): v is Record<string, unknown> => !!v && typeof v === 'object' && !Array.isArray(v)

function parseDocument(v: unknown): DocumentRef | undefined {
  if (!isRecord(v) || typeof v.url !== 'string' || v.url.length > 4096) return undefined
  const headers: Record<string, string> = {}
  if (v.headers !== undefined) {
    if (!isRecord(v.headers)) return undefined
    const names = Object.keys(v.headers)
    if (names.length > 16) return undefined
    const seen = new Set<string>()
    for (const name of names) {
      const value = v.headers[name], lower = name.toLowerCase()
      if (!HEADER_NAME.test(name) || FORBIDDEN_HEADERS.has(lower) || seen.has(lower) || typeof value !== 'string' || value.length > 4096 || !HEADER_VALUE.test(value)) return undefined
      seen.add(lower)
      headers[name] = value
    }
  }
  if (v.name !== undefined && (typeof v.name !== 'string' || !v.name || v.name.length > 255)) return undefined
  return { url: v.url, headers, ...(v.name !== undefined ? { name: v.name } : {}) }
}

const isCap = (v: unknown) => Number.isSafeInteger(v) && (v as number) > 0
/** `{ [first]: cap, [second]?: cap }` and nothing else. */
function isCaps(v: unknown, first: string, second: string): boolean {
  if (!isRecord(v) || !isCap(v[first])) return false
  if (v[second] !== undefined && !isCap(v[second])) return false
  return Object.keys(v).every((k) => k === first || k === second)
}
const optional = (v: unknown, ok: (v: unknown) => boolean) => v === undefined || ok(v)
const oneOf = (...values: unknown[]) => (v: unknown) => values.includes(v)
const POLICY_FIELDS: Record<string, (v: unknown) => boolean> = {
  contentPolicy: oneOf('visible-only', 'full'),
  projection: oneOf('protected', 'relaxed'),
  visibleMark: oneOf('fixed', 'viewer', 'off'),
  forensicMark: (v) => typeof v === 'boolean',
  print: (v) => typeof v === 'boolean' || isCaps(v, 'maxPages', 'maxSessionPages'),
  copy: (v) => v === false || v === 'full' || isCaps(v, 'maxParagraphs', 'maxSessionParagraphs'),
  textA11y: (v) => typeof v === 'boolean',
  notes: (v) => typeof v === 'boolean',
  python: (v) => typeof v === 'boolean',
  timeZone: (v) => typeof v === 'string' && v.length > 0 && v.length <= 64,
}
/**
 * Every field of `policy` is one `AuthDecision.policy` documents, with its documented type. `effectivePolicy` reads
 * most fields fail-closed but not all (`textA11y: "false"` would leave the text on), so a host's typing mistake
 * refuses the session here instead of opening one with a policy the host did not mean.
 */
function validPolicy(p: Record<string, unknown>): boolean {
  return Object.keys(p).every((k) => POLICY_FIELDS[k] !== undefined && optional(p[k], POLICY_FIELDS[k]!))
}

/** The host's answer as a decision, or undefined when any field is not the documented shape. */
export function parseCallbackAnswer(j: unknown): { decision: AuthDecision; file?: DocumentRef } | undefined {
  if (!isRecord(j)) return undefined
  // The wire field is "document"; the name is kept out of code, where the purity gate reads it as the DOM global.
  const { viewerId, role, resumeGranted, policy } = j, named = j['document']
  if (viewerId !== undefined && (typeof viewerId !== 'string' || !viewerId || viewerId.length > 256)) return undefined
  if (role !== undefined && role !== 'presenter' && role !== 'audience') return undefined
  if (resumeGranted !== undefined && typeof resumeGranted !== 'boolean') return undefined
  if (policy !== undefined && (!isRecord(policy) || !validPolicy(policy))) return undefined
  let doc: DocumentRef | undefined
  if (named !== undefined) {
    doc = parseDocument(named)
    if (!doc) return undefined
  }
  const decision: AuthDecision = {
    ...(viewerId !== undefined ? { viewerId } : {}),
    ...(role !== undefined ? { role } : {}),
    ...(resumeGranted !== undefined ? { resumeGranted } : {}),
    policy: (policy ?? {}) as AuthDecision['policy'],
  }
  return { decision, ...(doc ? { file: doc } : {}) }
}

/**
 * The document URL, when it is plain http(s), carries no credentials and names an allowed place. An entry is
 *   `https://host` or `http://host:port`: that origin only (the way to insist on TLS);
 *   `host:port`: that host and port under either scheme (`host:443` is what `https://host/…` uses);
 *   `host`: that host on the scheme's own port, 443 for https and 80 for http.
 */
export function allowedDocumentUrl(url: string, docHosts: readonly string[]): URL | undefined {
  let u: URL
  try { u = new URL(url) } catch { return undefined }
  if (u.protocol !== 'https:' && u.protocol !== 'http:') return undefined
  if (u.username || u.password) return undefined
  const hostname = u.hostname.toLowerCase(), port = u.port || (u.protocol === 'https:' ? '443' : '80')
  const ok = docHosts.some((entry) => entry.includes('://') ? entry === u.origin : entry === (u.port ? `${hostname}:${port}` : hostname) || entry === `${hostname}:${port}`)
  return ok ? u : undefined
}

/** Reads at most `limit` bytes; undefined when the body is longer or cannot be read. */
async function readCapped(res: Response, limit: number): Promise<Uint8Array | undefined> {
  const declared = res.headers.get('content-length')
  // Cancelled, not just dropped: otherwise the store keeps sending a body nobody reads.
  if (declared !== null && Number(declared) > limit) { await res.body?.cancel().catch(() => {}); return undefined }
  if (!res.body) return new Uint8Array(0)
  const reader = res.body.getReader(), chunks: Uint8Array[] = []
  let total = 0
  try {
    for (;;) {
      const { done, value } = await reader.read()
      if (done) break
      total += value.length
      if (total > limit) { await reader.cancel().catch(() => {}); return undefined }
      chunks.push(value)
    }
  } catch { await reader.cancel().catch(() => {}); return undefined }
  if (chunks.length === 1) return chunks[0]!
  const out = new Uint8Array(total)
  let at = 0
  for (const c of chunks) { out.set(c, at); at += c.length }
  return out
}

export function callbackHooks(o: CallbackOptions): { authorize: Authorize; resolveDocument: ResolveDocument } {
  const doFetch = o.fetch ?? fetch, log = o.log ?? ((line: string) => serverLog('warn', 'auth', line.replace(/^\[auth\] /, '')))
  const timeoutMs = o.timeoutMs ?? 5000, docTimeoutMs = o.docTimeoutMs ?? 30_000
  // Where each decision's document is: the two hooks are called with the same decision object.
  const files = new WeakMap<AuthDecision, DocumentRef>()

  const authorize: Authorize = async (req: AuthRequest) => {
    const body = JSON.stringify({
      v: 1,
      ...(req.token !== undefined ? { token: req.token } : {}),
      ip: req.ip,
      origin: req.headers.get('origin') ?? '',
      url: req.url.href,
      ...(req.resume ? { resume: { sid: req.resume.sid, verified: req.resume.verified === true } } : {}),
    })
    let res: Response
    try {
      res = await doFetch(o.url, { method: 'POST', headers: { 'content-type': 'application/json', authorization: `Bearer ${o.secret}` }, body, redirect: 'manual', signal: deadline(req.signal, timeoutMs) })
    } catch { log('[auth] callback failed or timed out; session refused'); return null }
    if (res.status !== 200) {
      await res.body?.cancel().catch(() => {})
      // 401, 403 and 404 are the host's ordinary "no"; anything else is worth a line.
      if (res.status !== 401 && res.status !== 403 && res.status !== 404) log(`[auth] callback answered ${res.status}; session refused`)
      return null
    }
    const bytes = await readCapped(res, CALLBACK_BODY_BYTES)
    let answer: ReturnType<typeof parseCallbackAnswer>
    try { answer = bytes ? parseCallbackAnswer(JSON.parse(new TextDecoder('utf-8', { fatal: true }).decode(bytes))) : undefined } catch { answer = undefined }
    if (!answer) { log('[auth] callback answer is not the documented shape; session refused'); return null }
    // A resume fetches nothing, so nothing of the store is kept for it.
    if (answer.file && !req.resume) files.set(answer.decision, answer.file)
    return answer.decision
  }

  const resolveDocument: ResolveDocument = async (req, decision) => {
    const doc = files.get(decision)
    // The server keeps the decision for the session's life; the storage URL and headers are not kept with it.
    files.delete(decision)
    if (!doc) { log('[auth] callback named no document; session refused'); return null }
    const url = allowedDocumentUrl(doc.url, o.docHosts)
    if (!url) { log('[auth] document host is not in OV_DOC_HOSTS; session refused'); return null }
    let res: Response
    try {
      res = await doFetch(url, { headers: doc.headers, redirect: 'manual', signal: deadline(req.signal, docTimeoutMs) })
    } catch { log('[auth] document fetch failed or timed out; session refused'); return null }
    if (res.status !== 200) {
      await res.body?.cancel().catch(() => {})
      log(`[auth] file fetch answered ${res.status}; session refused`)
      return null
    }
    const bytes = await readCapped(res, o.docMaxBytes)
    if (!bytes) { log('[auth] document is larger than OV_DOC_MAX_MB or could not be read; session refused'); return null }
    // No name is taken from the URL: its path can hold a download credential, and the name goes to the viewer.
    return { bytes, ...(doc.name !== undefined ? { name: doc.name } : {}) }
  }

  return { authorize, resolveDocument }
}

/** The fetch stops at its deadline, or as soon as the viewer's socket is gone. */
function deadline(gone: AbortSignal | undefined, ms: number): AbortSignal {
  return gone ? AbortSignal.any([gone, AbortSignal.timeout(ms)]) : AbortSignal.timeout(ms)
}
