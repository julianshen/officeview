/**
 * The streamed controller's pure helpers: a page's copy range, and the controller error for a stream session's
 * failure. Types only from the bridge and the controller types: the server tests import it too.
 */
import type { RemoteSpan } from './remoteBridge'
import type { ViewerError } from './types'

/** Unit n, corner to corner: the server copy op answers exactly that page's text. */
export function pageRange(units: ReadonlyArray<{ w: number; h: number }>, n: number): RemoteSpan {
  const u = units[n]!
  return { anchor: { unit: n, x: 0, y: 0 }, focus: { unit: n, x: u.w, y: u.h } }
}

/**
 * The session's CLOSE names (stream/remote/errors.ts CLOSE_NAMES) and its own close: the session is over. Two close
 * names are op refusals too, which the session survives: `rate-limited` (mapped above) and `policy-refused` (a
 * malformed answer). Those stay not-ready here; when they do close the session, `doc.ended` settles and the
 * controller answers document-changed from its own check.
 */
const TERMINAL = new Set(['unsupported-version', 'unsupported-format', 'ready-timeout', 'auth-failed', 'session-expired', 'revoked', 'layout-changed', 'oversized-frame', 'superseded', 'closed'])

const fail = (error: ViewerError['error'], message: string): ViewerError => ({ error, message })

/**
 * A stream session failure (a StreamSessionError, or anything thrown) as the controller's error. The copy refusals
 * come first: `rate-limited` is a close name too, but a copy refused for the rate is an op refusal the session survives.
 */
export function viewerErrorOf(e: unknown): ViewerError {
  const { code, limit, requested } = (e ?? {}) as { code?: unknown; limit?: number; requested?: number }
  const cap = limit !== undefined ? ` (${requested !== undefined ? `${requested} paragraphs asked, ` : ''}at most ${limit})` : ''
  switch (code) {
    case 'copy-too-large': return fail('too-large', `the text is over the server's copy limit${cap}`)
    case 'copy-quota-exhausted': return fail('quota-exhausted', `this session's copy quota is used up${cap}`)
    case 'rate-limited': return fail('rate-limited', 'the server is limiting text requests; wait a minute and try again')
    case 'copy-timeout': return fail('not-ready', 'the server took too long to prepare the text; try again')
    case 'session-rotated': return fail('not-ready', 'the stream session resumed during the call; try again')
    case 'text-unavailable': return fail('text-unavailable', 'copying is not allowed for this document, so its text cannot be read')
  }
  if (typeof code === 'string' && TERMINAL.has(code)) return fail('document-changed', `the stream session ended (${code})`)
  const why = typeof code === 'string' ? code : e instanceof Error ? e.message : String(e)
  return fail('not-ready', `the server could not answer (${why}); try again`)
}
