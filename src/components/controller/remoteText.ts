/**
 * The streamed controller's pure helpers: a page's copy range, a tiles-mode sheet's read area and its TSV mapped back
 * to cells, and the controller error for a stream session's failure. Types only from the bridge and the controller
 * types: the server tests import it too, and the sheet viewer (which the remote sheet view reaches) imports it.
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

/**
 * The server copy's TSV (`serializeSelection`, src/xlsx/view/copy.ts) as rows of fields: rows split on `\n`, fields on
 * `\t`; a field starting with `"` is quoted, with `""` for a quote, and may hold tabs and line breaks.
 */
export function parseSheetTsv(tsv: string): string[][] {
  const rows: string[][] = []
  let row: string[] = [], i = 0
  for (;;) {
    let field = ''
    if (tsv[i] === '"') {
      i++
      for (;;) {
        const q = tsv.indexOf('"', i)
        if (q < 0) { field += tsv.slice(i); i = tsv.length; break }
        field += tsv.slice(i, q)
        if (tsv[q + 1] === '"') { field += '"'; i = q + 2 } else { i = q + 1; break }
      }
    }
    let end = i
    while (end < tsv.length && tsv[end] !== '\t' && tsv[end] !== '\n') end++
    field += tsv.slice(i, end)
    row.push(field)
    if (end >= tsv.length) { rows.push(row); return rows }
    if (tsv[end] === '\n') { rows.push(row); row = [] }
    i = end + 1
  }
}

/**
 * The visible source rows and columns a tiles-mode `cells` read asks for: the rectangle within the sheet's used extent,
 * then whole rows from the top while rows × visible columns stay within `max` (a single row wider than `max` keeps its
 * first `max` visible columns). `truncated` when a visible cell of the rectangle inside the used extent is left out.
 */
export function clipSheetArea(
  rect: { top: number; left: number; bottom: number; right: number }, used: { r0: number; c0: number; r1: number; c1: number } | undefined,
  rowShown: (row: number) => boolean, colShown: (col: number) => boolean, max: number,
): { rows: number[]; cols: number[]; truncated: boolean } {
  const none = { rows: [], cols: [], truncated: false }
  if (!used) return none
  const top = Math.max(rect.top, used.r0), bottom = Math.min(rect.bottom, used.r1), left = Math.max(rect.left, used.c0), right = Math.min(rect.right, used.c1)
  if (top > bottom || left > right) return none
  const cols: number[] = []
  let truncated = false
  for (let c = left; c <= right; c++) {
    if (!colShown(c)) continue
    if (cols.length === max) { truncated = true; break }
    cols.push(c)
  }
  const rows: number[] = []
  for (let r = top; r <= bottom && cols.length; r++) {
    if (!rowShown(r)) continue
    if ((rows.length + 1) * cols.length > max) { truncated = true; break }
    rows.push(r)
  }
  return rows.length && cols.length ? { rows, cols, truncated } : none
}

/**
 * The non-empty fields of a copy TSV as cells: field j of line i is source cell (`rows[i]`, `cols[j]`). Undefined when
 * the TSV is not `rows` × `cols` fields (the view the server copied is not the one the rows and columns came from).
 */
export function sheetCellsOf(tsv: string, rows: readonly number[], cols: readonly number[]): Array<{ row: number; col: number; text: string }> | undefined {
  const grid = parseSheetTsv(tsv)
  if (grid.length !== rows.length || grid.some((fields) => fields.length !== cols.length)) return undefined
  const cells: Array<{ row: number; col: number; text: string }> = []
  grid.forEach((fields, i) => fields.forEach((text, j) => { if (text) cells.push({ row: rows[i]!, col: cols[j]!, text }) }))
  return cells
}
