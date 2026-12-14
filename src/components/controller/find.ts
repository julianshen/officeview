/** What the controllers' search results share. Lazy: imported by the controllers only. */

/** Matches a search returns when the caller names no limit. */
export const DEFAULT_LIMIT = 20
const SNIPPET_CHARS = 80
const squash = (s: string) => s.replace(/\s+/g, ' ').trim()

/** The text around a match at [start, end), centred on it, at most SNIPPET_CHARS long, whitespace squashed. */
export function around(text: string, start: number, end: number): string {
  const room = Math.max(0, SNIPPET_CHARS - (end - start))
  let from = Math.max(0, start - Math.floor(room / 2))
  const to = Math.min(text.length, from + SNIPPET_CHARS)
  from = Math.max(0, to - SNIPPET_CHARS)
  return squash(text.slice(from, to))
}
