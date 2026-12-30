/**
 * Interface text that is painted into a page, slide or sheet: the card of a chart that cannot be drawn, and the labels
 * of a timeline. A painter is many calls below the viewer that knows the language, and other canvases may come between,
 * so the language holds for the length of one (synchronous) paint instead of travelling through every call.
 */
export interface DrawnWords {
  /** The language. Absent for a host that gave only texts of its own. */
  tag?: string
  /** A message, or undefined where the English one applies. */
  text(id: string, args?: Record<string, unknown>): string | undefined
  /** Why a chart is a card, for the engine's English sentence. */
  reason(raw: string): string
}
type Drawn = (words?: DrawnWords) => unknown

let now: { words?: DrawnWords; said: Drawn[] } | undefined

/** Paints in a language. Gives what was worded, to find out later whether another language would read differently. */
export function drawnIn(words: DrawnWords | undefined, paint: () => void): readonly Drawn[] {
  const before = now, mine = now = { words, said: [] as Drawn[] }
  try { paint() } finally { now = before }
  return mine.said
}
/** For a painter: what `make` gives in the language of this paint. */
export function drawn<T>(make: (words?: DrawnWords) => T): T {
  now?.said.push(make)
  return make(now?.words)
}
/** The text of a paint in a language. Two that are equal need no second paint. */
export const drawnKey = (said: readonly Drawn[], words?: DrawnWords): string => said.length ? JSON.stringify(said.map((make) => make(words))) : ''
