/**
 * Unit edges for text nobody shaped, measured from the widths of its prefixes. Used where no shaper runs (the stream
 * server): without edges a run's letters are placed in proportion to its width, every one the same width.
 */
import { graphemes } from './text-recording'

/** Text whose units a prefix's width does not place: right-to-left letters, and anything joined or reordered by them. */
export const NOT_PREFIX_PLACED = /[\u0590-\u08ff\ufb1d-\ufdff\ufe70-\ufeff\u{10800}-\u{10fff}\u{1e800}-\u{1efff}\u200e\u200f\u202a-\u202e\u2066-\u2069]/u
/** The longest text measured unit by unit: past it a unit is placed in proportion, as before. */
const MEASURED_EDGES_MAX = 2000

/**
 * Unit edges for left-to-right text nobody shaped, from the widths of its prefixes: a grapheme starts where the text
 * before it ends. `stretch` fits them to the recorded band (a justified or width-fitted run). Undefined for text a
 * prefix does not place, and for text too long to measure piece by piece.
 */
export function measuredEdges(text: string, widthOf: (text: string) => number, stretch = 1): Float32Array | undefined {
  if (!text.length || text.length > MEASURED_EDGES_MAX || NOT_PREFIX_PLACED.test(text)) return undefined
  const edges = new Float32Array(text.length * 2), parts = graphemes(text)
  let lead = 0
  for (let i = 0; i < parts.length; i++) {
    const end = i + 1 < parts.length ? parts[i + 1]!.start : text.length
    const trail = end === text.length ? widthOf(text) * stretch : widthOf(text.slice(0, end)) * stretch
    if (!Number.isFinite(trail)) return undefined
    const to = Math.max(lead, trail)
    for (let u = parts[i]!.start; u < end; u++) { edges[u * 2] = lead; edges[u * 2 + 1] = to }
    lead = to
  }
  return edges
}
