/**
 * Touch selection geometry for a streamed document. The client has the pages as pictures and no text: a selection
 * is two points the server turns into rects (RemoteText.tsx). A hold asks the server for the word under the finger,
 * and the handles stand on the ends of the rects the server answered with. Pure: no DOM.
 */
import type { RemoteRange, RemoteSearchHit } from '../../stream/remote/remote-doc'

export interface Point { unit: number; x: number; y: number }
/** One end of the selection on its unit, in page px at scale 1. */
export interface End { unit: number; x: number; top: number; bottom: number; /** The point the selection was asked for at this end, when it is known. */ point?: Point }

/** Two points closer than this in y are on one line; their x decides which comes first. */
const LINE_PX = 9

/** Reading order of two points: by unit, then by line, then along the line. */
export function before(a: Point, b: Point): boolean {
  if (a.unit !== b.unit) return a.unit < b.unit
  if (Math.abs(a.y - b.y) > LINE_PX) return a.y < b.y
  return a.x < b.x
}

/** A hold at `at`: the word under the finger (the server finds it). */
export const wordAt = (at: Point): RemoteRange => ({ anchor: at, focus: at, words: true })
/** A hold and drag: whole words from the one held to the one under the finger. */
export const wordsTo = (held: Point, finger: Point): RemoteRange => ({ anchor: held, focus: finger, words: true })

type Rect = RemoteSearchHit['rects'][number]
/** The rect of `rects` nearest a point: by line first, then along it. */
function nearestRect(rects: ReadonlyArray<Rect>, p: Point): Rect | undefined {
  let best: Rect | undefined, far = Infinity
  for (const r of rects) {
    const dy = p.y < r.y ? r.y - p.y : p.y > r.y + r.height ? p.y - r.y - r.height : 0
    const dx = p.x < r.x ? r.x - p.x : p.x > r.x + r.width ? p.x - r.x - r.width : 0
    const d = dy * 1000 + dx
    if (d < far) { best = r; far = d }
  }
  return best
}

/**
 * Where the selection's two handles stand, from the server's rects.
 *
 * With the two points the selection was asked for (`range`), each handle stands on the edge of the selected rect
 * nearest its point, and carries that point: the client cannot tell the text's direction, and in right-to-left text a
 * selection starts at the right of its first line. Without them (everything selected) the ends are the first rect's
 * left and the last rect's right, which is right for left-to-right text. Undefined for no rects.
 */
export function selectionEnds(rects: ReadonlyArray<RemoteSearchHit>, range?: RemoteRange): { start: End; end: End } | undefined {
  const drawn = rects.filter((u) => u.rects.length > 0).sort((a, b) => a.unit - b.unit)
  const first = drawn[0], last = drawn[drawn.length - 1]
  if (!first || !last) return undefined
  // Whole words were asked for: the ends are not at the points, so they are read from the rects below.
  if (range && 'anchor' in range && !range.words) {
    const [a, z] = before(range.focus, range.anchor) ? [range.focus, range.anchor] : [range.anchor, range.focus]
    const ra = nearestRect(drawn.find((u) => u.unit === a.unit)?.rects ?? [], a), rz = nearestRect(drawn.find((u) => u.unit === z.unit)?.rects ?? [], z)
    if (ra && rz) {
      const edge = (r: Rect, p: Point): 'left' | 'right' => (Math.abs(p.x - r.x) <= Math.abs(p.x - r.x - r.width) ? 'left' : 'right')
      let ea = edge(ra, a), ez = edge(rz, z)
      // Both points on one rect and one edge of it (a selection of a letter or two): one handle to each edge.
      if (ra === rz && ea === ez) { ea = a.x <= z.x ? 'left' : 'right'; ez = ea === 'left' ? 'right' : 'left' }
      const end = (unit: number, r: Rect, e: 'left' | 'right', point: Point): End => ({ unit, x: e === 'left' ? r.x : r.x + r.width, top: r.y, bottom: r.y + r.height, point })
      return { start: end(a.unit, ra, ea, a), end: end(z.unit, rz, ez, z) }
    }
  }
  const a = first.rects[0]!, z = last.rects[last.rects.length - 1]!
  return {
    start: { unit: first.unit, x: a.x, top: a.y, bottom: a.y + a.height },
    end: { unit: last.unit, x: z.x + z.width, top: z.y, bottom: z.y + z.height },
  }
}

/** The point a dragged handle leaves fixed: the other end's own point, else just inside that end, on its line. */
export function fixedPoint(ends: { start: End; end: End }, dragged: 'start' | 'end'): Point {
  const e = dragged === 'start' ? ends.end : ends.start
  return e.point ?? { unit: e.unit, x: dragged === 'start' ? e.x - 0.5 : e.x + 0.5, y: (e.top + e.bottom) / 2 }
}
