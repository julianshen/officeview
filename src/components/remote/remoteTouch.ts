/**
 * Touch selection geometry for a streamed document. The client has the pages as pictures and no text: a selection
 * is two points the server turns into rects (RemoteText.tsx). So a hold starts from a short span around the finger,
 * not a word, and the handles stand on the ends of the rects the server answered with. Pure: no DOM.
 */
import type { RemoteRange, RemoteSearchHit } from '../../stream/remote/remote-doc'

export interface Point { unit: number; x: number; y: number }
/** One end of the selection on its unit, in page px at scale 1. */
export interface End { unit: number; x: number; top: number; bottom: number }

/** Half the width, in page px, of the span a hold selects around the finger: a few letters of body text. */
export const SEED_HALF_PX = 14
/** Two points closer than this in y are on one line; their x decides which comes first. */
const LINE_PX = 9

/** Reading order of two points: by unit, then by line, then along the line. */
export function before(a: Point, b: Point): boolean {
  if (a.unit !== b.unit) return a.unit < b.unit
  if (Math.abs(a.y - b.y) > LINE_PX) return a.y < b.y
  return a.x < b.x
}

/** The span a hold at `at` selects, inside its unit's width. */
export function seed(at: Point, unitWidth: number): { start: Point; end: Point } {
  const clamp = (x: number) => Math.min(unitWidth, Math.max(0, x))
  return { start: { ...at, x: clamp(at.x - SEED_HALF_PX) }, end: { ...at, x: clamp(at.x + SEED_HALF_PX) } }
}

/** A hold and drag: the held span stays selected and the range grows to the finger on either side of it. */
export function extendFromSeed(held: { start: Point; end: Point }, finger: Point): { range: RemoteRange; side: 'start' | 'end' } {
  if (before(finger, held.start)) return { range: { anchor: held.end, focus: finger }, side: 'start' }
  if (before(held.end, finger)) return { range: { anchor: held.start, focus: finger }, side: 'end' }
  return { range: { anchor: held.start, focus: held.end }, side: 'end' }
}

/**
 * Where the selection starts and ends, from the server's rects: the first rect of its first unit and the last rect
 * of its last. Undefined for no rects.
 */
export function selectionEnds(rects: ReadonlyArray<RemoteSearchHit>): { start: End; end: End } | undefined {
  const drawn = rects.filter((u) => u.rects.length > 0).sort((a, b) => a.unit - b.unit)
  const first = drawn[0], last = drawn[drawn.length - 1]
  if (!first || !last) return undefined
  const a = first.rects[0]!, z = last.rects[last.rects.length - 1]!
  return {
    start: { unit: first.unit, x: a.x, top: a.y, bottom: a.y + a.height },
    end: { unit: last.unit, x: z.x + z.width, top: z.y, bottom: z.y + z.height },
  }
}

/** The point a dragged handle leaves fixed: just inside the other end, on its line. */
export function fixedPoint(ends: { start: End; end: End }, dragged: 'start' | 'end'): Point {
  const e = dragged === 'start' ? ends.end : ends.start
  return { unit: e.unit, x: dragged === 'start' ? e.x - 0.5 : e.x + 0.5, y: (e.top + e.bottom) / 2 }
}
