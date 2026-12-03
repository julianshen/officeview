import type { CSSProperties } from 'react'

/** The coarse-pointer target floor, CSS px (WCAG 2.5.5). */
export const COARSE_TARGET = 44

export interface ViewBox { x: number; y: number; width: number; height: number }

/** Edges the hit area must not cross: the nearest neighbouring control on each side, in viewport px. */
export interface HitLimits { left?: number; right?: number; top?: number; bottom?: number }

/**
 * How far a control's hit area reaches past its drawn [start, end) span on one axis. The span is first cut back to
 * [min, max] when a neighbour's box already overlaps it (a negative reach), then grown, centred while there is room,
 * to the target.
 */
function reach(start: number, end: number, min: number, max: number): [number, number] {
  const lo = Math.max(start, min), hi = Math.min(end, max)
  const need = Math.max(0, COARSE_TARGET - (hi - lo))
  const roomBefore = lo - min, roomAfter = max - hi
  let before = need / 2, after = need / 2
  if (after > roomAfter) { before += after - roomAfter; after = roomAfter }
  if (before > roomBefore) { after = Math.min(roomAfter, after + before - roomBefore); before = roomBefore }
  return [before - (lo - start), after + (hi - end)]
}

/**
 * The paper header controls' coarse-pointer hit area (S3-R9) as the inline custom properties officeview.css reads
 * (`--ov-hit-t/r/b/l`, px past each drawn edge). It stays inside the layer (whose overflow clip would cut it anyway,
 * and whose edges meet the grid's headers) and short of the neighbours' `limits`, reaching further on the side with
 * room. The drawn box is untouched; the stylesheet applies the reach only under `pointer: coarse`.
 */
export function paperHit(box: ViewBox, layer: { width: number; height: number }, limits: HitLimits = {}): CSSProperties {
  const [left, right] = reach(box.x, box.x + box.width, Math.max(0, limits.left ?? 0), Math.min(layer.width, limits.right ?? layer.width))
  const [top, bottom] = reach(box.y, box.y + box.height, Math.max(0, limits.top ?? 0), Math.min(layer.height, limits.bottom ?? layer.height))
  return { '--ov-hit-t': `${top}px`, '--ov-hit-r': `${right}px`, '--ov-hit-b': `${bottom}px`, '--ov-hit-l': `${left}px` } as CSSProperties
}

/** The top edge of the nearest of `others` drawn wholly below `box` in a shared column: the hit area's `bottom` limit. */
export function bottomLimit(box: ViewBox, others: readonly ViewBox[]): number | undefined {
  const below = others.filter(other => other.y >= box.y + box.height && other.x < box.x + box.width && box.x < other.x + other.width)
  return below.length ? Math.min(...below.map(other => other.y)) : undefined
}
