/**
 * Range handles for the interactive sheet viewer on a touch screen. A finger scrolls the sheet, so a tap selects one
 * cell and a drag cannot select a range: the selected range carries a handle at its first and last corner instead,
 * and dragging one moves that corner while the opposite corner stays. Near an edge of the view the sheet scrolls
 * under the finger.
 *
 * Presentational (aria-hidden): the accessible route to a range is Shift+Arrow in GridSemantics.
 */
import { useEffect, useRef, useState, type PointerEvent as ReactPointerEvent, type ReactElement } from 'react'
import type { GridSelection, ScrollWindow } from '../../xlsx/view/contracts'
import type { SourceCell } from '../../xlsx/view/coordinates'
import type { ProjectedSheetMetrics } from '../../xlsx/view/projection'
import { hitTestViewport, scrollBy, sourceToViewport, type ViewportSize } from '../../xlsx/view/scrollWindow'
import { selectCell } from '../../xlsx/view/selection'

/** The handle's touch target (spec §9.3). */
export const RANGE_HANDLE_TARGET = 44
const KNOB = 14
/** A finger this close to an edge of the view scrolls the sheet, up to this many CSS px a frame. */
const EDGE = 36, EDGE_MAX = 16
/** Movement below this many CSS px is a tap. */
const DRAG_SLOP = 6

export type Corner = 'first' | 'last'

/**
 * The corners of the range a handle can move: the rectangle between the anchor and the active cell, in display
 * order (a sorted view shows rows in another order than the file). Null for whole rows or columns and for no selection.
 */
export function rangeCorners(selection: GridSelection, projection: ProjectedSheetMetrics): { first: SourceCell; last: SourceCell } | null {
  const { active, anchor } = selection
  if (!active || !anchor || (selection.gesture && selection.gesture.kind !== 'cells')) return null
  if (!projection.sourceCellToLogical(active) || !projection.sourceCellToLogical(anchor)) return null
  const a = projection.order.sourceToDisplay(anchor.row), b = projection.order.sourceToDisplay(active.row)
  return {
    first: { row: projection.order.displayToSource(Math.min(a, b)), col: Math.min(anchor.col, active.col) },
    last: { row: projection.order.displayToSource(Math.max(a, b)), col: Math.max(anchor.col, active.col) },
  }
}

/**
 * Where a corner's handle stands in the view (CSS px from the cells' top left), or null when that corner of the
 * cell is not on screen: scrolled out, or under a frozen pane.
 */
export function cornerPoint(window: ScrollWindow, projection: ProjectedSheetMetrics, viewport: ViewportSize, cell: SourceCell, corner: Corner): { x: number; y: number } | null {
  const box = sourceToViewport(window, projection, cell)
  if (!box) return null
  const at = corner === 'first' ? { x: box.x, y: box.y } : { x: box.x + box.width, y: box.y + box.height }
  // The cell shown just inside the corner is this cell: the same test a tap there would make.
  const inside = hitTestViewport(window, projection, viewport, corner === 'first' ? { x: at.x + 1, y: at.y + 1 } : { x: at.x - 1, y: at.y - 1 })
  return inside && inside.row === cell.row && inside.col === cell.col ? at : null
}

const edge = (at: number, size: number): number => at < EDGE ? -Math.min(EDGE_MAX, Math.ceil((EDGE - at) / EDGE * EDGE_MAX)) : at > size - EDGE ? Math.min(EDGE_MAX, Math.ceil((at - (size - EDGE)) / EDGE * EDGE_MAX)) : 0

export interface RangeHandlesProps {
  projection: ProjectedSheetMetrics
  window: ScrollWindow
  viewport: ViewportSize
  gutter: number
  headerHeight: number
  selection: GridSelection
  /**
   * The selection after a handle moved (`extended`), with the window to show (scrolled when the finger is at an
   * edge); or after a tap on a handle, which selects the cell under the finger as a tap on the cell would.
   */
  onSelect(selection: GridSelection, window: ScrollWindow, target: SourceCell, extended: boolean): void
}

export function RangeHandles(props: RangeHandlesProps): ReactElement | null {
  const { projection, window: scroll, viewport, gutter, headerHeight, selection } = props
  const now = useRef(props)
  now.current = props
  const layer = useRef<HTMLDivElement | null>(null)
  const drag = useRef<{ corner: Corner; pointerId: number; base: GridSelection; grab: { x: number; y: number }; point: { x: number; y: number }; start: { x: number; y: number }; moved: boolean; target: SourceCell | null; frame: number } | null>(null)
  const [dragging, setDragging] = useState<{ corner: Corner; x: number; y: number } | null>(null)
  const stop = () => { const d = drag.current; if (d?.frame) cancelAnimationFrame(d.frame); drag.current = null; setDragging(null) }
  useEffect(() => () => { const d = drag.current; if (d?.frame) cancelAnimationFrame(d.frame); drag.current = null }, [])

  const corners = rangeCorners(selection, projection)
  // A selection cleared under the finger (Escape on a keyboard) ends the drag: its next frame would otherwise
  // rebuild the range from where the drag began, and the handle that would end it is gone.
  const none = !corners
  // eslint-disable-next-line react-hooks/exhaustive-deps
  useEffect(() => { if (none) stop() }, [none])
  if (!corners) return null

  /** Moves the dragged corner to the cell under the finger, in `window`. */
  const apply = (window: ScrollWindow) => {
    const d = drag.current, p = now.current
    if (!d) return
    const x = Math.min(p.viewport.width - 1, Math.max(0, d.point.x)), y = Math.min(p.viewport.height - 1, Math.max(0, d.point.y))
    setDragging({ corner: d.corner, x, y })
    const target = hitTestViewport(window, p.projection, p.viewport, { x, y })
    if (!target || (window === p.window && d.target && target.row === d.target.row && target.col === d.target.col)) return
    d.target = target
    try { p.onSelect(selectCell(d.base, p.projection, target, { extend: true }), window, target, true) } catch { /* a cell that cannot be selected leaves the range as it is */ }
  }
  const tick = () => {
    const d = drag.current, p = now.current
    if (!d) return
    const by = !d.moved ? { x: 0, y: 0 } : { x: edge(d.point.x, p.viewport.width), y: edge(d.point.y, p.viewport.height) }
    if (by.x || by.y) {
      const next = scrollBy(p.window, p.projection, p.viewport, by)
      if (next !== p.window) apply(next)
    }
    d.frame = requestAnimationFrame(tick)
  }
  const local = (e: { clientX: number; clientY: number }, grab: { x: number; y: number }) => {
    const bounds = layer.current?.getBoundingClientRect()
    return { x: e.clientX - (bounds?.left ?? 0) - grab.x, y: e.clientY - (bounds?.top ?? 0) - grab.y }
  }
  const begin = (pressed: Corner, pressedAt: { x: number; y: number }) => (e: ReactPointerEvent<HTMLDivElement>) => {
    if (e.button !== 0 || drag.current) return
    e.preventDefault()
    e.stopPropagation()
    try { e.currentTarget.setPointerCapture?.(e.pointerId) } catch { /* capture is an optimization */ }
    // The handles of a small cell overlap, and the later one covers the other's knob: the finger takes the handle
    // whose knob it is nearer, whichever element it landed on.
    const finger = local(e, { x: 0, y: 0 })
    const other: Corner = pressed === 'first' ? 'last' : 'first'
    const otherAt = cornerPoint(scroll, projection, viewport, corners[other], other)
    const nearer = !!otherAt && Math.hypot(finger.x - otherAt.x, finger.y - otherAt.y) < Math.hypot(finger.x - pressedAt.x, finger.y - pressedAt.y)
    const corner = nearer ? other : pressed, at = nearer ? otherAt : pressedAt
    const fixed = corner === 'first' ? corners.last : corners.first
    // The finger holds the knob on the corner; the cell it moves to is the one just inside that corner.
    const inset = corner === 'first' ? 1 : -1
    const point = local(e, { x: 0, y: 0 })
    const grab = { x: point.x - (at.x + inset), y: point.y - (at.y + inset) }
    drag.current = { corner, pointerId: e.pointerId, base: selectCell(selection, projection, fixed), grab, point: { x: at.x + inset, y: at.y + inset }, start: { x: e.clientX, y: e.clientY }, moved: false, target: corner === 'first' ? corners.first : corners.last, frame: 0 }
    setDragging({ corner, x: at.x, y: at.y })
    drag.current.frame = requestAnimationFrame(tick)
  }
  const move = (e: ReactPointerEvent<HTMLDivElement>) => {
    const d = drag.current
    if (!d || e.pointerId !== d.pointerId) return
    e.stopPropagation()
    if (!d.moved && Math.hypot(e.clientX - d.start.x, e.clientY - d.start.y) < DRAG_SLOP) return
    d.moved = true
    d.point = local(e, d.grab)
    apply(now.current.window)
  }
  const end = (e: ReactPointerEvent<HTMLDivElement>) => {
    const d = drag.current, p = now.current
    if (!d || e.pointerId !== d.pointerId) return
    e.stopPropagation()
    stop()
    if (d.moved || e.type !== 'pointerup') return
    // A tap: the target covers part of the cells around the corner, and a tap there is meant for the cell.
    const target = hitTestViewport(p.window, p.projection, p.viewport, local(e, { x: 0, y: 0 }))
    if (!target) return
    try { p.onSelect(selectCell(p.selection, p.projection, target), p.window, target, false) } catch { /* as above */ }
  }

  const handle = (corner: Corner): ReactElement | null => {
    // The dragged handle stays under the finger even when its corner has left the view.
    const at = dragging?.corner === corner ? dragging : cornerPoint(scroll, projection, viewport, corners[corner], corner)
    if (!at) return null
    return <div key={corner} data-officeview-ui="range-handle" data-corner={corner} aria-hidden="true"
      onPointerDown={begin(corner, at)} onPointerMove={move} onPointerUp={end} onPointerCancel={end} onClick={e => e.stopPropagation()}
      style={{ position: 'absolute', left: at.x - RANGE_HANDLE_TARGET / 2, top: at.y - RANGE_HANDLE_TARGET / 2, width: RANGE_HANDLE_TARGET, height: RANGE_HANDLE_TARGET, touchAction: 'none', pointerEvents: 'auto' }}>
      <span style={{ position: 'absolute', left: (RANGE_HANDLE_TARGET - KNOB) / 2, top: (RANGE_HANDLE_TARGET - KNOB) / 2, width: KNOB, height: KNOB, borderRadius: '50%', background: 'var(--ov-color-accent)', boxShadow: '0 0 0 2px var(--ov-color-surface)' }} />
    </div>
  }
  // The layer is the cells' own box: a handle never covers a header, and one past the edge is clipped.
  return <div ref={layer} data-officeview-range-handles="" style={{ position: 'absolute', left: gutter, top: headerHeight, width: viewport.width, height: viewport.height, overflow: 'hidden', pointerEvents: 'none', zIndex: 2 }}>
    {handle('first')}{handle('last')}
  </div>
}
