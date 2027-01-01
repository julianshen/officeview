import { afterEach, describe, expect, it } from 'vitest'
import { cleanup, fireEvent, render } from '@testing-library/react'
import { GridSemantics, type GridTransition } from '../src/components/xlsx/GridSemantics'
import { RANGE_HANDLE_TARGET, cornerPoint, rangeCorners } from '../src/components/xlsx/rangeHandles'
import { gridFixture } from './helpers/xlsx-grid-fixture'
import { createAxisMetrics } from '../src/xlsx/view/axes'
import { createRowOrder } from '../src/xlsx/view/order'
import { createSheetMetrics } from '../src/xlsx/view/projection'
import { createScrollWindow, setScrollOffset } from '../src/xlsx/view/scrollWindow'
import { emptyGridSelection, rowContains, selectCell, selectHeader } from '../src/xlsx/view/selection'
import { createIntervalSet, visibilityFromHidden } from '../src/xlsx/view/visibility'

const visibility = visibilityFromHidden(createIntervalSet([]))
const projection = createSheetMetrics({ rows: createAxisMetrics({ logicalCount: 100, defaultSizeCss: 20 }), cols: createAxisMetrics({ logicalCount: 100, defaultSizeCss: 64 }) })
const sheet = projection
const viewport = { width: 640, height: 400 }
const view = { baseHidden: createIntervalSet([]), visibility, filter: null, sort: null }
const cell = (row: number, col: number) => ({ row, col })
const range = (from: { row: number; col: number }, to: { row: number; col: number }) => selectCell(selectCell(emptyGridSelection(), projection, from), projection, to, { extend: true })
const contains = (selection: ReturnType<typeof emptyGridSelection>, at: { row: number; col: number }) => selection.ranges.some(part => rowContains(part.rows, at.row) && part.cols.some(r => at.col >= r.c0 && at.col <= r.c1))

const media = window.matchMedia
const coarse = (on: boolean) => { window.matchMedia = ((query: string) => ({ matches: on && query.includes('pointer: coarse'), media: query, onchange: null, addEventListener() {}, removeEventListener() {}, addListener() {}, removeListener() {}, dispatchEvent: () => false })) as never }
afterEach(() => { cleanup(); window.matchMedia = media })

describe('rangeCorners', () => {
  it('is the rectangle between anchor and active, whichever way the range was made', () => {
    expect(rangeCorners(range(cell(2, 1), cell(5, 4)), projection)).toEqual({ first: cell(2, 1), last: cell(5, 4) })
    expect(rangeCorners(range(cell(5, 4), cell(2, 1)), projection)).toEqual({ first: cell(2, 1), last: cell(5, 4) })
    expect(rangeCorners(range(cell(5, 1), cell(2, 4)), projection)).toEqual({ first: cell(2, 1), last: cell(5, 4) })
    expect(rangeCorners(selectCell(emptyGridSelection(), projection, cell(3, 3)), projection)).toEqual({ first: cell(3, 3), last: cell(3, 3) })
  })
  it('follows display order in a sorted view', () => {
    // Display slots 0..3 show source rows 0, 3, 1, 2.
    const sorted = createSheetMetrics({ rows: createAxisMetrics({ logicalCount: 100, defaultSizeCss: 20 }), cols: createAxisMetrics({ logicalCount: 100, defaultSizeCss: 64 }), order: createRowOrder([{ r0: 0, r1: 3, sourceAtOffset: Uint32Array.of(0, 3, 1, 2) }]) })
    const selection = selectCell(selectCell(emptyGridSelection(), sorted, cell(2, 0)), sorted, cell(3, 2), { extend: true })
    // Source 2 is slot 3 and source 3 is slot 1: the first corner is the upper slot's row.
    expect(rangeCorners(selection, sorted)).toEqual({ first: cell(3, 0), last: cell(2, 2) })
  })
  it('has no corners for nothing selected or for whole rows and columns', () => {
    expect(rangeCorners(emptyGridSelection(), projection)).toBeNull()
    expect(rangeCorners(selectHeader(emptyGridSelection(), projection, 'column', 2), projection)).toBeNull()
    expect(rangeCorners(selectHeader(emptyGridSelection(), projection, 'row', 2), projection)).toBeNull()
  })
})

describe('cornerPoint', () => {
  const window = createScrollWindow(projection, viewport)
  it('is the first cell\'s top left and the last cell\'s bottom right', () => {
    expect(cornerPoint(window, projection, viewport, cell(2, 1), 'first')).toEqual({ x: 64, y: 40 })
    expect(cornerPoint(window, projection, viewport, cell(5, 4), 'last')).toEqual({ x: 320, y: 120 })
  })
  it('is null for a corner scrolled out of the view or under a frozen pane', () => {
    const scrolled = setScrollOffset(window, projection, viewport, { x: 0, y: 400 })
    expect(cornerPoint(scrolled, projection, viewport, cell(2, 1), 'first')).toBeNull()
    expect(cornerPoint(window, projection, viewport, cell(60, 1), 'last')).toBeNull()
    const frozen = setScrollOffset(createScrollWindow(projection, viewport, { frozen: { rows: 1, cols: 1 } }), projection, viewport, { x: 300, y: 0 })
    // Column 2 is scrolled under the frozen first column.
    expect(cornerPoint(frozen, projection, viewport, cell(3, 2), 'first')).toBeNull()
    expect(cornerPoint(frozen, projection, viewport, cell(3, 0), 'first')).not.toBeNull()
  })
})

describe('<GridSemantics> range handles', () => {
  function mount(selection = range(cell(2, 1), cell(5, 4)), projection = sheet) {
    const seen: GridTransition[] = []
    let current = selection, window = createScrollWindow(projection, viewport)
    const props = () => gridFixture({ projection, viewport, window, selection: current, view, onChange: t => { seen.push(t); current = t.selection; window = t.window; ui.rerender(<GridSemantics {...props()} />) } })
    const ui = render(<GridSemantics {...props()} />)
    const layer = ui.container.querySelector('[data-officeview-range-handles]') as HTMLElement | null
    const handle = (corner: 'first' | 'last') => ui.container.querySelector(`[data-officeview-ui="range-handle"][data-corner="${corner}"]`) as HTMLElement
    // jsdom has no layout: the layer is the cells' box, at the page origin.
    if (layer) layer.getBoundingClientRect = () => ({ left: 0, top: 0, width: viewport.width, height: viewport.height, right: viewport.width, bottom: viewport.height, x: 0, y: 0, toJSON: () => ({}) }) as DOMRect
    return { ui, seen, handle, layer, selection: () => current }
  }
  const touch = (clientX: number, clientY: number) => ({ pointerId: 9, pointerType: 'touch', button: 0, clientX, clientY, bubbles: true })

  it('a coarse pointer gets a 44px handle on each corner of the range; a fine pointer gets none', () => {
    coarse(true)
    const { handle, ui } = mount()
    for (const [corner, x, y] of [['first', 64, 40], ['last', 320, 120]] as const) {
      const style = handle(corner).style
      expect([style.left, style.top, style.width, style.height]).toEqual([`${x - RANGE_HANDLE_TARGET / 2}px`, `${y - RANGE_HANDLE_TARGET / 2}px`, '44px', '44px'])
      expect(style.touchAction).toBe('none')
    }
    ui.unmount()
    coarse(false)
    expect(mount().ui.container.querySelector('[data-officeview-ui="range-handle"]')).toBeNull()
  })

  it('dragging the last handle moves that corner; the first corner stays', () => {
    coarse(true)
    const { handle, seen, selection } = mount()
    fireEvent.pointerDown(handle('last'), touch(320, 120))
    // Into column 6 (384..448), row 8 (160..180).
    fireEvent.pointerMove(handle('last'), touch(400, 170))
    fireEvent.pointerUp(handle('last'), touch(400, 170))
    expect(rangeCorners(selection(), projection)).toEqual({ first: cell(2, 1), last: cell(8, 6) })
    expect(contains(selection(), cell(8, 6))).toBe(true)
    expect(contains(selection(), cell(9, 6))).toBe(false)
    expect(seen.length).toBeGreaterThan(0)
  })

  it('dragging the first handle moves that corner, and past the last corner the range turns over', () => {
    coarse(true)
    const { handle, selection } = mount()
    fireEvent.pointerDown(handle('first'), touch(64, 40))
    fireEvent.pointerMove(handle('first'), touch(10, 5))
    expect(rangeCorners(selection(), projection)).toEqual({ first: cell(0, 0), last: cell(5, 4) })
    // Past the fixed corner (row 5, column 4): the fixed cell is now the first corner.
    fireEvent.pointerMove(handle('first'), touch(500, 300))
    fireEvent.pointerUp(handle('first'), touch(500, 300))
    expect(rangeCorners(selection(), projection)).toEqual({ first: cell(5, 4), last: cell(15, 7) })
  })

  it('a finger held at the bottom edge scrolls the sheet and the range grows with it', async () => {
    coarse(true)
    const { handle, seen, selection } = mount()
    fireEvent.pointerDown(handle('last'), touch(320, 120))
    fireEvent.pointerMove(handle('last'), touch(320, 398))
    await new Promise(r => setTimeout(r, 300))
    fireEvent.pointerUp(handle('last'), touch(320, 398))
    const scrolled = seen[seen.length - 1].window.logicalOrigin.y
    expect(scrolled).toBeGreaterThan(0)
    // Further than the 20 rows the view shows.
    expect(rangeCorners(selection(), projection)!.last.row).toBeGreaterThan(20)
    const settled = seen.length
    await new Promise(r => setTimeout(r, 100))
    expect(seen.length).toBe(settled)
  })

  it('a tap on a handle selects the cell under the finger, as a tap on the cell would', () => {
    coarse(true)
    const { handle, selection } = mount()
    // The last handle's target reaches 22px into the cell past the corner: column 5, row 6.
    fireEvent.pointerDown(handle('last'), touch(330, 130))
    fireEvent.pointerUp(handle('last'), touch(330, 130))
    expect(selection().active).toEqual(cell(6, 5))
    expect(rangeCorners(selection(), projection)).toEqual({ first: cell(6, 5), last: cell(6, 5) })
  })

  it('overlapping handles of a small range: a press takes the handle whose knob it is nearer, not the one on top', () => {
    coarse(true)
    // 10px cells, as a sheet zoomed far out: the range's corners are 20px apart, inside one 44px target.
    const small = createSheetMetrics({ rows: createAxisMetrics({ logicalCount: 100, defaultSizeCss: 10 }), cols: createAxisMetrics({ logicalCount: 100, defaultSizeCss: 10 }) })
    const selection = selectCell(selectCell(emptyGridSelection(), small, cell(2, 2)), small, cell(3, 3), { extend: true })
    const { handle, selection: current } = mount(selection, small)
    // The first knob is at 20,20 and the last handle's target (18..62) covers it. A press there that lands on the
    // last handle moves the first corner, and the last corner stays.
    fireEvent.pointerDown(handle('last'), touch(21, 21))
    fireEvent.pointerMove(handle('last'), touch(6, 6))
    fireEvent.pointerUp(handle('last'), touch(6, 6))
    expect(rangeCorners(current(), small)).toEqual({ first: cell(0, 0), last: cell(3, 3) })
  })

  it('a selection cleared during a drag at the edge stays cleared: the drag ends with it', async () => {
    coarse(true)
    const { handle, seen, selection, ui } = mount()
    fireEvent.pointerDown(handle('last'), touch(320, 120))
    fireEvent.pointerMove(handle('last'), touch(320, 398))
    await new Promise(r => setTimeout(r, 100))
    const grid = ui.container.querySelector('[role="grid"]') as HTMLElement
    grid.focus()
    fireEvent.keyDown(grid, { key: 'Escape' })
    expect(rangeCorners(selection(), projection)).toBeNull()
    const settled = seen.length
    await new Promise(r => setTimeout(r, 200))
    expect(seen.length).toBe(settled)
    expect(rangeCorners(selection(), projection)).toBeNull()
  })

  it('a whole-column selection has no handles', () => {
    coarse(true)
    const { ui } = mount(selectHeader(emptyGridSelection(), projection, 'column', 2))
    expect(ui.container.querySelector('[data-officeview-ui="range-handle"]')).toBeNull()
  })
})
