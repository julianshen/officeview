/**
 * Macro hit targets follow their painted shapes when a row or column is
 * resized for the session: a one-cell anchor moves, a two-cell anchor moves
 * and stretches, an absolute anchor stays. No macro is chosen or run.
 */
import { afterEach, expect, it } from 'vitest'
import { act, cleanup, fireEvent, render, waitFor, type RenderResult } from '@testing-library/react'
import JSZip from 'jszip'
import InteractiveSheetDoc from '../src/components/xlsx/InteractiveSheetDoc'
import { OfficePackage } from '../src/core/zip'
import { parseXlsx } from '../src/xlsx/parse'
import { FIRST_PAINT_TEST, FIRST_PAINT_WAIT } from './helpers/viewer-timing'
import { businessWorkbook } from './helpers/vba-workbook'

afterEach(cleanup)

const EMU = 9525
const cell = (tag: 'from' | 'to', col: number, colPx: number, row: number, rowPx: number) =>
  `<xdr:${tag}><xdr:col>${col}</xdr:col><xdr:colOff>${colPx * EMU}</xdr:colOff><xdr:row>${row}</xdr:row><xdr:rowOff>${rowPx * EMU}</xdr:rowOff></xdr:${tag}>`
const ext = (width: number, height: number) => `<xdr:ext cx="${width * EMU}" cy="${height * EMU}"/>`
const shape = (id: number, name: string) => `<xdr:sp macro="Book.Clear"><xdr:nvSpPr><xdr:cNvPr id="${id}" name="${name}"/><xdr:cNvSpPr/></xdr:nvSpPr>` +
  '<xdr:spPr><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></xdr:spPr></xdr:sp><xdr:clientData/>'

// Default cells are 64 by 20 CSS px. Every relative shape starts below row 1.
const drawings = '<xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">' +
  `<xdr:oneCellAnchor>${cell('from', 1, 6, 2, 4)}${ext(50, 24)}${shape(2, 'One cell')}</xdr:oneCellAnchor>` +
  `<xdr:twoCellAnchor>${cell('from', 1, 0, 4, 0)}${cell('to', 2, 0, 6, 0)}${shape(3, 'Two cell')}</xdr:twoCellAnchor>` +
  `<xdr:twoCellAnchor>${cell('from', 0, 10, 7, 0)}${cell('to', 1, 20, 8, 0)}${shape(4, 'Spanning')}</xdr:twoCellAnchor>` +
  `<xdr:absoluteAnchor><xdr:pos x="${70 * EMU}" y="${200 * EMU}"/>${ext(50, 24)}${shape(5, 'Absolute')}</xdr:absoluteAnchor></xdr:wsDr>`
const names = ['One cell', 'Two cell', 'Spanning', 'Absolute'] as const
type Box = [left: number, top: number, width: number, height: number]
type Boxes = Record<typeof names[number], Box>
const authored: Boxes = {
  'One cell': [70, 44, 50, 24],
  'Two cell': [64, 80, 64, 40],
  Spanning: [10, 140, 74, 20],
  Absolute: [70, 200, 50, 24],
}

async function mount() {
  const zip = await JSZip.loadAsync(await businessWorkbook())
  zip.file('xl/drawings/drawing1.xml', drawings)
  const doc = await parseXlsx(await OfficePackage.load(await zip.generateAsync({ type: 'uint8array' })))
  // The first asset publication changes fontGen and remounts ResizeHandles.
  // A drag started on the provisional grid is cancelled by that remount.
  let fontGen = 0
  const ui = render(<InteractiveSheetDoc doc={doc} allowMacroExecution onFrame={frame => { fontGen = frame.identity.fontGen }} />)
  await waitFor(() => expect(fontGen).toBeGreaterThan(0), FIRST_PAINT_WAIT)
  await waitFor(() => expect(targets(ui)).toEqual(authored), FIRST_PAINT_WAIT)
  return ui
}
function targets(ui: RenderResult) {
  return Object.fromEntries(names.map(name => {
    const { style } = ui.getByRole('button', { name: 'Review macro for ' + name })
    return [name, [style.left, style.top, style.width, style.height].map(parseFloat)]
  }))
}
const columnA = (ui: RenderResult) => parseFloat(ui.getByRole('columnheader', { name: /^Column A\b/ }).style.width)
function resizeA1(ui: RenderResult, key: 'ArrowRight' | 'ArrowDown') {
  fireEvent.change(ui.getByRole('textbox', { name: 'Go To cell' }), { target: { value: 'A1' } })
  fireEvent.click(ui.getByRole('button', { name: 'Go To' }))
  const grid = ui.getByRole('grid')
  act(() => grid.focus())
  fireEvent.keyDown(grid, { key, altKey: true, shiftKey: true })
}

it('moves and stretches hit targets with a dragged column, and restores them on Reset sizes', FIRST_PAINT_TEST, async () => {
  const ui = await mount()
  const handle = ui.container.querySelector<HTMLElement>('[data-resize-column="0"]')!
  fireEvent.pointerDown(handle, { button: 0, pointerId: 1, clientX: 100, clientY: 10 })
  fireEvent.pointerMove(window, { pointerId: 1, clientX: 140, clientY: 10 })
  expect(ui.container.querySelector('[data-officeview-ui="resize-guide"]')?.textContent).toBe('Width: 104 px')
  fireEvent.pointerUp(window, { pointerId: 1, clientX: 140, clientY: 10 })
  await waitFor(() => expect(columnA(ui)).toBe(104))
  await waitFor(() => expect(targets(ui)).toEqual({
    'One cell': [110, 44, 50, 24],
    'Two cell': [104, 80, 64, 40],
    Spanning: [10, 140, 114, 20],
    Absolute: authored.Absolute,
  }))
  fireEvent.click(ui.getByRole('button', { name: 'More sheet actions' }))
  fireEvent.click(ui.getByRole('menuitem', { name: 'Reset sizes' }))
  await waitFor(() => expect(columnA(ui)).toBe(64))
  await waitFor(() => expect(targets(ui)).toEqual(authored))
})

it('moves hit targets below a resized row', FIRST_PAINT_TEST, async () => {
  const ui = await mount()
  resizeA1(ui, 'ArrowDown')
  await waitFor(() => expect(ui.container.textContent).toMatch(/Row 1 height 28 pixels/))
  await waitFor(() => expect(targets(ui)).toEqual({
    'One cell': [70, 52, 50, 24],
    'Two cell': [64, 88, 64, 40],
    Spanning: [10, 148, 74, 20],
    Absolute: authored.Absolute,
  }))
})
