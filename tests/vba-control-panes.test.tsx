/**
 * Macro hit targets match the visible pixels of their shapes: clipped to the
 * cell viewport on every side, and split where a shape crosses a frozen line,
 * each fragment placed with its own pane's scroll origin. A control stays one
 * tab stop however many fragments it has. No macro is chosen or run.
 */
import { afterEach, describe, expect, it, vi } from 'vitest'
import { cleanup, fireEvent, render, within } from '@testing-library/react'
import JSZip from 'jszip'
import MacroSheet from '../src/components/xlsx/MacroSheet'
import type { ProjectReader } from '../src/core/vba/access'
import { OfficePackage } from '../src/core/zip'
import { parseXlsx } from '../src/xlsx/parse'
import type { ScrollWindow } from '../src/xlsx/view/contracts'
import { businessWorkbook } from './helpers/vba-workbook'

afterEach(cleanup)

type Rect = [left: number, top: number, width: number, height: number]
interface Pane { origin?: [x: number, y: number]; zoom?: number; frozen?: [left: number, top: number] }
type Kind = 'shape' | 'button'

const viewport = { width: 400, height: 300 }
const EMU = 9525
const shapeXml = ([x, y, width, height]: Rect) =>
  `<xdr:absoluteAnchor><xdr:pos x="${x * EMU}" y="${y * EMU}"/><xdr:ext cx="${width * EMU}" cy="${height * EMU}"/>` +
  '<xdr:sp macro="Book.Clear"><xdr:nvSpPr><xdr:cNvPr id="2" name="shape"/><xdr:cNvSpPr/></xdr:nvSpPr>' +
  '<xdr:spPr><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></xdr:spPr></xdr:sp><xdr:clientData/></xdr:absoluteAnchor>'
const buttonXml = (rect: Rect) => {
  const [x, y, width, height] = rect.map(px => px * 3 / 4)
  return `<v:shape id="button" style="position:absolute;margin-left:${x}pt;margin-top:${y}pt;width:${width}pt;height:${height}pt">` +
    '<x:ClientData ObjectType="Button"><x:FmlaMacro>[0]!Total</x:FmlaMacro></x:ClientData></v:shape>'
}

async function mount(controls: Partial<Record<Kind, Rect>>, { origin = [0, 0], zoom = 1, frozen }: Pane = {}) {
  const zip = await JSZip.loadAsync(await businessWorkbook())
  zip.file('xl/drawings/drawing1.xml', '<xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">' +
    (controls.shape ? shapeXml(controls.shape) : '') + '</xdr:wsDr>')
  zip.file('xl/drawings/vmlDrawing1.vml', '<xml xmlns:v="urn:schemas-microsoft-com:vml" xmlns:x="urn:schemas-microsoft-com:office:excel">' +
    (controls.button ? buttonXml(controls.button) : '') + '</xml>')
  const doc = await parseXlsx(await OfficePackage.load(await zip.generateAsync({ type: 'uint8array' })))
  const scroll: ScrollWindow = {
    logicalOrigin: { x: origin[0], y: origin[1] }, physicalPosition: { x: 0, y: 0 }, physicalExtent: { width: 4000, height: 3000 }, zoom, deviceScale: 1,
    ...(frozen ? { frozen: { cols: frozen[0] ? 1 : 0, rows: frozen[1] ? 1 : 0, left: frozen[0], top: frozen[1] } } : {}),
  }
  // Never settles: a click can ask for the project, but nothing is discovered.
  const read = vi.fn<ProjectReader>(() => new Promise(() => {}))
  const view = (position: ScrollWindow) => <MacroSheet doc={doc} read={read}>
    {(_model, _cursor, layer) => <div data-testid="layer">{layer(0, position, viewport)}</div>}
  </MacroSheet>
  const ui = render(view(scroll))
  const layer = ui.getByTestId('layer')
  const scrollTo = (x: number, y: number) => ui.rerender(view({ ...scroll, logicalOrigin: { x, y } }))
  return { layer, read, scrollTo, fragments: [...layer.querySelectorAll<HTMLElement>('button, [data-macro-fragment]')] }
}
const px = (value: string) => Math.round(parseFloat(value) * 1e6) / 1e6
const rects = (fragments: readonly HTMLElement[]) => fragments
  .map(({ style }): Rect => [px(style.left), px(style.top), px(style.width), px(style.height)])
  .sort((a, b) => a[1] - b[1] || a[0] - b[0])

const cases: [name: string, control: Rect, pane: Pane, expected: Rect[]][] = [
  ['past the left and top edges', [100, 50, 80, 40], { origin: [120, 60] }, [[0, 0, 60, 30]]],
  ['past the left and top edges at 200%', [100, 50, 80, 40], { origin: [120, 60], zoom: 2 }, [[0, 0, 120, 60]]],
  ['past the right and bottom edges', [360, 280, 80, 40], {}, [[360, 280, 40, 20]]],
  ['larger than the viewport', [10, 10, 1000, 900], { origin: [50, 50] }, [[0, 0, 400, 300]]],
  ['ending exactly at the top edge', [100, 50, 80, 40], { origin: [0, 90] }, []],
  ['starting exactly at the right edge', [400, 50, 80, 40], {}, []],

  ['across the frozen row line', [120, 40, 80, 50], { frozen: [0, 60] }, [[120, 40, 80, 20], [120, 60, 80, 30]]],
  ['across the frozen row line, scrolled', [120, 40, 80, 50], { frozen: [0, 60], origin: [30, 15] }, [[90, 40, 80, 20], [90, 60, 80, 15]]],
  ['across the frozen column line, scrolled', [70, 80, 100, 40], { frozen: [100, 0], origin: [20, 10] }, [[70, 70, 30, 40], [100, 70, 50, 40]]],
  ['across both frozen lines, scrolled', [80, 40, 100, 60], { frozen: [100, 60], origin: [10, 5] },
    [[80, 40, 20, 20], [100, 40, 70, 20], [80, 60, 20, 35], [100, 60, 70, 35]]],
  ['across both frozen lines, scrolled at 150%', [80, 40, 100, 60], { frozen: [100, 60], origin: [10, 5], zoom: 1.5 },
    [[120, 60, 30, 30], [150, 60, 105, 30], [120, 90, 30, 52.5], [150, 90, 105, 52.5]]],
  ['across both frozen lines with its scrolling columns hidden', [80, 40, 100, 60], { frozen: [100, 60], origin: [200, 5] },
    [[80, 40, 20, 20], [80, 60, 20, 35]]],
  ['across the frozen row line and past the right edge', [350, 40, 100, 60], { frozen: [100, 60] }, [[350, 40, 50, 20], [350, 60, 50, 40]]],
  ['in the body, partly under the frozen rows', [120, 70, 80, 30], { frozen: [0, 60], origin: [0, 30] }, [[120, 60, 80, 10]]],
  ['in the body, wholly under the frozen rows', [120, 70, 80, 30], { frozen: [0, 60], origin: [0, 50] }, []],
]

describe.each<Kind>(['shape', 'button'])('macro hit targets of a bound %s', kind => {
  it.each(cases)('%s', async (_name, control, pane, expected) => {
    const { layer, read, fragments } = await mount({ [kind]: control }, pane)
    expect(rects(fragments)).toEqual(expected)
    if (!expected.length) return
    // One named tab stop, whichever fragments are visible.
    expect(fragments.filter(fragment => fragment.tabIndex >= 0)).toHaveLength(1)
    const named = within(layer).getByRole('button', { name: 'Review macro for ' + kind })
    expect(named.tabIndex).toBe(0)
    expect(fragments.filter(fragment => fragment !== named).every(fragment => fragment.getAttribute('aria-hidden') === 'true')).toBe(true)
    // Click the last piece, including the pointer-only extension of a split shape.
    expect(read).not.toHaveBeenCalled()
    fireEvent.click(fragments.at(-1)!)
    expect(read).toHaveBeenCalledTimes(1)
  })
})

it('keeps one tab stop for each of two split controls', async () => {
  const { layer, fragments } = await mount({ shape: [80, 40, 100, 60], button: [220, 30, 60, 50] }, { frozen: [100, 60] })
  expect(rects(fragments)).toEqual([[220, 30, 60, 30], [80, 40, 20, 20], [100, 40, 80, 20], [80, 60, 20, 40], [100, 60, 80, 40], [220, 60, 60, 20]])
  expect(fragments.filter(fragment => fragment.tabIndex >= 0)).toHaveLength(2)
  for (const kind of ['shape', 'button'])
    expect(within(layer).getByRole('button', { name: 'Review macro for ' + kind }).tabIndex).toBe(0)
})

it('keeps focus when scrolling makes the pinned piece the largest', async () => {
  const { layer, scrollTo } = await mount({ button: [120, 40, 80, 50] }, { frozen: [0, 60] })
  const button = within(layer).getByRole('button')
  expect(button.style.top).toBe('60px')
  button.focus()
  scrollTo(0, 15)
  expect(button.style.top).toBe('40px')
  expect(document.activeElement).toBe(button)
  expect(layer.textContent).toBe('total')
})
