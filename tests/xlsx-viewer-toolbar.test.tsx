/**
 * Restyle stage 2, Task 3: the sheet toolbar is one row. Left to right: the
 * name box (`Go To cell` + `Go To`), the actions, the docked zoom, Find, and
 * the "More sheet actions" menu, which holds the address space radio group and
 * Reset sizes. The name box shows the active cell in the chosen space.
 */
import { inEnglish } from './helpers/sheet-words'
import { afterEach, describe, expect, it, vi } from 'vitest'
import { act, cleanup, fireEvent, render, waitFor, type RenderResult } from '@testing-library/react'
import InteractiveSheetDoc from '../src/components/xlsx/InteractiveSheetDoc'
import RemoteDocView from '../src/components/remote/RemoteDocView'
import type { RemoteOfficeDoc } from '../src/stream/remote/remote-doc'
import type { StreamSheetLayout } from '../src/stream/sheet-wire'
import { workbookOf } from './helpers/xlsx-find'
import { chooseAddressSpace } from './helpers/address-space'
import { FIRST_PAINT_WAIT } from './helpers/viewer-timing'

afterEach(cleanup)

const docOf = () => workbookOf([{ sheetId: 'A', cells: [
  { row: 0, col: 0, value: 'Name' }, { row: 0, col: 1, value: 'N' },
  { row: 1, col: 0, value: 'beta' }, { row: 1, col: 1, value: 2 },
  { row: 2, col: 0, value: 'alpha' }, { row: 2, col: 1, value: 1 },
  { row: 3, col: 0, value: 'gamma' }, { row: 3, col: 1, value: 3 },
] }])

async function mount(props: Record<string, unknown> = {}): Promise<RenderResult> {
  const ui = render(<InteractiveSheetDoc doc={docOf()} {...props} />)
  await waitFor(() => expect(ui.getByRole('status').textContent).not.toContain('Loading sheet'), FIRST_PAINT_WAIT)
  await waitFor(() => ui.getByRole('grid'), FIRST_PAINT_WAIT)
  return ui
}
const nameBox = (ui: RenderResult) => ui.getByRole('textbox', { name: 'Go To cell' }) as HTMLInputElement
const more = (ui: RenderResult) => ui.getByRole('button', { name: 'More sheet actions' })
function goTo(ui: RenderResult, at: string) {
  act(() => { fireEvent.change(nameBox(ui), { target: { value: at } }) })
  act(() => { fireEvent.keyDown(nameBox(ui), { key: 'Enter' }); fireEvent.submit(nameBox(ui).closest('form')!) })
}
const activeCellName = (ui: RenderResult) => {
  const grid = ui.getByRole('grid'), id = grid.getAttribute('aria-activedescendant')
  return id ? ui.container.ownerDocument.getElementById(id)?.getAttribute('aria-label') ?? ui.container.ownerDocument.getElementById(id)?.textContent ?? '' : ''
}

describe('one-row sheet toolbar', () => {
  it('the toolbar is one row: name box, actions, search, More sheet actions — in that DOM order', async () => {
    const ui = await mount()
    const toolbar = ui.container.querySelector('[data-officeview-ui="sheet-toolbar"]') as HTMLElement
    // One row is measured in the browser (ui-restyle-toolbar.spec.ts); here: the row's height floor is the control height + 12 px.
    expect(toolbar.className).toContain('ov:min-h-[calc(var(--ov-control-height)+12px)]')
    const order = [nameBox(ui), ui.getByRole('button', { name: 'Copy selection' }), ui.getByLabelText('Search document'), more(ui)]
    for (const el of order) expect(toolbar.contains(el)).toBe(true)
    for (let i = 1; i < order.length; i++) {
      expect(order[i - 1].compareDocumentPosition(order[i]) & Node.DOCUMENT_POSITION_FOLLOWING, `item ${i} follows item ${i - 1}`).toBeTruthy()
    }
    // Find sits inline in the toolbar now, not floating over the grid.
    expect(ui.getByTestId('officeview-search').getAttribute('data-variant')).toBe('inline')
    expect(toolbar.querySelector('[role="separator"]')).not.toBeNull()
    expect(more(ui).getAttribute('aria-haspopup')).toBe('menu')
  })

  it('the name box shows the active cell (click C4 → "C4") and Enter on "B2" navigates there', async () => {
    const ui = await mount()
    expect(nameBox(ui).value).toBe('')
    // C4 under the 44 px row-header gutter and the column header: three 64 px columns and three 20 px rows in.
    act(() => { fireEvent.click(ui.getByRole('grid'), { clientX: 44 + 2 * 64 + 10, clientY: 44 + 3 * 20 + 5, detail: 1 }) })
    await waitFor(() => expect(nameBox(ui).value).toBe('C4'))
    goTo(ui, 'b2')
    await waitFor(() => expect(nameBox(ui).value).toBe('B2'))
    expect(activeCellName(ui)).toMatch(/^B2\b/)
    // Free text while editing; Escape reverts to the active cell.
    act(() => { nameBox(ui).focus(); fireEvent.change(nameBox(ui), { target: { value: 'D9' } }) })
    expect(nameBox(ui).value).toBe('D9')
    act(() => { fireEvent.keyDown(nameBox(ui), { key: 'Escape' }) })
    expect(nameBox(ui).value).toBe('B2')
    // Blur reverts too.
    act(() => { fireEvent.change(nameBox(ui), { target: { value: 'E5' } }) })
    act(() => { fireEvent.blur(nameBox(ui)) })
    expect(nameBox(ui).value).toBe('B2')
    expect(nameBox(ui).placeholder).toBe('A1')
    expect(nameBox(ui).maxLength).toBe(16)
  })

  it('Original cell in the ⋯ menu makes the name box navigate in source coordinates (sorted sheet: B2 source ≠ B2 displayed)', async () => {
    const ui = await mount()
    goTo(ui, 'A1')
    fireEvent.click(ui.getByRole('button', { name: 'Cycle sort column A' }))
    await waitFor(() => expect(ui.container.textContent).toMatch(/View-only sort applied/))
    // Sorted ascending: alpha (source row 3) shows in display row 2, beta (source row 2) in display row 3.
    await chooseAddressSpace(ui, 'Original cell')
    goTo(ui, 'B2')
    await waitFor(() => expect(nameBox(ui).value).toBe('B2'))
    expect(activeCellName(ui)).toMatch(/^B3\b.*original B2/)
    await chooseAddressSpace(ui, 'Displayed cell')
    expect(nameBox(ui).value).toBe('B3')
    goTo(ui, 'B2')
    await waitFor(() => expect(nameBox(ui).value).toBe('B2'))
    expect(activeCellName(ui)).toMatch(/^B2\b.*original B3/)
    await chooseAddressSpace(ui, 'Original cell')
    expect(nameBox(ui).value).toBe('B3')
  })

  it('reopening the ⋯ menu shows the chosen address space checked', async () => {
    const ui = await mount()
    fireEvent.click(more(ui))
    const menu = ui.getByRole('menu', { name: 'More sheet actions' })
    expect(menu.querySelector('[role="group"][aria-label="Address space"]')).not.toBeNull()
    expect(ui.getByRole('menuitemradio', { name: 'Displayed cell' }).getAttribute('aria-checked')).toBe('true')
    expect(ui.getByRole('menuitemradio', { name: 'Original cell' }).getAttribute('aria-checked')).toBe('false')
    fireEvent.click(ui.getByRole('menuitemradio', { name: 'Original cell' }))
    expect(ui.queryByRole('menu')).toBeNull()
    fireEvent.click(more(ui))
    expect(ui.getByRole('menuitemradio', { name: 'Original cell' }).getAttribute('aria-checked')).toBe('true')
    expect(ui.getByRole('menuitemradio', { name: 'Displayed cell' }).getAttribute('aria-checked')).toBe('false')
  })

  it('Reset sizes is a disabled menu item until a column is resized, then resets', async () => {
    const ui = await mount()
    expect(ui.queryByRole('button', { name: 'Reset sizes' })).toBeNull()
    fireEvent.click(more(ui))
    const item = () => ui.getByRole('menuitem', { name: 'Reset sizes' }) as HTMLButtonElement
    expect(item().disabled).toBe(true)
    expect(item().getAttribute('aria-describedby')).toBeTruthy()
    expect(ui.container.ownerDocument.getElementById(item().getAttribute('aria-describedby')!)?.textContent).toBe("Restore this sheet's workbook column widths and row heights")
    // A sentence does not fit a menu row: it is the accessible description only.
    expect(ui.container.ownerDocument.getElementById(item().getAttribute('aria-describedby')!)?.className).toBe('ov:sr-only')
    fireEvent.keyDown(ui.getByRole('menu'), { key: 'Escape' })
    goTo(ui, 'B1')
    const grid = ui.getByRole('grid')
    act(() => grid.focus())
    fireEvent.keyDown(grid, { key: 'ArrowRight', altKey: true, shiftKey: true })
    await waitFor(() => expect(ui.container.textContent).toMatch(/Column B width/))
    fireEvent.click(more(ui))
    expect(item().disabled).toBe(false)
    fireEvent.click(item())
    expect(ui.queryByRole('menu')).toBeNull()
    await waitFor(() => expect(ui.container.textContent).toMatch(/restored to the workbook sizes/))
    fireEvent.click(more(ui))
    expect(item().disabled).toBe(true)
  })

  it('an invalid address shows the alert and calls onNotice', async () => {
    const { SheetNavigator } = await import('../src/components/xlsx/SheetNavigator')
    const onNotice = vi.fn(), onNavigate = vi.fn()
    const ui = render(<SheetNavigator documentId="d" activeSheetId="s" activeCell="A1" space="display" onNavigate={onNavigate} onNotice={onNotice} />)
    fireEvent.change(nameBox(ui), { target: { value: 'ZZZZ1' } })
    fireEvent.click(ui.getByRole('button', { name: 'Go To' }))
    const alert = ui.getByRole('alert')
    expect(alert.textContent).toBe('Enter a valid cell address through XFD1048576.')
    expect(inEnglish(onNotice.mock.lastCall![0])).toBe('Enter a valid cell address through XFD1048576.')
    expect(onNavigate).not.toHaveBeenCalled()
    expect(nameBox(ui).getAttribute('aria-invalid')).toBe('true')
    // Typing clears it.
    fireEvent.change(nameBox(ui), { target: { value: 'A2' } })
    expect(ui.queryByRole('alert')).toBeNull()
  })

  it('a Go To that leaves the active cell unchanged (a hidden target) keeps the typed address, so Go To again resubmits it', async () => {
    const { SheetNavigator } = await import('../src/components/xlsx/SheetNavigator')
    const onNavigate = vi.fn()
    const props = { documentId: 'd', activeSheetId: 's', space: 'display' as const, onNavigate }
    const ui = render(<SheetNavigator {...props} activeCell="B2" />)
    fireEvent.change(nameBox(ui), { target: { value: 'A6' } })
    fireEvent.click(ui.getByRole('button', { name: 'Go To' }))
    expect(nameBox(ui).value).toBe('A6')
    fireEvent.click(ui.getByRole('button', { name: 'Go To' }))
    expect(onNavigate).toHaveBeenCalledTimes(2)
    expect(onNavigate).toHaveBeenLastCalledWith({ addressSpace: 'display', at: { rowSlot: 5, col: 0 } })
    // Once the active cell moves, the box shows it.
    ui.rerender(<SheetNavigator {...props} activeCell="C3" />)
    expect(nameBox(ui).value).toBe('C3')
  })

  it('keyboard Go To: focus moving from the box to the Go To button keeps the typed address; leaving the navigator reverts', async () => {
    const { SheetNavigator } = await import('../src/components/xlsx/SheetNavigator')
    const onNavigate = vi.fn()
    const ui = render(<><SheetNavigator documentId="d" activeSheetId="s" activeCell="B2" space="display" onNavigate={onNavigate} /><button type="button">outside</button></>)
    const box = nameBox(ui), go = ui.getByRole('button', { name: 'Go To' })
    act(() => { box.focus(); fireEvent.change(box, { target: { value: 'A6' } }) })
    // Tab: the box blurs toward the Go To button, inside the navigator.
    act(() => { fireEvent.blur(box, { relatedTarget: go }); go.focus() })
    expect(box.value).toBe('A6')
    // Enter on the focused button submits the form.
    act(() => { fireEvent.click(go) })
    expect(onNavigate).toHaveBeenLastCalledWith({ addressSpace: 'display', at: { rowSlot: 5, col: 0 } })
    // Tab again: focus leaves the navigator, so the edit reverts.
    const outside = ui.getByRole('button', { name: 'outside' })
    act(() => { fireEvent.blur(go, { relatedTarget: outside }); outside.focus() })
    expect(box.value).toBe('B2')
  })

  it('keyboard Go To in another window: focus moving from the box to Go To keeps the typed address', async () => {
    const { SheetNavigator } = await import('../src/components/xlsx/SheetNavigator')
    const frame = document.createElement('iframe')
    document.body.append(frame)
    const doc = frame.contentDocument!, container = doc.createElement('div')
    doc.body.append(container)
    const onNavigate = vi.fn()
    const ui = render(<SheetNavigator documentId="d" activeSheetId="s" activeCell="B2" space="display" onNavigate={onNavigate} />, { container, baseElement: doc.body })
    const box = nameBox(ui), go = ui.getByRole('button', { name: 'Go To' })
    expect(go instanceof Node).toBe(false)
    act(() => { box.focus(); fireEvent.change(box, { target: { value: 'A6' } }) })
    act(() => { fireEvent.blur(box, { relatedTarget: go }); go.focus() })
    expect(box.value).toBe('A6')
    act(() => { fireEvent.click(go) })
    expect(onNavigate).toHaveBeenLastCalledWith({ addressSpace: 'display', at: { rowSlot: 5, col: 0 } })
    ui.unmount()
    frame.remove()
  })

  it('no Address space select remains', async () => {
    const ui = await mount()
    expect(ui.queryByRole('combobox', { name: 'Address space' })).toBeNull()
  })
})

function wire(sheetId: string): StreamSheetLayout {
  return {
    sheetId, viewGen: 0, defaults: { rowPx: 20, colPx: 64 }, rows: [], cols: [], collapsedRows: [], collapsedCols: [],
    merges: [], filters: [], sort: null, filterSummary: [], authorHidden: false, counts: { visibleRows: 40, totalRows: 40 },
    used: { r0: 0, c0: 0, r1: 39, c1: 9 },
  } as StreamSheetLayout
}
function tilesDoc() {
  const list = [{ w: 300, h: 200 }, { w: 300, h: 200 }]
  const sheets = [{ sheetId: '0', name: 'First' }, { sheetId: '1', name: 'Second' }]
  return {
    kind: 'remote',
    manifest: {
      v: 1, docRef: 'doc-ref:toolbar', name: 'book.xlsx', kind: 'xlsx', units: { count: 2, list },
      can: { search: true, copy: false, print: true, textA11y: false, present: false, notes: false, links: false },
      caps: { copy: null, a11y: 'off', print: { maxPages: null, maxSessionPages: null } },
      recorder: { scalesBuckets: [1, 2] }, notices: [], sheetMode: 'tiles', sheets,
      tiles: { px: 512, zoomSteps: [0.25, 0.5, 1, 2, 4], dprs: [1, 2], palettes: ['light', 'dark'], maxBatch: 64 },
    },
    onManifestChange: vi.fn(() => () => {}),
    units: async () => list.map(u => ({ widthPx: u.w, heightPx: u.h })),
    paint: vi.fn(async () => {}), search: vi.fn(async () => ({ total: 0, truncated: false })), select: vi.fn(async () => ({ units: [], paragraphs: 0 })),
    copy: vi.fn(async () => ''), a11y: vi.fn(async () => []), print: vi.fn(async () => []), paintNotes: vi.fn(async () => {}),
    close: vi.fn(), ended: new Promise(() => {}),
    sheets: {
      list: sheets,
      layout: vi.fn(async (sheetId: string) => wire(sheetId)),
      tiles: vi.fn((_req: unknown, _onTile: unknown, signal?: AbortSignal) => new Promise(resolve => signal?.addEventListener('abort', () => resolve({ refused: [], cancelled: true }), { once: true }))),
    },
  }
}

describe('stream toolbar', { timeout: 30_000 }, () => {
  it('stream mode: Reset sizes appears only with streamText; remoteChrome toolbar still renders', async () => {
    const v = render(<RemoteDocView document={tilesDoc() as unknown as RemoteOfficeDoc} />)
    await v.findByRole('grid', {}, { timeout: 20_000 })
    const toolbar = v.container.querySelector('[data-officeview-ui="sheet-toolbar"]') as HTMLElement
    // The remote print UI (RemotePrint's inline bar) renders inside the toolbar.
    const print = toolbar.querySelector('[data-ov-print-button]')
    expect(print?.textContent).toBe('Print')
    // A 4a stream (no streamText): the ⋯ menu holds the address space but no Reset sizes.
    fireEvent.click(v.getByRole('button', { name: 'More sheet actions' }))
    expect(v.getByRole('menuitemradio', { name: 'Displayed cell' })).toBeTruthy()
    expect(v.queryByRole('menuitem', { name: 'Reset sizes' })).toBeNull()
    expect(v.queryByRole('button', { name: 'Reset sizes' })).toBeNull()
  })
})
