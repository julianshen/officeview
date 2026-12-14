/**
 * The interactive sheet viewer's controller link (Stage 2a Task 2): the handle's controller() for an
 * interactive or worker-backed sheet, and the SheetBridge InteractiveSheetDoc publishes for it.
 */
import { afterEach, describe, expect, test, vi } from 'vitest'
import { act, cleanup, render, waitFor } from '@testing-library/react'
import { createRef, StrictMode, type RefObject } from 'react'
import { OfficeDoc } from '../src/components/OfficeDoc'
import { OfficeFile } from '../src/components/OfficeFile'
import type { OfficeViewerHandle } from '../src/components/present'
import type { SheetBridge } from '../src/components/controller/bridge'
import { OfficePackage } from '../src/core/zip'
import { parseXlsx } from '../src/xlsx/parse'
import { buildXlsx } from '../src/testdata/ooxml-builders'
import { ViewerKernel } from '../src/worker/viewerKernel'
import type { WorkerCommand, WorkerReply } from '../src/xlsx/view/contracts'
import type { RemoteOfficeDoc } from '../src/stream/remote/remote-doc'
import { xlsxBytes } from './helpers/xlsx-package'
import { FIRST_PAINT_TEST, FIRST_PAINT_WAIT } from './helpers/viewer-timing'

// The bridge ref the handle hands the sheet controller, so the tests can drive the bridge itself.
const cap = vi.hoisted(() => ({ ref: null as RefObject<SheetBridge | null> | null }))
vi.mock('../src/components/controller/sheet', async (original) => {
  const m = await original<typeof import('../src/components/controller/sheet')>()
  return { ...m, createSheetController: (ref: RefObject<SheetBridge | null>) => { cap.ref = ref; return m.createSheetController(ref) } }
})
// Admission's object path allows one row, so the worker fixture is 'paged' (as in xlsx-viewer-paged-viewer).
vi.mock('../src/xlsx/storage/importSession', async (original) => {
  const actual = await original<typeof import('../src/xlsx/storage/importSession')>()
  return { ...actual, importLimitsFor: (profile: 'D' | 'M', overrides?: Parameters<typeof actual.importLimitsFor>[1]) => actual.importLimitsFor(profile, { ...overrides, object: { ...overrides?.object, rows: 1 } }) }
})

afterEach(() => { cleanup(); cap.ref = null })

/**
 * "Data": A1 "Name" B1 "Amount", A2 "Rent" B2 1234.5 (shown "1,234.50"), A3 "Hidden" B3 7 on a hidden row,
 * C2 "x" and D2 "secret" (D a hidden column), C4 "hello"; "Notes": A1 "note".
 */
async function sheetsBook(notes = 'note') {
  const book = await parseXlsx(await OfficePackage.load(await buildXlsx([
    {
      name: 'Data',
      cols: '<col min="4" max="4" width="9" hidden="1"/>',
      rows: [
        { r: 1, cells: [{ ref: 'A1', v: 0, t: 's' }, { ref: 'B1', v: 1, t: 's' }] },
        { r: 2, cells: [{ ref: 'A2', v: 2, t: 's' }, { ref: 'B2', v: 1234.5, style: 2 }, { ref: 'C2', v: 5, t: 's' }, { ref: 'D2', v: 6, t: 's' }] },
        { r: 3, cells: [{ ref: 'A3', v: 3, t: 's' }, { ref: 'B3', v: 7 }] },
        { r: 4, cells: [{ ref: 'C4', v: 4, t: 's' }] },
      ],
    },
    { name: 'Notes', rows: [{ r: 1, cells: [{ ref: 'A1', v: 7, t: 's' }] }] },
  ], ['Name', 'Amount', 'Rent', 'Hidden', 'hello', 'x', 'secret', notes])))
  const data = book.sheets[0]
  data.rows.find((r) => r.index === 2)!.hidden = true
  const amount = data.rows.find((r) => r.index === 1)!.cells.find((c) => c.ref === 'B2')!
  amount.style = { ...amount.style!, numFmtId: 4 }
  return book
}

const outcome = (p: Promise<unknown>) => p.then(() => null, (e: unknown) => e)
const bridge = () => { const b = cap.ref?.current; if (!b) throw new Error('no bridge published'); return b }
const read = (b: SheetBridge, id: string, rect: { top: number; left: number; bottom: number; right: number }, max = 5000) => b.readCells(id, rect, max, new AbortController().signal)

async function mountBook(props: Record<string, unknown> = {}, wrap = false) {
  const ref = createRef<OfficeViewerHandle>()
  const book = await sheetsBook()
  const el = <OfficeDoc ref={ref} document={book} interactiveSheets {...props} />
  const ui = render(wrap ? <StrictMode>{el}</StrictMode> : el)
  await waitFor(() => expect(ui.getAllByRole('gridcell').length).toBeGreaterThan(0), FIRST_PAINT_WAIT)
  const c = await ref.current!.controller()
  return { ui, ref, c, book }
}

describe('controller() on an interactive sheet', () => {
  test('controller() asked for before the viewer chunk publishes resolves, and outline waits for the bridge', FIRST_PAINT_TEST, async () => {
    const ref = createRef<OfficeViewerHandle>()
    render(<OfficeDoc ref={ref} document={await sheetsBook()} interactiveSheets />)
    const c = await ref.current!.controller()
    // First test in the file: the lazy viewer chunk has not published yet, so outline waits on the hub.
    expect(cap.ref!.current).toBeNull()
    expect(await c.outline()).toMatchObject({ kind: 'sheets', sheets: ['Data', 'Notes'] })
  })

  test('resolves one controller; outline lists the sheets and where() names the active one', FIRST_PAINT_TEST, async () => {
    const { ref, c } = await mountBook()
    expect(await ref.current!.controller()).toBe(c)
    expect(await c.outline()).toEqual({ kind: 'sheets', count: 2, sheets: ['Data', 'Notes'], copyAllowed: true })
    expect(c.where()).toMatchObject({ kind: 'sheets', page: 0, count: 2, presenting: false, sheet: 'Data' })
  })

  test('copy protection keeps the sheet names', FIRST_PAINT_TEST, async () => {
    const { c } = await mountBook({ allowCopy: false })
    expect(await c.outline()).toEqual({ kind: 'sheets', count: 2, sheets: ['Data', 'Notes'], copyAllowed: false })
    expect(bridge().copyAllowed()).toBe(false)
  })

  test('StrictMode remount keeps the bridge', FIRST_PAINT_TEST, async () => {
    const { c } = await mountBook({}, true)
    expect(bridge()).toBeTruthy()
    expect(await c.outline()).toMatchObject({ sheets: ['Data', 'Notes'] })
    expect(c.where()).toMatchObject({ sheet: 'Data' })
  })

  test('a document swap publishes a new epoch to the same listeners; unmount clears the bridge and tells them', FIRST_PAINT_TEST, async () => {
    const { ui, ref, c } = await mountBook()
    const first = bridge().epoch
    // What each notification sees: the old viewer's unmount must not clear the new viewer's bridge.
    const seen: Array<SheetBridge | null> = []
    const heard = vi.fn(() => { seen.push(cap.ref!.current) })
    bridge().subscribe(heard)
    const next = await sheetsBook('swapped')
    next.sheets[0].name = 'Fresh'
    ui.rerender(<OfficeDoc ref={ref} document={next} interactiveSheets />)
    await waitFor(() => expect(bridge().epoch).toBeGreaterThan(first))
    expect(heard).toHaveBeenCalled()
    expect(seen).not.toContain(null)
    expect(await ref.current!.controller()).toBe(c)
    expect(c.where()).toMatchObject({ sheet: 'Fresh' })
    heard.mockClear()
    ui.unmount()
    expect(cap.ref!.current).toBeNull()
    expect(heard).toHaveBeenCalled()
    expect(await c.outline()).toMatchObject({ error: 'document-changed' })
  })
})

describe('the sheet bridge', () => {
  test('readCells: displayed text of visible non-empty cells, row-major, bounded', FIRST_PAINT_TEST, async () => {
    await mountBook()
    const b = bridge()
    const [data, notes] = b.sheets()
    expect(b.sheets().map((s) => s.name)).toEqual(['Data', 'Notes'])
    expect(await read(b, data.id, { top: 0, left: 0, bottom: 3, right: 3 })).toEqual({
      truncated: false,
      cells: [
        { row: 0, col: 0, text: 'Name' }, { row: 0, col: 1, text: 'Amount' },
        { row: 1, col: 0, text: 'Rent' }, { row: 1, col: 1, text: '1,234.50' }, { row: 1, col: 2, text: 'x' },
        { row: 3, col: 2, text: 'hello' },
      ],
    })
    expect(await read(b, data.id, { top: 0, left: 0, bottom: 3, right: 3 }, 2)).toEqual({ truncated: true, cells: [{ row: 0, col: 0, text: 'Name' }, { row: 0, col: 1, text: 'Amount' }] })
    expect(await read(b, data.id, { top: 0, left: 0, bottom: 3, right: 3 }, 6)).toMatchObject({ truncated: false })
    // A read of another sheet never moves the view.
    expect(await read(b, notes.id, { top: 0, left: 0, bottom: 0, right: 0 })).toEqual({ truncated: false, cells: [{ row: 0, col: 0, text: 'note' }] })
    expect(bridge().activeSheet()).toBe(data.id)
  })

  test('readCells rejects once its signal is aborted', FIRST_PAINT_TEST, async () => {
    await mountBook()
    const b = bridge(), abort = new AbortController()
    abort.abort()
    expect(await outcome(b.readCells(b.sheets()[0].id, { top: 0, left: 0, bottom: 3, right: 3 }, 10, abort.signal))).toBeTruthy()
  })

  test('activate switches the sheet as a tab click does', FIRST_PAINT_TEST, async () => {
    const { ui, c } = await mountBook()
    const notes = bridge().sheets()[1]
    act(() => bridge().activate(notes.id))
    await waitFor(() => expect(bridge().activeSheet()).toBe(notes.id))
    expect(c.where()).toMatchObject({ page: 1, sheet: 'Notes' })
    expect(ui.getByRole('tab', { name: 'Notes' }).getAttribute('aria-selected')).toBe('true')
  })

  test('reveal brings a far cell into view and selects it; a hidden target selects nothing', FIRST_PAINT_TEST, async () => {
    const { c } = await mountBook()
    const data = bridge().sheets()[0].id
    expect(bridge().cellInView(data, 0, 0)).toBe(true)
    expect(bridge().cellInView(data, 499, 40)).toBe(false)
    act(() => bridge().reveal(data, 499, 40))
    await waitFor(() => expect(bridge().cellInView(data, 499, 40)).toBe(true))
    expect(bridge().activeCell()).toEqual({ row: 499, col: 40 })
    expect(c.where()).toMatchObject({ cell: 'AO500' })
    act(() => bridge().reveal(data, 2, 0))
    expect(bridge().activeCell()).toEqual({ row: 499, col: 40 })
    // Another sheet than the active one: nothing moves.
    act(() => bridge().reveal(bridge().sheets()[1].id, 0, 0))
    expect(bridge().activeCell()).toEqual({ row: 499, col: 40 })
    expect(bridge().cellInView(bridge().sheets()[1].id, 0, 0)).toBe(false)
  })
})

/** A port with dedicated-worker semantics over a real kernel (as in xlsx-viewer-paged-viewer). */
function workerPort() {
  const kernel = new ViewerKernel({ parse: async (bytes: Uint8Array) => parseXlsx(await OfficePackage.load(bytes)) }, { yield: async () => {} })
  const listeners = new Set<(event: MessageEvent) => void>()
  const posted: WorkerCommand[] = []
  return {
    posted,
    postMessage(message: unknown, transfer: Transferable[]) {
      const open = message as { kind: string; source?: { kind: string; blob?: Blob } }
      const blob = open.kind === 'open' && open.source?.kind === 'blob' ? open.source.blob : undefined
      const command = structuredClone(blob ? { ...open, source: { kind: 'blob' } } : message, { transfer: transfer as ArrayBuffer[] }) as WorkerCommand
      if (blob && command.kind === 'open') command.source = { kind: 'blob', blob }
      posted.push(command)
      void kernel.handle(command, (out: WorkerReply, replyTransfer) => {
        const data = structuredClone(out, { transfer: replyTransfer })
        for (const listener of [...listeners]) listener({ data } as MessageEvent)
      })
    },
    addEventListener(type: string, listener: (event: MessageEvent) => void) { if (type === 'message') listeners.add(listener) },
    removeEventListener(type: string, listener: (event: MessageEvent) => void) { if (type === 'message') listeners.delete(listener) },
    terminate: vi.fn(),
  }
}
// A1 "alpha" B1 3 (shown "3.00"), A2 "beta" B2 1 on a hidden row, A3 "gamma" B3 2.
const PAGED = '<row r="1"><c r="A1" t="inlineStr"><is><t>alpha</t></is></c><c r="B1" s="1"><v>3</v></c></row>'
  + '<row r="2" hidden="1"><c r="A2" t="inlineStr"><is><t>beta</t></is></c><c r="B2"><v>1</v></c></row>'
  + '<row r="3"><c r="A3" t="inlineStr"><is><t>gamma</t></is></c><c r="B3"><v>2</v></c></row>'
const PAGED_STYLES = '<cellXfs count="2"><xf numFmtId="0"/><xf numFmtId="2" applyNumberFormat="1"/></cellXfs>'

describe('a worker-backed sheet', () => {
  test('controller() resolves; outline, where and readCells go through the worker', FIRST_PAINT_TEST, async () => {
    const ref = createRef<OfficeViewerHandle>()
    const data = new Blob([xlsxBytes({ sheetData: PAGED, styles: PAGED_STYLES }) as BlobPart])
    const port = workerPort()
    const ui = render(<OfficeFile ref={ref} data={data} interactiveSheets viewerWorker={() => port} />)
    await waitFor(() => expect(ui.getByRole('gridcell', { name: /alpha/ })).toBeTruthy(), FIRST_PAINT_WAIT)
    const c = await ref.current!.controller()
    expect(await c.outline()).toEqual({ kind: 'sheets', count: 1, sheets: ['S'], copyAllowed: true })
    expect(c.where()).toMatchObject({ kind: 'sheets', page: 0, sheet: 'S' })
    const b = bridge()
    expect(await read(b, b.sheets()[0].id, { top: 0, left: 0, bottom: 2, right: 1 })).toEqual({
      truncated: false,
      cells: [{ row: 0, col: 0, text: 'alpha' }, { row: 0, col: 1, text: '3.00' }, { row: 2, col: 0, text: 'gamma' }, { row: 2, col: 1, text: '2' }],
    })
    expect(await read(b, b.sheets()[0].id, { top: 0, left: 0, bottom: 2, right: 1 }, 3)).toMatchObject({ truncated: true })
  })
})

describe('a worker-backed workbook with two sheets', () => {
  test('readCells of the sheet that is not shown reads it through the worker and moves nothing', FIRST_PAINT_TEST, async () => {
    const ref = createRef<OfficeViewerHandle>()
    const bytes = await buildXlsx([
      { name: 'Main', rows: [{ r: 1, cells: [{ ref: 'A1', v: 0, t: 's' }] }, { r: 2, cells: [{ ref: 'A2', v: 1, t: 's' }] }] },
      { name: 'Side', rows: [{ r: 1, cells: [{ ref: 'A1', v: 2, t: 's' }, { ref: 'B1', v: 1234.5, style: 2 }] }, { r: 2, cells: [{ ref: 'A2', v: 3, t: 's' }] }] },
    ], ['first', 'second', 'side', 'more'])
    const port = workerPort()
    const ui = render(<OfficeFile ref={ref} data={new Blob([bytes as BlobPart])} interactiveSheets viewerWorker={() => port} />)
    await waitFor(() => expect(ui.getByRole('gridcell', { name: /first/ })).toBeTruthy(), FIRST_PAINT_WAIT)
    const c = await ref.current!.controller()
    expect(await c.outline()).toMatchObject({ sheets: ['Main', 'Side'] })
    const b = bridge()
    const [main, side] = b.sheets()
    expect(port.posted.some((x) => x.kind === 'open')).toBe(true)
    const before = port.posted.length
    const got = await read(b, side.id, { top: 0, left: 0, bottom: 1, right: 1 })
    expect(port.posted.length).toBeGreaterThan(before)
    expect(got.truncated).toBe(false)
    expect(got.cells.map((x) => [x.row, x.col])).toEqual([[0, 0], [0, 1], [1, 0]])
    expect(got.cells[0].text).toBe('side')
    expect(got.cells[2].text).toBe('more')
    expect(bridge().activeSheet()).toBe(main.id)
  })
})

describe('controller() on a streamed document', () => {
  test('rejects with a not-supported ViewerError', async () => {
    const remote = {
      kind: 'remote',
      manifest: { name: 'deck.pptx', kind: 'pptx', units: { count: 1, list: [{ w: 100, h: 50 }] }, can: { search: false, copy: false, print: false, textA11y: false, present: false, notes: false, links: false }, caps: { copy: null, a11y: 'off', print: { maxPages: null, maxSessionPages: null } }, recorder: { scalesBuckets: [1] }, notices: [] },
      units: async () => [{ widthPx: 100, heightPx: 50 }],
      paint: async () => {},
      close: () => {},
      ended: new Promise(() => {}),
    } as unknown as RemoteOfficeDoc
    const ref = createRef<OfficeViewerHandle>()
    render(<OfficeDoc ref={ref} document={remote} />)
    const e = await outcome(ref.current!.controller())
    expect(e).toMatchObject({ error: 'not-supported' })
    expect(typeof (e as { message: unknown }).message).toBe('string')
  })
})
