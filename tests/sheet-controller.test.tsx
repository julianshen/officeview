/**
 * The interactive sheet viewer's controller link (Stage 2a Task 2): the handle's controller() for an
 * interactive or worker-backed sheet, and the SheetBridge InteractiveSheetDoc publishes for it.
 */
import { afterEach, describe, expect, test, vi } from 'vitest'
import { act, cleanup, fireEvent, render, waitFor } from '@testing-library/react'
import { createRef, StrictMode, useLayoutEffect, useState, type RefObject } from 'react'
import { OfficeDoc } from '../src/components/OfficeDoc'
import { OfficeFile } from '../src/components/OfficeFile'
import type { OfficeViewerHandle } from '../src/components/present'
import type { SheetBridge, SheetHost } from '../src/components/controller/bridge'
import { createSheetController } from '../src/components/controller/sheet'
import { hubOf } from '../src/components/controller/sheetHub'
import { CELLS_MAX } from '../src/components/controller/cells'
import type { ViewerEvent } from '../src/components/controller/types'
import { OfficePackage } from '../src/core/zip'
import { parseXlsx } from '../src/xlsx/parse'
import type { XlsxDocument } from '../src/xlsx/types'
import { buildXlsx } from '../src/testdata/ooxml-builders'
import { ViewerKernel } from '../src/worker/viewerKernel'
import type { WorkerCommand, WorkerReply } from '../src/xlsx/view/contracts'
import type { RemoteOfficeDoc } from '../src/stream/remote/remote-doc'
import { colName, repeat, valueCells, xlsxBytes } from './helpers/xlsx-package'
import * as cfText from '../src/xlsx/cf/text'
import * as overlay from '../src/components/xlsx/selectionOverlay'
import { FIRST_PAINT_TEST, FIRST_PAINT_WAIT } from './helpers/viewer-timing'
import { readFileSync } from 'node:fs'
import { resolve } from 'node:path'
import JSZip from 'jszip'
import { cellDisplayText } from '../src/xlsx/render'
import { ensureTableStyleEngine } from '../src/xlsx/tableStyleLoader'

// The bridge ref the handle hands the sheet controller, so the tests can drive the bridge itself.
const cap = vi.hoisted(() => ({ ref: null as RefObject<SheetBridge | null> | null, host: null as SheetHost | null, splitScan: false, pivotGate: null as Promise<void> | null, pivotWaits: 0 }))
// With pivotGate set, a pivot engine load waits for it (a resident sheet's table and pivot layer build in flight).
vi.mock('../src/xlsx/pivotLoader', async (original) => {
  const m = await original<typeof import('../src/xlsx/pivotLoader')>()
  return { ...m, ensurePivotEngine: (sheets: Parameters<typeof m.ensurePivotEngine>[0]) => {
    if (!cap.pivotGate) return m.ensurePivotEngine(sheets)
    cap.pivotWaits++
    return cap.pivotGate.then(() => m.ensurePivotEngine(sheets))
  } }
})
vi.mock('../src/components/controller/sheet', async (original) => {
  const m = await original<typeof import('../src/components/controller/sheet')>()
  return { ...m, createSheetController: (ref: RefObject<SheetBridge | null>, host: SheetHost) => { cap.ref = ref; cap.host = host; return m.createSheetController(ref, host) } }
})
// Admission's object path allows one row, so the worker fixture is 'paged' (as in xlsx-viewer-paged-viewer).
vi.mock('../src/xlsx/storage/importSession', async (original) => {
  const actual = await original<typeof import('../src/xlsx/storage/importSession')>()
  return { ...actual, importLimitsFor: (profile: 'D' | 'M', overrides?: Parameters<typeof actual.importLimitsFor>[1]) => actual.importLimitsFor(profile, { ...overrides, object: { ...overrides?.object, rows: 1 } }) }
})

// With splitScan, a store ends its first iteration halfway with a continuation cursor (allowed by contracts §4.1).
vi.mock('../src/xlsx/view/unavailableFormulas', async (original) => {
  const m = await original<typeof import('../src/xlsx/view/unavailableFormulas')>()
  return {
    ...m,
    withUnavailableFormulas: (store: Parameters<typeof m.withUnavailableFormulas>[0]) => {
      const marked = m.withUnavailableFormulas(store)
      return Object.assign(Object.create(marked) as typeof marked, {
        scanPopulated(request: Parameters<typeof marked.scanPopulated>[0], options: Parameters<typeof marked.scanPopulated>[1]) {
          if (!cap.splitScan) return marked.scanPopulated(request, options)
          return (async function* () {
            const pages = []
            for await (const page of marked.scanPopulated({ range: request.range, limit: request.limit }, options)) pages.push(page)
            const items = pages.flatMap((p) => p.items), half = Math.ceil(items.length / 2), last = pages[pages.length - 1]
            if (request.cursor === undefined) yield { ...last, items: items.slice(0, half), nextCursor: 'rest' }
            else if (request.cursor === 'rest') yield { ...last, items: items.slice(half) }
          })()
        },
      })
    },
  }
})

afterEach(() => { cleanup(); cap.ref = null; cap.host = null; cap.splitScan = false; cap.pivotGate = null; cap.pivotWaits = 0; vi.restoreAllMocks() })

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
  test('outline asked for before the viewer publishes its bridge waits for it', async () => {
    const ref = createRef<SheetBridge>() as RefObject<SheetBridge | null>
    const c = createSheetController(ref, { n: 0, up: true })
    const pending = c.outline()
    ;(ref as { current: SheetBridge | null }).current = stub(ref, 1)
    hubOf(ref).notify()
    expect(await pending).toMatchObject({ kind: 'sheets', sheets: ['One', 'Two'] })
  })

  test('a call waiting for the first bridge does not act on a viewer the host replaced meanwhile, even with the same document', async () => {
    const ref = createRef<SheetBridge>() as { current: SheetBridge | null }
    const host: SheetHost = { n: 0, up: true }
    const c = createSheetController(ref, host)
    const searching = c.search('apple')
    const outlining = c.outline()
    // The host committed B, then A again, before A's first viewer published: the viewer that publishes is a new one.
    const leave = () => { host.n++; host.on?.() }
    act(() => { leave(); leave() })
    const replacement = stub(ref, 1, { setQuery: vi.fn() })
    act(() => { ref.current = replacement; hubOf(ref).notify() })
    expect(await searching).toMatchObject({ error: 'document-changed' })
    expect(await outlining).toMatchObject({ error: 'document-changed' })
    expect(replacement.setQuery).not.toHaveBeenCalled()
    // A call made after the swap belongs to the viewer now shown.
    expect(await c.outline()).toMatchObject({ sheets: ['One', 'Two'] })
  })

  test('after the viewer left and the sheet path returned, a call waits for the new viewer to publish', async () => {
    const ref = createRef<SheetBridge>() as { current: SheetBridge | null }
    const host: SheetHost = { n: 0, up: true }
    ref.current = stub(ref, 1)
    const c = createSheetController(ref, host)
    expect(await c.outline()).toMatchObject({ sheets: ['One', 'Two'] })
    // A call in flight when the viewer leaves (the paged viewer instead) answers document-changed, as does one while it is gone.
    const inFlight = c.outline()
    act(() => { ref.current = null; host.up = false; host.n++; host.on?.(); hubOf(ref).notify() })
    expect(await inFlight).toMatchObject({ error: 'document-changed' })
    expect(await c.outline()).toMatchObject({ error: 'document-changed' })
    // The sheet path returns; its viewer has not published yet (the chunk or the worker still loading).
    act(() => { host.up = true; host.n++; host.on?.() })
    const pending = c.outline()
    act(() => { ref.current = stub(ref, 2); hubOf(ref).notify() })
    expect(await pending).toMatchObject({ kind: 'sheets', sheets: ['One', 'Two'] })
  })

  test('a call waiting for the first bridge hears the viewer leave before it ever published: document-changed at once', async () => {
    const ref = createRef<SheetBridge>() as { current: SheetBridge | null }
    const host: SheetHost = { n: 0, up: true }
    const c = createSheetController(ref, host)
    const at = Date.now()
    const pending = c.outline()
    act(() => { host.n++; host.on?.() })
    expect(await pending).toMatchObject({ error: 'document-changed' })
    expect(Date.now() - at).toBeLessThan(1000)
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

  test('a call on the reused controller right after the sheet path returns waits for the new viewer', FIRST_PAINT_TEST, async () => {
    const { ui, ref, c, book } = await mountBook()
    ui.rerender(<OfficeDoc ref={ref} document={book} />)
    expect(await c.outline()).toMatchObject({ error: 'document-changed' })
    ui.rerender(<OfficeDoc ref={ref} document={book} interactiveSheets />)
    expect(await ref.current!.controller()).toBe(c)
    expect(await c.outline()).toMatchObject({ kind: 'sheets', sheets: ['Data', 'Notes'] })
  })

  test('a call made inside the document event of a workbook swap answers the new workbook', FIRST_PAINT_TEST, async () => {
    const { ui, ref, c } = await mountBook()
    let got: Promise<unknown> | undefined
    c.on((e) => { if (e.type === 'document' && !got) got = c.outline() })
    const next = await sheetsBook('swapped')
    next.sheets[0].name = 'Fresh'
    ui.rerender(<OfficeDoc ref={ref} document={next} interactiveSheets />)
    expect(got).toBeDefined()
    expect(await got).toMatchObject({ kind: 'sheets', sheets: ['Fresh', 'Notes'] })
  })

  test('a switch to the paged viewer moves the host\'s viewer generation', FIRST_PAINT_TEST, async () => {
    const { ui, ref, book } = await mountBook()
    const generation = cap.host!.n
    ui.rerender(<OfficeDoc ref={ref} document={book} />)
    expect(cap.host!.n).toBe(generation + 1)
  })

  test('a document swap publishes a new epoch to the same listeners; unmount clears the bridge and tells them', FIRST_PAINT_TEST, async () => {
    const { ui, ref, c } = await mountBook()
    const first = bridge().epoch
    // The host's committed viewer generation, which a waiting call binds to, moves with each document.
    const generation = cap.host!.n
    // What each notification sees: the old viewer's unmount must not clear the new viewer's bridge.
    const seen: Array<SheetBridge | null> = []
    const heard = vi.fn(() => { seen.push(cap.ref!.current) })
    bridge().subscribe(heard)
    const next = await sheetsBook('swapped')
    next.sheets[0].name = 'Fresh'
    ui.rerender(<OfficeDoc ref={ref} document={next} interactiveSheets />)
    await waitFor(() => expect(bridge().epoch).toBeGreaterThan(first))
    expect(cap.host!.n).toBe(generation + 1)
    expect(heard).toHaveBeenCalled()
    expect(seen).not.toContain(null)
    expect(await ref.current!.controller()).toBe(c)
    expect(c.where()).toMatchObject({ sheet: 'Fresh' })
    heard.mockClear()
    ui.unmount()
    expect(cap.host!.n).toBe(generation + 2)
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

  test('setQuery compares with the query last asked for; the query revision counts every edit, a retype of the same text included', FIRST_PAINT_TEST, async () => {
    const { ui } = await mountBook()
    // A query asked for and cleared in one batch, before it commits, ends empty: the clear is not skipped as redundant.
    act(() => { const b = bridge(); b.setQuery('apple'); b.setQuery('') })
    expect(bridge().query()).toBe('')
    const rev = bridge().queryRev()
    fireEvent.change(findBox(ui), { target: { value: 'Rent' } })
    fireEvent.change(findBox(ui), { target: { value: 'Re' } })
    fireEvent.change(findBox(ui), { target: { value: 'Rent' } })
    expect(bridge().query()).toBe('Rent')
    expect(bridge().queryRev()).toBe(rev + 3)
    // Asking for the query already asked for is no edit.
    act(() => { bridge().setQuery('Rent') })
    expect(bridge().queryRev()).toBe(rev + 3)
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
    // Until its structure loads, the sheet's layout cannot say whether table or pivot styles apply: the read waits.
    await waitFor(() => expect(bridge().stylesReady(side.id)).toBe(true))
    const before = port.posted.length
    const got = await read(bridge(), side.id, { top: 0, left: 0, bottom: 1, right: 1 })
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

/** A hand-made bridge for the controller's own races: sheets "One" (s1, active) and "Two" (s2). */
function stub(ref: RefObject<SheetBridge | null>, epoch: number, over: Partial<SheetBridge> = {}): SheetBridge {
  return {
    epoch,
    sheets: () => [{ id: 's1', name: 'One' }, { id: 's2', name: 'Two' }],
    activeSheet: () => 's1', activate: vi.fn(), activeCell: () => undefined, copyAllowed: () => true,
    readCells: async () => ({ cells: [{ row: 0, col: 0, text: 'a' }], truncated: false }),
    reveal: vi.fn(), cellInView: () => true,
    stylesReady: () => true, query: () => '', queryRev: () => 0, setQuery: vi.fn(), searchSettled: () => true, searchError: () => undefined,
    hits: () => [], totalKnown: () => 0, complete: () => true, activeHit: () => -1, setActiveHit: vi.fn(),
    subscribe: hubOf(ref).subscribe,
    ...over,
  }
}
function stubbed(over: Partial<SheetBridge> = {}) {
  const ref = createRef<SheetBridge>() as { current: SheetBridge | null }
  ref.current = stub(ref, 1, over)
  const publish = (b: SheetBridge | null) => { act(() => { ref.current = b; hubOf(ref).notify() }) }
  const host: SheetHost = { n: 0, up: true }
  return { ref, host, c: createSheetController(ref, host), publish }
}
function deferred<T>() {
  let resolve!: (v: T) => void, reject!: (e: unknown) => void
  const promise = new Promise<T>((a, b) => { resolve = a; reject = b })
  return { promise, resolve, reject }
}

describe('sheet controller races (stub bridge)', () => {
  test('a document swap during a read resolves document-changed, aborts the read and touches nothing in the new document', async () => {
    let signal: AbortSignal | undefined
    const { ref, c, publish } = stubbed({ readCells: (_id, _rect, _max, s) => { signal = s; return new Promise(() => {}) } })
    const pending = c.cells('One', 'A1', { reveal: true })
    await waitFor(() => expect(signal).toBeDefined())
    const fresh = stub(ref, 2, { activate: vi.fn(), reveal: vi.fn() })
    publish(fresh)
    expect(await pending).toMatchObject({ error: 'document-changed' })
    expect(signal!.aborted).toBe(true)
    expect(fresh.activate).not.toHaveBeenCalled()
    expect(fresh.reveal).not.toHaveBeenCalled()
  })

  test('an unmount during a read resolves document-changed', async () => {
    const { c, publish } = stubbed({ readCells: () => new Promise(() => {}) })
    const pending = c.cells(0, 'A1')
    await Promise.resolve()
    publish(null)
    expect(await pending).toMatchObject({ error: 'document-changed' })
  })

  test('copy turned off during a read: text-unavailable, no text', async () => {
    const read = deferred<Awaited<ReturnType<SheetBridge['readCells']>>>()
    const { ref, c, publish } = stubbed({ readCells: () => read.promise })
    const pending = c.cells(0, 'A1')
    await Promise.resolve()
    publish(stub(ref, 1, { copyAllowed: () => false }))
    read.resolve({ cells: [{ row: 0, col: 0, text: 'secret' }], truncated: false })
    const got = await pending
    expect(got).toMatchObject({ error: 'text-unavailable' })
    expect(JSON.stringify(got)).not.toContain('secret')
  })

  test('a document replaced before a call resumes: document-changed, nothing read from the old one', async () => {
    const { ref, c, publish } = stubbed()
    const outlining = c.outline()
    const reading = c.cells(0, 'A1')
    const going = c.goTo({ sheet: 'Two' })
    publish(stub(ref, 2, { sheets: () => [{ id: 'x', name: 'Other' }], activate: vi.fn() }))
    expect(await outlining).toMatchObject({ error: 'document-changed' })
    expect(await reading).toMatchObject({ error: 'document-changed' })
    expect(await going).toMatchObject({ error: 'document-changed' })
    expect(ref.current!.activate).not.toHaveBeenCalled()
  })

  test('copy turned off as a reveal ends: text-unavailable, no text', async () => {
    const { ref, c, publish } = stubbed({ cellInView: () => false, readCells: async () => ({ cells: [{ row: 0, col: 0, text: 'secret' }], truncated: false }) })
    const pending = c.cells(0, 'A1', { reveal: true })
    await waitFor(() => expect(ref.current!.reveal).toHaveBeenCalled())
    // The cell comes into view; a commit that turns copying off lands after the reveal's last check, before the call resumes.
    let checks = 0
    const off = stub(ref, 1, { copyAllowed: () => false })
    publish(stub(ref, 1, { cellInView: () => { if (++checks === 2) queueMicrotask(() => publish(off)); return true } }))
    const got = await pending
    expect(got).toMatchObject({ error: 'text-unavailable' })
    expect(JSON.stringify(got)).not.toContain('secret')
  })

  test('a sheet whose table and pivot styles do not load in time: not-ready, nothing read', async () => {
    vi.useFakeTimers()
    try {
      const readCells = vi.fn(async () => ({ cells: [], truncated: false }))
      const { c } = stubbed({ stylesReady: () => false, readCells })
      const pending = c.cells(0, 'A1')
      await vi.advanceTimersByTimeAsync(20_000)
      expect(await pending).toMatchObject({ error: 'not-ready', message: expect.stringContaining('styles') })
      expect(readCells).not.toHaveBeenCalled()
    } finally { vi.useRealTimers() }
  })

  test('copy turned off while a read waits, then the read fails: text-unavailable, not not-ready', async () => {
    const read = deferred<Awaited<ReturnType<SheetBridge['readCells']>>>()
    const { ref, c, publish } = stubbed({ readCells: () => read.promise })
    const pending = c.cells(0, 'A1')
    await waitFor(() => expect(ref.current).toBeTruthy())
    await Promise.resolve()
    publish(stub(ref, 1, { copyAllowed: () => false }))
    read.reject(new Error('the table and pivot styles of the sheet are still loading'))
    expect(await pending).toMatchObject({ error: 'text-unavailable' })
  })

  test('a failed read resolves not-ready, never throws', async () => {
    const { c } = stubbed({ readCells: async () => { throw new Error('the sheet is still loading') } })
    expect(await c.cells(0, 'A1')).toMatchObject({ error: 'not-ready', message: expect.stringContaining('still loading') })
  })

  test('where() names no sheet when the active sheet is unknown', () => {
    const { c } = stubbed({ activeSheet: () => 'gone' })
    const at = c.where()
    expect(at.sheet).toBeUndefined()
    expect(at.count).toBe(2)
  })

  test('input errors: unknown sheet, bad range, slide target', async () => {
    const { c } = stubbed()
    expect(await c.cells('Nope', 'A1')).toMatchObject({ error: 'no-such-sheet' })
    expect(await c.cells(2, 'A1')).toMatchObject({ error: 'no-such-sheet' })
    expect(await c.cells(0, 'not a range')).toMatchObject({ error: 'bad-range' })
    expect(await c.goTo({ sheet: -1 })).toMatchObject({ error: 'no-such-sheet' })
    expect(await c.goTo({ page: 1.5 })).toMatchObject({ error: 'no-such-sheet' })
    expect(await c.goTo({ slide: 0 })).toMatchObject({ error: 'not-supported' })
  })
})

/**
 * Sheet "S": A1 1.25 and B1 0.5 in format "0.0" under a cellIs>1 rule whose DXF is "0.00" (A1 shows "1.25", B1 "0.5"),
 * C1 "alpha"; row 2 hidden (A2 "secret"); A3 "gamma".
 */
const CF_BYTES = () => xlsxBytes({
  sheetData: '<row r="1"><c r="A1" s="1"><v>1.25</v></c><c r="B1" s="1"><v>0.5</v></c><c r="C1" t="inlineStr"><is><t>alpha</t></is></c></row>'
    + '<row r="2" hidden="1"><c r="A2" t="inlineStr"><is><t>secret</t></is></c></row>'
    + '<row r="3"><c r="A3" t="inlineStr"><is><t>gamma</t></is></c></row>',
  styles: '<numFmts count="1"><numFmt numFmtId="164" formatCode="0.0"/></numFmts><cellXfs count="2"><xf numFmtId="0"/><xf numFmtId="164" applyNumberFormat="1"/></cellXfs><dxfs count="1"><dxf><numFmt numFmtId="164" formatCode="0.00"/></dxf></dxfs>',
  afterSheetData: '<conditionalFormatting sqref="A1:B1"><cfRule type="cellIs" dxfId="0" priority="1" operator="greaterThan"><formula>1</formula></cfRule></conditionalFormatting>',
})
/**
 * A1 "gamma", B1 `C1*2` with no cached value, C1 3; a second row makes the worker import paged, where saved values
 * are shown and B1 is unavailable. In memory the engine computes B1, so the test clears its value.
 */
const UNCACHED_BYTES = () => xlsxBytes({ sheetData: '<row r="1"><c r="A1" t="inlineStr"><is><t>gamma</t></is></c><c r="B1"><f>C1*2</f></c><c r="C1"><v>3</v></c></row><row r="2"><c r="A2"><v>1</v></c></row>' })
const uncached = (book: XlsxDocument) => {
  const b1 = book.sheets[0].rows[0].cells.find((c) => c.ref === 'B1')!
  b1.value = null
  b1.hasCachedValue = false
}
const WIDE_BYTES = () => xlsxBytes({ sheetData: valueCells(CELLS_MAX + 1) })
/** Row 1: CELLS_MAX - 1 value cells, then two formulas with no cached value; a second row makes the worker import paged. */
const BOUND_BYTES = () => xlsxBytes({ sheetData: `<row r="1">${repeat(CELLS_MAX - 1, (i) => `<c r="${colName(i)}1"><v>1</v></c>`)}<c r="${colName(CELLS_MAX - 1)}1"><f>A1*2</f></c><c r="${colName(CELLS_MAX)}1"><f>A1*3</f></c></row><row r="2"><c r="A2"><v>1</v></c></row>` })
const uncachedAll = (book: XlsxDocument) => {
  for (const row of book.sheets[0].rows) for (const cell of row.cells) if (cell.formula !== undefined) { cell.value = null; cell.hasCachedValue = false }
}

type Mode = 'in-memory' | 'worker-backed'
/** Mounts `bytes` in-memory (OfficeDoc) or worker-backed (OfficeFile over a gated in-process worker). */
async function mountBytes(mode: Mode, bytes: Uint8Array, props: Record<string, unknown> = {}, prep: (book: XlsxDocument) => void = () => {}) {
  const ref = createRef<OfficeViewerHandle>()
  const port = gatedPort()
  // One document per bytes: a rerender with the same bytes changes props only.
  const books = new Map<Uint8Array, XlsxDocument>(), blobs = new Map<Uint8Array, Blob>()
  const parsed = async (b: Uint8Array) => {
    if (!books.has(b)) { const book = await parseXlsx(await OfficePackage.load(b)); prep(book); books.set(b, book) }
    return books.get(b)!
  }
  const blob = (b: Uint8Array) => blobs.get(b) ?? blobs.set(b, new Blob([b as BlobPart])).get(b)!
  const el = async (b: Uint8Array, p: Record<string, unknown>) => mode === 'in-memory'
    ? <OfficeDoc ref={ref} document={await parsed(b)} interactiveSheets {...p} />
    : <OfficeFile ref={ref} data={blob(b)} interactiveSheets viewerWorker={() => port} {...p} />
  const ui = render(await el(bytes, props))
  await waitFor(() => expect(ui.getAllByRole('gridcell').length).toBeGreaterThan(0), FIRST_PAINT_WAIT)
  const c = await ref.current!.controller()
  /** Builds the next element now; the returned function swaps it in synchronously. */
  const rerender = async (b: Uint8Array, p: Record<string, unknown>) => { const next = await el(b, p); return () => ui.rerender(next) }
  return { ui, ref, c, port, rerender }
}
/**
 * workerPort, with `hold()` keeping scan reads (`hold('search')` find pages, `hold('pivotDisplay')` a pivot's display
 * metadata) back until `release()`.
 */
function gatedPort() {
  const port = workerPort()
  const post = port.postMessage.bind(port)
  const held: Array<() => void> = []
  let holding: 'scan' | 'search' | 'pivotDisplay' | undefined
  return Object.assign(port, {
    postMessage(message: unknown, transfer: Transferable[]) {
      const m = message as { kind: string; query?: { op: string } }
      const gated = holding === 'search' ? m.kind === 'search' : !!holding && m.kind === 'read' && m.query?.op === holding
      if (gated) { held.push(() => post(message, transfer)); port.posted.push(message as WorkerCommand); return }
      post(message, transfer)
    },
    hold(what: 'scan' | 'search' | 'pivotDisplay' = 'scan') { holding = what },
    release() { holding = undefined; for (const go of held.splice(0)) go() },
    heldCount: () => held.length,
  })
}

describe.each<Mode>(['in-memory', 'worker-backed'])('sheet controller cells, goTo and events (%s)', (mode) => {
  test('cells: a formula whose value is unavailable is listed, not dropped', FIRST_PAINT_TEST, async () => {
    const { c } = await mountBytes(mode, UNCACHED_BYTES(), {}, uncached)
    expect(await c.cells(0, 'A1:B1')).toEqual({ sheet: 'S', range: 'A1:B1', truncated: false, cells: [{ ref: 'A1', text: 'gamma' }], unavailable: ['B1'] })
  })

  test('cells: displayed text with the CF number format, hidden row skipped', FIRST_PAINT_TEST, async () => {
    const { c } = await mountBytes(mode, CF_BYTES())
    expect(await c.cells('S', 'A1:C3')).toEqual({
      sheet: 'S', range: 'A1:C3', truncated: false,
      cells: [{ ref: 'A1', text: '1.25' }, { ref: 'B1', text: '0.5' }, { ref: 'C1', text: 'alpha' }, { ref: 'A3', text: 'gamma' }],
    })
  })

  test('cells: truncated beyond CELLS_MAX, not at it', FIRST_PAINT_TEST, async () => {
    const { c } = await mountBytes(mode, WIDE_BYTES())
    const over = await c.cells(0, `A1:${colName(CELLS_MAX)}1`)
    expect(over).toMatchObject({ truncated: true })
    expect('cells' in over && over.cells.length).toBe(CELLS_MAX)
    const at = await c.cells(0, `A1:${colName(CELLS_MAX - 1)}1`)
    expect(at).toMatchObject({ truncated: false })
    expect('cells' in at && at.cells.length).toBe(CELLS_MAX)
  })

  test('cells: unavailable formulas count toward CELLS_MAX', FIRST_PAINT_TEST, async () => {
    const { c } = await mountBytes(mode, BOUND_BYTES(), {}, uncachedAll)
    const at = await c.cells(0, `A1:${colName(CELLS_MAX - 1)}1`)
    if ('error' in at) throw new Error(at.message)
    expect(at).toMatchObject({ truncated: false, unavailable: [`${colName(CELLS_MAX - 1)}1`] })
    expect(at.cells).toHaveLength(CELLS_MAX - 1)
    const over = await c.cells(0, `A1:${colName(CELLS_MAX)}1`)
    if ('error' in over) throw new Error(over.message)
    expect(over).toMatchObject({ truncated: true, unavailable: [`${colName(CELLS_MAX - 1)}1`] })
    expect(over.cells).toHaveLength(CELLS_MAX - 1)
  })

  test('cells: a CF scope that cannot be prepared fails the read instead of returning base text', FIRST_PAINT_TEST, async () => {
    const { c } = await mountBytes(mode, CF_BYTES())
    const spies = [vi.spyOn(cfText, 'prepareCfTextScope').mockResolvedValue(undefined), vi.spyOn(cfText, 'prepareCfWireScope').mockResolvedValue(undefined)]
    try {
      const got = await c.cells('S', 'A1:C3')
      expect(got).toMatchObject({ error: 'not-ready' })
      expect(JSON.stringify(got)).not.toContain('1.3')
    } finally { for (const spy of spies) spy.mockRestore() }
  })

  test('cells follows a scan that ends with a continuation cursor', FIRST_PAINT_TEST, async () => {
    const { c } = await mountBytes(mode, CF_BYTES())
    cap.splitScan = true
    const got = await c.cells('S', 'A1:C3')
    expect('cells' in got && got.cells.map((x) => x.ref)).toEqual(['A1', 'B1', 'C1', 'A3'])
  })

  test('allowCopy={false}: cells and text are text-unavailable', FIRST_PAINT_TEST, async () => {
    const { c } = await mountBytes(mode, CF_BYTES(), { allowCopy: false })
    expect(await c.cells('S', 'A1:C3')).toMatchObject({ error: 'text-unavailable' })
    expect(await c.text({ sheet: 0 })).toMatchObject({ error: 'text-unavailable' })
  })

  test('copy turned off during the read: text-unavailable', FIRST_PAINT_TEST, async () => {
    const bytes = CF_BYTES()
    const { c, port, rerender } = await mountBytes(mode, bytes)
    const epoch = bridge().epoch
    const swap = await rerender(bytes, { allowCopy: false })
    port.hold()
    const pending = c.cells('S', 'A1:C3')
    if (mode === 'worker-backed') await waitFor(() => expect(port.heldCount()).toBeGreaterThan(0))
    swap()
    expect(bridge().epoch).toBe(epoch)
    port.release()
    expect(await pending).toMatchObject({ error: 'text-unavailable' })
  })

  test('a document swapped during the read: document-changed, the new document untouched', FIRST_PAINT_TEST, async () => {
    const { ref, c, port, rerender } = await mountBytes(mode, CF_BYTES())
    const first = cap.ref, epoch = bridge().epoch
    const swap = await rerender(UNCACHED_BYTES(), {})
    port.hold()
    const pending = c.cells('S', 'C3', { reveal: true })
    if (mode === 'worker-backed') await waitFor(() => expect(port.heldCount()).toBeGreaterThan(0))
    swap()
    port.release()
    expect(await pending).toMatchObject({ error: 'document-changed' })
    // OfficeFile remounts its viewer (and handle) for new data; OfficeDoc keeps both and bumps the epoch.
    await ref.current!.controller()
    await waitFor(() => expect(cap.ref !== first || (cap.ref?.current?.epoch ?? 0) > epoch).toBe(true), FIRST_PAINT_WAIT)
    await waitFor(() => expect(cap.ref?.current).toBeTruthy(), FIRST_PAINT_WAIT)
    expect(bridge().activeCell() ?? { row: 0, col: 0 }).toEqual({ row: 0, col: 0 })
  })
})

/**
 * pivot-formats-override with its `formats` dxf also carrying a percent number format (as xlsx-pivots-paged-find-format);
 * `dataFirst` puts the plain "Data" sheet first, so the pivot sheet is never shown.
 */
async function percentPivot(dataFirst: boolean): Promise<Uint8Array> {
  const archive = await JSZip.loadAsync(readFileSync(resolve(process.cwd(), 'tests/fixtures/xlsx-pivots/pivot-formats-override.xlsx')))
  const styles = await archive.file('xl/styles.xml')!.async('string')
  const edited = styles.replace('<dxf><fill>', '<dxf><numFmt numFmtId="10" formatCode="0.00%"/><fill>')
  expect(edited).not.toBe(styles)
  archive.file('xl/styles.xml', edited)
  if (dataFirst) {
    const book = await archive.file('xl/workbook.xml')!.async('string')
    const pivot = '<sheet name="Pivot" sheetId="2" r:id="rId1"/>', data = '<sheet name="Data" sheetId="1" r:id="rId2"/>'
    expect(book).toContain(pivot + data)
    archive.file('xl/workbook.xml', book.replace(pivot + data, data + pivot))
  }
  return new Uint8Array(await archive.generateAsync({ type: 'uint8array' }))
}

/** Resident reference: the pivot sheet and a value its `formats` dxf paints as a percent (and its base text). */
async function percentTarget(bytes: Uint8Array) {
  const doc = await parseXlsx(await OfficePackage.load(bytes))
  await ensureTableStyleEngine(doc.sheets)
  const sheet = doc.sheets.find((item) => item.pivotTables?.length)!
  let target: { ref: string; row: number; col: number; painted: string; own: string } | undefined
  for (const row of sheet.rows) for (const cell of row.cells) {
    if (target || typeof cell.value !== 'number') continue
    const style = sheet.regionStyles?.styleAt(cell.row, cell.col, cell.style, 'screen')
    if (style?.formatCode !== '0.00%') continue
    target = { ref: cell.ref, row: cell.row, col: cell.col, painted: cellDisplayText(sheet, { value: cell.value, style }), own: cellDisplayText(sheet, { value: cell.value, style: cell.style }) }
  }
  expect(target).toBeDefined()
  expect(target!.painted).not.toBe(target!.own)
  return { sheet, target }
}

describe('ensureTableStyleEngine with a signal', () => {
  test('a call aborted while the engine loads installs no region layer; one without a signal still does', async () => {
    const bytes = await percentPivot(true)
    const doc = await parseXlsx(await OfficePackage.load(bytes))
    const sheet = doc.sheets.find((item) => item.pivotTables?.length)!
    expect(sheet.regionStylesResolved).toBeFalsy()
    const abort = new AbortController()
    const pending = ensureTableStyleEngine([sheet], abort.signal)
    abort.abort()
    await pending
    expect(sheet.regionStylesResolved).toBeFalsy()
    expect(sheet.regionStyles).toBeUndefined()
    await ensureTableStyleEngine([sheet])
    expect(sheet.regionStylesResolved).toBe(true)
  })
})

describe('an in-memory pivot sheet that was never shown', () => {
  test('cells answers the text its pivot format paints, not the base format', FIRST_PAINT_TEST, async () => {
    const bytes = await percentPivot(true)
    const { target } = await percentTarget(bytes)
    const { c } = await mountBytes('in-memory', bytes)
    expect(c.where().sheet).toBe('Data')
    expect(await c.cells('Pivot', target!.ref)).toMatchObject({ cells: [{ ref: target!.ref, text: target!.painted }] })
    expect(c.where().sheet).toBe('Data')
  })

  test('the viewer leaves while the read builds the styles: document-changed, and no layer is installed', FIRST_PAINT_TEST, async () => {
    const bytes = await percentPivot(true)
    const { target } = await percentTarget(bytes)
    const book = await parseXlsx(await OfficePackage.load(bytes))
    const pivot = book.sheets.find((item) => item.pivotTables?.length)!
    const ref = createRef<OfficeViewerHandle>()
    let release!: () => void
    cap.pivotGate = new Promise<void>((resolve) => { release = resolve })
    let hide!: () => void
    // Its layout effect runs in the commit that removes the viewer, after the host's layout cleanup and before the
    // deferred passive cleanup that tells the bridge's listeners.
    function Probe({ shown }: { shown: boolean }) {
      useLayoutEffect(() => { if (!shown) release() }, [shown])
      return null
    }
    function Shell() {
      const [shown, setShown] = useState(true)
      hide = () => setShown(false)
      return <>{shown ? <OfficeDoc ref={ref} document={book} interactiveSheets /> : null}<Probe shown={shown} /></>
    }
    const ui = render(<Shell />)
    await waitFor(() => expect(ui.getAllByRole('gridcell').length).toBeGreaterThan(0), FIRST_PAINT_WAIT)
    const c = await ref.current!.controller()
    const pending = c.cells('Pivot', target!.ref)
    await waitFor(() => expect(cap.pivotWaits).toBeGreaterThan(0))
    // The viewer's passive cleanup, which tells the bridge's listeners it left, can run a task after the commit (React
    // defers passive effects of a non-sync update); here it would be flushed with the commit, so it is held back a task.
    const hub = hubOf(cap.ref!), notify = hub.notify
    hub.notify = () => { setTimeout(notify, 0) }
    try { act(() => hide()) } finally { hub.notify = notify }
    expect(await pending).toMatchObject({ error: 'document-changed' })
    await new Promise((r) => setTimeout(r, 20))
    expect(pivot.regionStylesResolved).toBeFalsy()
    expect(pivot.regionStyles).toBeUndefined()
  })
})

describe.each([['shown', false], ['never shown', true]] as const)('a worker-backed pivot sheet (%s) whose display metadata is still loading', (_, dataFirst) => {
  test('cells waits for the region styles and answers the painted text, never the base format', FIRST_PAINT_TEST, async () => {
    const bytes = await percentPivot(dataFirst)
    const { sheet, target } = await percentTarget(bytes)
    const ref = createRef<OfficeViewerHandle>()
    const port = gatedPort()
    port.hold('pivotDisplay')
    const ui = render(<OfficeFile ref={ref} data={new Blob([bytes as BlobPart])} interactiveSheets viewerWorker={() => port} />)
    await waitFor(() => expect(ui.getAllByRole('gridcell').length).toBeGreaterThan(0), FIRST_PAINT_WAIT)
    const c = await ref.current!.controller()
    expect(c.where().sheet).toBe(dataFirst ? 'Data' : 'Pivot')
    // The shown pivot sheet asked for its display metadata; a never-shown one is asked for by the controller's read.
    if (!dataFirst) await waitFor(() => expect(port.heldCount()).toBeGreaterThan(0))
    // The bridge itself refuses to read in base formats.
    const id = bridge().sheets().find((s) => s.name === sheet.name)!.id
    expect(bridge().stylesReady(id)).toBe(false)
    await expect(read(bridge(), id, { top: target!.row, left: target!.col, bottom: target!.row, right: target!.col })).rejects.toThrow(/styles of the sheet are still loading/)
    const pending = c.cells(sheet.name, target!.ref)
    let settled = false
    void pending.then(() => { settled = true })
    await waitFor(() => expect(port.heldCount()).toBeGreaterThan(0))
    await new Promise((r) => setTimeout(r, 100))
    expect(settled).toBe(false)
    port.release()
    expect(await pending).toMatchObject({ cells: [{ ref: target!.ref, text: target!.painted }] })
  })
})

describe('a worker-backed sheet: OfficeFile loading new data', () => {
  test('the held controller emits one document event and its calls answer document-changed', FIRST_PAINT_TEST, async () => {
    const { ui, ref, c, rerender } = await mountBytes('worker-backed', CF_BYTES())
    const events: ViewerEvent[] = []
    c.on((e) => events.push(e))
    ;(await rerender(UNCACHED_BYTES(), {}))()
    await waitFor(() => expect(events).toEqual([{ type: 'document', source: 'user' }]), FIRST_PAINT_WAIT)
    await waitFor(() => expect(ui.getAllByRole('gridcell').length).toBeGreaterThan(0), FIRST_PAINT_WAIT)
    const next = await ref.current!.controller()
    await waitFor(async () => expect(await next.cells(0, 'A1')).toMatchObject({ cells: [{ ref: 'A1', text: 'gamma' }] }), FIRST_PAINT_WAIT)
    if (next !== c) expect(await c.cells(0, 'A1')).toMatchObject({ error: 'document-changed' })
    expect(events).toEqual([{ type: 'document', source: 'user' }])
  })
})

describe.each<Mode>(['in-memory', 'worker-backed'])('sheet controller moves (%s)', (mode) => {
  const TWO = () => buildXlsx([
    { name: 'Main', rows: [{ r: 1, cells: [{ ref: 'A1', v: 0, t: 's' }] }, { r: 3, cells: [{ ref: 'A3', v: 1, t: 's' }] }] },
    { name: 'Side', rows: [{ r: 1, cells: [{ ref: 'A1', v: 2, t: 's' }] }, { r: 500, cells: [{ ref: 'AO500', v: 3, t: 's' }] }] },
  ], ['first', 'second', 'side', 'far'])

  test('goTo a sheet by name or page: the sheet shows, navigate is the controller\'s; unknown sheets error', FIRST_PAINT_TEST, async () => {
    const { ui, c } = await mountBytes(mode, await TWO())
    const events: ViewerEvent[] = []
    c.on((e) => events.push(e))
    expect(await c.goTo({ sheet: 'Side' })).toMatchObject({ page: 1, sheet: 'Side' })
    expect(ui.getByRole('tab', { name: 'Side' }).getAttribute('aria-selected')).toBe('true')
    expect(events).toContainEqual({ type: 'navigate', page: 1, source: 'controller' })
    expect(await c.goTo({ page: 0 })).toMatchObject({ page: 0, sheet: 'Main' })
    expect(await c.goTo({ sheet: 'Nope' })).toMatchObject({ error: 'no-such-sheet' })
    expect(await c.goTo({ page: 2 })).toMatchObject({ error: 'no-such-sheet' })
    expect(c.where()).toMatchObject({ page: 0, sheet: 'Main' })
  })

  test('the person clicking a tab: navigate with source user', FIRST_PAINT_TEST, async () => {
    const { ui, c } = await mountBytes(mode, await TWO())
    const events: ViewerEvent[] = []
    c.on((e) => events.push(e))
    fireEvent.click(ui.getByRole('tab', { name: 'Side' }))
    await waitFor(() => expect(events).toContainEqual({ type: 'navigate', page: 1, source: 'user' }))
    expect(events.filter((e) => e.type === 'navigate' && e.source === 'controller')).toEqual([])
  })

  test('cells with reveal switches the sheet and brings the cell into view, with find hidden; reads never move', FIRST_PAINT_TEST, async () => {
    const { ui, c } = await mountBytes(mode, await TWO(), { showSearch: false })
    expect(ui.queryByLabelText('Search document')).toBeNull()
    expect(await c.cells('Side', 'AO500')).toMatchObject({ cells: [{ ref: 'AO500', text: 'far' }] })
    expect(c.where()).toMatchObject({ sheet: 'Main' })
    expect(await c.cells('Side', 'AO500:AP501', { reveal: true })).toMatchObject({ cells: [{ ref: 'AO500', text: 'far' }] })
    expect(c.where()).toMatchObject({ sheet: 'Side', cell: 'AO500' })
    const side = bridge().sheets()[1].id
    expect(bridge().cellInView(side, 499, 40)).toBe(true)
  })

  test('text on an interactive sheet points to cells', FIRST_PAINT_TEST, async () => {
    const { c } = await mountBytes(mode, await TWO())
    expect(await c.text({ sheet: 0 })).toMatchObject({ error: 'not-supported', message: expect.stringContaining('cells') })
  })
})

describe('sheet controller reveal of a hidden cell', () => {
  test('a hidden top-left cell: not-moved', FIRST_PAINT_TEST, async () => {
    const { c } = await mountBook()
    expect(await c.cells('Data', 'A3', { reveal: true })).toMatchObject({ error: 'not-moved' })
  })
})

describe('sheet controller events (stub bridge)', () => {
  test('a goTo made with no listener does not claim the person\'s later tab change', async () => {
    let active = 's1'
    const { ref, c, publish } = stubbed({ activeSheet: () => active })
    const moving = c.goTo({ sheet: 'Two' })
    await waitFor(() => expect(ref.current!.activate).toHaveBeenCalledWith('s2'))
    active = 's2'
    publish(stub(ref, 1, { activeSheet: () => active }))
    expect(await moving).toMatchObject({ sheet: 'Two' })
    active = 's1'
    publish(stub(ref, 1, { activeSheet: () => active }))
    const events: ViewerEvent[] = []
    c.on((e) => events.push(e))
    active = 's2'
    publish(stub(ref, 1, { activeSheet: () => active }))
    expect(events).toEqual([{ type: 'navigate', page: 1, source: 'user' }])
  })

  test('a bridge gone and republished in the same commit (StrictMode) is no departure; gone then a new epoch is one document event', async () => {
    const { ref, host, c, publish } = stubbed()
    const events: ViewerEvent[] = []
    c.on((e) => events.push(e))
    act(() => { ref.current = null; hubOf(ref).notify(); ref.current = stub(ref, 1); hubOf(ref).notify() })
    await Promise.resolve()
    expect(events).toEqual([])
    publish(null)
    publish(stub(ref, 2))
    await Promise.resolve()
    expect(events).toEqual([{ type: 'document', source: 'user' }])
    // The host unmounts the viewer: its sheet path is gone.
    host.up = false
    host.n++
    publish(null)
    await waitFor(() => expect(events).toEqual([{ type: 'document', source: 'user' }, { type: 'document', source: 'user' }]))
    expect(await c.outline()).toMatchObject({ error: 'document-changed' })
  })

  test('a document swap emits document, not navigate', () => {
    const { ref, c, publish } = stubbed()
    const events: ViewerEvent[] = []
    c.on((e) => events.push(e))
    publish(stub(ref, 2, { activeSheet: () => 's2' }))
    expect(events).toEqual([{ type: 'document', source: 'user' }])
  })
})

describe('sheet controller: the person switches sheets during a reveal', () => {
  test('a reveal whose sheet the person leaves resolves not-moved', async () => {
    let active = 's1'
    const { ref, c, publish } = stubbed({ activeSheet: () => active, cellInView: () => false })
    const pending = c.cells('Two', 'A1', { reveal: true })
    await waitFor(() => expect((ref.current!.activate as ReturnType<typeof vi.fn>)).toHaveBeenCalledWith('s2'))
    active = 's2'
    publish(stub(ref, 1, { activeSheet: () => active, cellInView: () => false }))
    active = 's1'
    publish(stub(ref, 1, { activeSheet: () => active, cellInView: () => false }))
    expect(await pending).toMatchObject({ error: 'not-moved' })
  })
})

/** "Main": A1 "apple pie", A3 "banana"; "Side": A1 "side apple", AO500 "far apple". */
const FIND = () => buildXlsx([
  { name: 'Main', rows: [{ r: 1, cells: [{ ref: 'A1', v: 0, t: 's' }] }, { r: 3, cells: [{ ref: 'A3', v: 1, t: 's' }] }] },
  { name: 'Side', rows: [{ r: 1, cells: [{ ref: 'A1', v: 2, t: 's' }] }, { r: 500, cells: [{ ref: 'AO500', v: 3, t: 's' }] }] },
], ['apple pie', 'banana', 'side apple', 'far apple'])
const findBox = (ui: ReturnType<typeof render>) => ui.getByLabelText('Search document') as HTMLInputElement

describe.each<Mode>(['in-memory', 'worker-backed'])('sheet controller search (%s)', (mode) => {
  test('search sets the find query as typed, waits for the first page and lists the matches', FIRST_PAINT_TEST, async () => {
    const { ui, c } = await mountBytes(mode, await FIND())
    const events: ViewerEvent[] = []
    c.on((e) => events.push(e))
    expect(await c.search('apple')).toEqual({
      query: 'apple', total: 3,
      matches: [
        { index: 0, page: 0, sheet: 'Main', cell: 'A1', snippet: 'apple pie' },
        { index: 1, page: 1, sheet: 'Side', cell: 'A1', snippet: 'side apple' },
        { index: 2, page: 1, sheet: 'Side', cell: 'AO500', snippet: 'far apple' },
      ],
    })
    expect(findBox(ui).value).toBe('apple')
    expect(bridge().hits()).toHaveLength(3)
    expect(events).toContainEqual({ type: 'search', query: 'apple', total: 3, source: 'controller' })
    expect(await c.search('apple', { limit: 1 })).toMatchObject({ total: 3, matches: [{ index: 0, cell: 'A1' }] })
  })

  test('allowCopy={false}: matches without snippets', FIRST_PAINT_TEST, async () => {
    const { c } = await mountBytes(mode, await FIND(), { allowCopy: false })
    const got = await c.search('apple')
    expect(got).toMatchObject({ total: 3, matches: [{ index: 0, page: 0, sheet: 'Main', cell: 'A1' }, { cell: 'A1' }, { cell: 'AO500' }] })
    expect(JSON.stringify(got)).not.toMatch(/pie|side apple|far/)
    expect('matches' in got && got.matches.every((m) => !('snippet' in m))).toBe(true)
  })

  test('search and showMatch across sheets with find hidden: highlights, reveal and events still happen', FIRST_PAINT_TEST, async () => {
    const paints = vi.spyOn(overlay, 'paintFindOverlay')
    const { ui, c } = await mountBytes(mode, await FIND(), { showSearch: false })
    expect(ui.queryByLabelText('Search document')).toBeNull()
    const events: ViewerEvent[] = []
    c.on((e) => events.push(e))
    expect(await c.search('apple')).toMatchObject({ total: 3, matches: [{ cell: 'A1' }, { cell: 'A1' }, { cell: 'AO500' }] })
    expect(bridge().query()).toBe('apple')
    expect(bridge().hits()).toHaveLength(3)
    expect(bridge().activeHit()).toBe(0)
    expect(events).toContainEqual({ type: 'search', query: 'apple', total: 3, source: 'controller' })
    // The find overlay paints every loaded hit on the shown sheet and the active one.
    await waitFor(() => expect(paints.mock.calls.some(([, all, active]) => all.length > 0 && active.length > 0)).toBe(true))
    expect(await c.showMatch(2)).toEqual({ page: 1 })
    expect(c.where()).toMatchObject({ sheet: 'Side', cell: 'AO500' })
    const side = bridge().sheets()[1].id
    expect(bridge().cellInView(side, 499, 40)).toBe(true)
    expect(events).toContainEqual({ type: 'navigate', page: 1, source: 'controller' })
    expect(events.filter((e) => e.type === 'navigate' && e.source === 'user')).toEqual([])
    expect(await c.showMatch(3)).toMatchObject({ error: 'no-such-match', message: expect.stringContaining('3') })
    expect(await c.showMatch(-1)).toMatchObject({ error: 'no-such-match' })
  })

  test('showMatch of the match already active reveals it again after the person moved away', FIRST_PAINT_TEST, async () => {
    const { ui, c } = await mountBytes(mode, await FIND())
    expect(await c.search('apple')).toMatchObject({ total: 3 })
    expect(bridge().activeHit()).toBe(0)
    fireEvent.click(ui.getByRole('tab', { name: 'Side' }))
    await waitFor(() => expect(c.where()).toMatchObject({ sheet: 'Side' }))
    expect(await c.showMatch(0)).toEqual({ page: 0 })
    expect(c.where()).toMatchObject({ sheet: 'Main', cell: 'A1' })
  })

  test('the person typing a query: a search event labelled user; clearSearch empties the find bar, labelled controller', FIRST_PAINT_TEST, async () => {
    const { ui, c } = await mountBytes(mode, await FIND())
    const events: ViewerEvent[] = []
    c.on((e) => events.push(e))
    fireEvent.change(findBox(ui), { target: { value: 'banana' } })
    await waitFor(() => expect(events).toContainEqual({ type: 'search', query: 'banana', total: 1, source: 'user' }))
    act(() => c.clearSearch())
    await waitFor(() => expect(findBox(ui).value).toBe(''))
    await waitFor(() => expect(events).toContainEqual({ type: 'search', query: '', total: 0, source: 'controller' }))
    expect(await c.showMatch(0)).toMatchObject({ error: 'no-such-match' })
  })

  test('a call returns after the viewer\'s own reveal: showMatch on the shown sheet selects its cell; a goTo after search stays', FIRST_PAINT_TEST, async () => {
    const { c } = await mountBytes(mode, await FIND())
    expect(await c.search('a')).toMatchObject({ total: 4, matches: [{ cell: 'A1' }, { cell: 'A3' }, { cell: 'A1' }, { cell: 'AO500' }] })
    expect(await c.goTo({ sheet: 'Side' })).toMatchObject({ sheet: 'Side' })
    await new Promise((r) => setTimeout(r, 50))
    expect(c.where()).toMatchObject({ sheet: 'Side' })
    expect(await c.goTo({ sheet: 'Main' })).toMatchObject({ sheet: 'Main' })
    expect(await c.showMatch(1)).toEqual({ page: 0 })
    expect(c.where()).toMatchObject({ sheet: 'Main', cell: 'A3' })
  })

  test('input errors: empty query, caseSensitive', FIRST_PAINT_TEST, async () => {
    const { c } = await mountBytes(mode, await FIND())
    expect(await c.search('   ')).toMatchObject({ error: 'empty-query' })
    expect(await c.search('apple', { caseSensitive: true })).toMatchObject({ error: 'not-supported' })
    expect(bridge().query()).toBe('')
  })
})

describe('sheet controller search: the person types while the worker searches', () => {
  test('search-changed, and the person\'s query is kept', FIRST_PAINT_TEST, async () => {
    const { ui, c, port } = await mountBytes('worker-backed', await FIND())
    port.hold('search')
    const pending = c.search('apple')
    await waitFor(() => expect(port.heldCount()).toBeGreaterThan(0))
    fireEvent.change(findBox(ui), { target: { value: 'banana' } })
    port.release()
    expect(await pending).toMatchObject({ error: 'search-changed', message: expect.stringContaining('banana') })
    expect(findBox(ui).value).toBe('banana')
    expect(bridge().query()).toBe('banana')
  })
})

describe('sheet controller search after its own query that has not shown yet', () => {
  test('clearSearch then a search for the query still showing: the search is what shows', FIRST_PAINT_TEST, async () => {
    const { c } = await mountBook()
    expect(await c.search('Rent')).toMatchObject({ total: 1 })
    c.clearSearch()
    expect(await c.search('Rent')).toMatchObject({ total: 1, matches: [{ cell: 'A2' }] })
    await new Promise((r) => setTimeout(r, 50))
    expect(bridge().query()).toBe('Rent')
    expect(bridge().searchSettled()).toBe(true)
  })

  test('three searches in one tick: only the last sets its query; the others are search-changed', FIRST_PAINT_TEST, async () => {
    const { c } = await mountBook()
    expect(await c.search('Rent')).toMatchObject({ total: 1 })
    const first = c.search('hello')
    const second = c.search('Name')
    const third = c.search('Amount')
    expect(await first).toMatchObject({ error: 'search-changed' })
    expect(await second).toMatchObject({ error: 'search-changed' })
    expect(await third).toMatchObject({ total: 1, matches: [{ cell: 'B1' }] })
    await new Promise((r) => setTimeout(r, 50))
    expect(bridge().query()).toBe('Amount')
  })

  test('two searches in one tick, the later for the query showing: the later wins', FIRST_PAINT_TEST, async () => {
    const { c } = await mountBook()
    expect(await c.search('Rent')).toMatchObject({ total: 1 })
    const first = c.search('hello')
    const second = c.search('Rent')
    expect(await first).toMatchObject({ error: 'search-changed' })
    expect(await second).toMatchObject({ total: 1 })
    await new Promise((r) => setTimeout(r, 50))
    expect(bridge().query()).toBe('Rent')
  })
})

type StubHit = ReturnType<SheetBridge['hits']>[number]
const hit = (sheetId: string, row: number, col: number, text: string, start: number, end: number): StubHit => ({ sheetId, row, col, text, start, end })
/**
 * A stub whose find state the test drives: `set` republishes it (a commit). A `query` given to `set` is the person's
 * edit, so it bumps the query revision even when the text is the same; the controller's setQuery bumps it as well.
 */
function finding(over: Partial<SheetBridge> = {}) {
  const state = { query: '', settled: true, hits: [] as StubHit[], active: -1, sheet: 's1', inView: true, rev: 0 }
  const ref = createRef<SheetBridge>() as { current: SheetBridge | null }
  const setQuery = vi.fn((q: string) => { if (q !== state.query) { state.query = q; state.settled = false; state.rev++ } })
  const setActiveHit = vi.fn((i: number) => { state.active = i })
  const make = () => stub(ref, 1, {
    query: () => state.query, queryRev: () => state.rev, setQuery, searchSettled: () => state.settled, hits: () => state.hits,
    totalKnown: () => state.settled ? state.hits.length : undefined, activeHit: () => state.active, setActiveHit,
    activeSheet: () => state.sheet, cellInView: () => state.inView, ...over,
  })
  ref.current = make()
  const set = (next: Partial<Omit<typeof state, 'rev'>>) => { act(() => { if ('query' in next) state.rev++; Object.assign(state, next); ref.current = make(); hubOf(ref).notify() }) }
  return { ref, c: createSheetController(ref, { n: 0, up: true }), state, set, setQuery, setActiveHit }
}
const APPLES = [hit('s1', 0, 0, 'apple pie', 0, 5), hit('s2', 0, 0, 'side apple', 5, 10)]

describe('sheet controller search races (stub bridge)', () => {
  test('the controller\'s query is its own only until the viewer shows another: retyped or cleared by the person, it is the person\'s', async () => {
    const { c, set } = finding()
    const events: ViewerEvent[] = []
    c.on((e) => events.push(e))
    set({ query: 'apple', hits: APPLES, active: 0 })
    expect(await c.search('apple')).toMatchObject({ total: 2 })
    set({ query: 'omega', settled: true, hits: [] })
    set({ query: 'apple', settled: true, hits: APPLES })
    c.clearSearch()
    set({ hits: [], active: -1 })
    set({ query: 'kiwi', settled: true, hits: [] })
    set({ query: '' })
    const searches = events.filter((e) => e.type === 'search')
    expect(searches).toEqual([
      { type: 'search', query: 'apple', total: 2, source: 'user' },
      { type: 'search', query: 'omega', total: 0, source: 'user' },
      { type: 'search', query: 'apple', total: 2, source: 'user' },
      { type: 'search', query: '', total: 0, source: 'controller' },
      { type: 'search', query: 'kiwi', total: 0, source: 'user' },
      { type: 'search', query: '', total: 0, source: 'user' },
    ])
  })

  test('clearSearch of an empty query claims nothing: the person typing and clearing later is the person\'s', async () => {
    const { c, set } = finding()
    const events: ViewerEvent[] = []
    c.on((e) => events.push(e))
    act(() => c.clearSearch())
    set({ query: 'kiwi', settled: true })
    set({ query: '' })
    expect(events.filter((e) => e.type === 'search')).toEqual([
      { type: 'search', query: 'kiwi', total: 0, source: 'user' },
      { type: 'search', query: '', total: 0, source: 'user' },
    ])
  })

  test('a tab click while the controller\'s query still searches is the person\'s, even onto the old page\'s hit', async () => {
    const { c, set, setQuery } = finding()
    set({ query: 'old', hits: [hit('s2', 0, 0, 'old', 0, 3)], active: 0 })
    const events: ViewerEvent[] = []
    c.on((e) => events.push(e))
    const pending = c.search('apple')
    await waitFor(() => expect(setQuery).toHaveBeenCalledWith('apple'))
    set({})
    set({ sheet: 's2' })
    expect(events).toContainEqual({ type: 'navigate', page: 1, source: 'user' })
    set({ settled: true, hits: APPLES, active: 0, sheet: 's1' })
    expect(await pending).toMatchObject({ total: 2 })
  })

  test('the person types during the search wait: search-changed, the person\'s query kept, their later move is theirs', async () => {
    const { c, set, setQuery, state } = finding()
    const events: ViewerEvent[] = []
    c.on((e) => events.push(e))
    const pending = c.search('apple')
    await waitFor(() => expect(setQuery).toHaveBeenCalledWith('apple'))
    set({})
    set({ query: 'omega', settled: false })
    expect(await pending).toMatchObject({ error: 'search-changed', message: expect.stringContaining('omega') })
    expect(setQuery).toHaveBeenCalledTimes(1)
    expect(state.query).toBe('omega')
    set({ settled: true, hits: [hit('s2', 0, 0, 'omega', 0, 5)], active: 0 })
    set({ sheet: 's2' })
    expect(events).toContainEqual({ type: 'navigate', page: 1, source: 'user' })
    expect(events).toContainEqual({ type: 'search', query: 'omega', total: 1, source: 'user' })
    expect(events.filter((e) => 'source' in e && e.source === 'controller')).toEqual([])
  })

  test('the person commits a query before search resumes: search-changed, the person\'s query kept', async () => {
    const { c, set, setQuery, state } = finding()
    const pending = c.search('agent')
    set({ query: 'person', settled: false })
    expect(await pending).toMatchObject({ error: 'search-changed', message: expect.stringContaining('person') })
    expect(setQuery).not.toHaveBeenCalled()
    expect(state.query).toBe('person')
  })

  test('a clearSearch made while an earlier search waits for the viewer: the clear stands, the search is search-changed', async () => {
    const { c, set, setQuery, state } = finding()
    set({ query: 'x', settled: true })
    const pending = c.search('apple')
    c.clearSearch()
    expect(await pending).toMatchObject({ error: 'search-changed' })
    expect(setQuery.mock.calls).toEqual([['']])
    expect(state.query).toBe('')
  })

  test('the person retypes the controller\'s query during the search wait: search-changed', async () => {
    const { c, set, setQuery } = finding()
    const pending = c.search('apple')
    await waitFor(() => expect(setQuery).toHaveBeenCalledWith('apple'))
    set({ query: 'pear' })
    set({ query: 'apple', settled: true, hits: APPLES, active: 0 })
    expect(await pending).toMatchObject({ error: 'search-changed' })
  })

  test('the first page settles: the viewer\'s reveal of the first match is the controller\'s move', async () => {
    const { c, set, setQuery } = finding()
    const events: ViewerEvent[] = []
    c.on((e) => events.push(e))
    const pending = c.search('apple')
    await waitFor(() => expect(setQuery).toHaveBeenCalled())
    set({ settled: true, hits: [APPLES[1], APPLES[0]], active: 0 })
    set({ sheet: 's2' })
    expect(await pending).toMatchObject({ total: 2, matches: [{ index: 0, page: 1, sheet: 'Two', cell: 'A1', snippet: 'side apple' }, { index: 1, page: 0, cell: 'A1', snippet: 'apple pie' }] })
    expect(events).toEqual([{ type: 'search', query: 'apple', total: 2, source: 'controller' }, { type: 'navigate', page: 1, source: 'controller' }])
  })

  test('a search that does not settle in time is not-ready; one that failed says why', async () => {
    vi.useFakeTimers()
    try {
      const { c } = finding({ searchSettled: () => false, query: () => 'apple' })
      const pending = c.search('apple')
      await vi.advanceTimersByTimeAsync(60_000)
      expect(await pending).toMatchObject({ error: 'not-ready' })
    } finally { vi.useRealTimers() }
    const failed = finding({ searchError: () => 'resource limit', query: () => 'apple' })
    expect(await failed.c.search('apple')).toMatchObject({ error: 'not-ready', message: expect.stringContaining('resource limit') })
  })

  test('the person types during the showMatch wait: search-changed, nothing written after', async () => {
    const { c, set, setQuery, setActiveHit } = finding()
    set({ query: 'apple', hits: APPLES, active: 0 })
    expect(await c.search('apple')).toMatchObject({ total: 2 })
    set({ inView: false })
    const pending = c.showMatch(1)
    await waitFor(() => expect(setActiveHit).toHaveBeenCalledWith(1))
    set({ query: 'omega', settled: false, hits: [] })
    expect(await pending).toMatchObject({ error: 'search-changed', message: expect.stringContaining('omega') })
    expect(setQuery).not.toHaveBeenCalled()
    expect(setActiveHit).toHaveBeenCalledTimes(1)
  })

  test('showMatch after the person retyped the searched query: search-changed, nothing moved', async () => {
    const { c, set, setActiveHit } = finding()
    set({ query: 'apple', hits: APPLES, active: 0 })
    expect(await c.search('apple')).toMatchObject({ total: 2 })
    set({ query: 'pear', hits: [] })
    set({ query: 'apple', hits: APPLES, active: 0 })
    expect(await c.showMatch(1)).toMatchObject({ error: 'search-changed' })
    expect(setActiveHit).not.toHaveBeenCalled()
  })

  test('the person retypes the query during the showMatch wait: search-changed', async () => {
    const { c, set, setActiveHit } = finding()
    set({ query: 'apple', hits: APPLES, active: 0 })
    expect(await c.search('apple')).toMatchObject({ total: 2 })
    set({ inView: false })
    const pending = c.showMatch(1)
    await waitFor(() => expect(setActiveHit).toHaveBeenCalledWith(1))
    set({ query: 'pear', hits: [] })
    set({ query: 'apple', hits: APPLES, active: 1, sheet: 's2', inView: true })
    expect(await pending).toMatchObject({ error: 'search-changed' })
  })

  test('showMatch finds its match by identity when the page was rebuilt in another order', async () => {
    const { c, set, setActiveHit } = finding()
    set({ query: 'apple', hits: APPLES, active: 0 })
    expect(await c.search('apple')).toMatchObject({ total: 2 })
    set({ hits: [APPLES[1], APPLES[0]] })
    const pending = c.showMatch(1)
    await waitFor(() => expect(setActiveHit).toHaveBeenCalledWith(0))
    set({ active: 0, sheet: 's2' })
    expect(await pending).toEqual({ page: 1 })
  })

  test('a showMatch whose match left the loaded page: search-changed; one not loaded: no-such-match with the count', async () => {
    const { c, set } = finding()
    set({ query: 'apple', hits: APPLES, active: 0 })
    expect(await c.search('apple')).toMatchObject({ total: 2 })
    expect(await c.showMatch(2)).toMatchObject({ error: 'no-such-match', message: expect.stringContaining('2 matches') })
    set({ hits: [hit('s2', 9, 9, 'apple', 0, 5)] })
    expect(await c.showMatch(0)).toMatchObject({ error: 'search-changed' })
  })

  test('the person steps to another match during showMatch: not-moved', async () => {
    const { c, set, setActiveHit } = finding()
    set({ query: 'apple', hits: APPLES, active: 0 })
    expect(await c.search('apple')).toMatchObject({ total: 2 })
    set({ inView: false })
    const pending = c.showMatch(1)
    await waitFor(() => expect(setActiveHit).toHaveBeenCalledWith(1))
    set({ active: 0, sheet: 's1', inView: true })
    vi.useFakeTimers()
    try {
      const done = pending
      await vi.advanceTimersByTimeAsync(5000)
      expect(await done).toMatchObject({ error: 'not-moved' })
    } finally { vi.useRealTimers() }
  })

  test('a swap during the search wait: document-changed, nothing set in the new document', async () => {
    const { ref, c, setQuery } = finding()
    const pending = c.search('apple')
    await waitFor(() => expect(setQuery).toHaveBeenCalled())
    const fresh = stub(ref, 2, { setQuery: vi.fn(), setActiveHit: vi.fn() })
    act(() => { ref.current = fresh; hubOf(ref).notify() })
    expect(await pending).toMatchObject({ error: 'document-changed' })
    expect(fresh.setQuery).not.toHaveBeenCalled()
    expect(await c.showMatch(0)).toMatchObject({ error: 'no-such-match' })
  })

  test('a search that loses to a newer controller search leaves the newer one\'s events the controller\'s', async () => {
    const { c, set, setQuery } = finding()
    const events: ViewerEvent[] = []
    c.on((e) => events.push(e))
    const first = c.search('pear')
    await waitFor(() => expect(setQuery).toHaveBeenCalledWith('pear'))
    set({})
    const second = c.search('apple')
    await waitFor(() => expect(setQuery).toHaveBeenCalledWith('apple'))
    set({})
    expect(await first).toMatchObject({ error: 'search-changed' })
    set({ settled: true, hits: [APPLES[1], APPLES[0]], active: 0 })
    set({ sheet: 's2' })
    expect(await second).toMatchObject({ total: 2 })
    expect(events).toEqual([{ type: 'search', query: 'apple', total: 2, source: 'controller' }, { type: 'navigate', page: 1, source: 'controller' }])
  })

  test('two searches started together: the later one is not the person\'s edit; it wins and the earlier is search-changed', async () => {
    const { c, set, setQuery } = finding()
    const first = c.search('pear')
    const second = c.search('apple')
    await waitFor(() => expect(setQuery).toHaveBeenCalledWith('apple'))
    set({ settled: true, hits: APPLES, active: 0 })
    expect(await first).toMatchObject({ error: 'search-changed' })
    expect(await second).toMatchObject({ total: 2 })
  })

  test('a showMatch that loses to a newer controller search leaves that search\'s events the controller\'s', async () => {
    const { c, set, setQuery, setActiveHit } = finding()
    set({ query: 'pear', hits: [hit('s1', 0, 0, 'pear', 0, 4), hit('s1', 5, 0, 'pear', 0, 4)], active: 0 })
    expect(await c.search('pear')).toMatchObject({ total: 2 })
    set({ inView: false })
    const events: ViewerEvent[] = []
    c.on((e) => events.push(e))
    const moving = c.showMatch(1)
    await waitFor(() => expect(setActiveHit).toHaveBeenCalledWith(1))
    const searching = c.search('apple')
    await waitFor(() => expect(setQuery).toHaveBeenCalledWith('apple'))
    set({})
    expect(await moving).toMatchObject({ error: 'search-changed' })
    set({ settled: true, hits: [APPLES[1], APPLES[0]], active: 0, inView: true })
    set({ sheet: 's2' })
    expect(await searching).toMatchObject({ total: 2 })
    expect(events).toEqual([{ type: 'search', query: 'apple', total: 2, source: 'controller' }, { type: 'navigate', page: 1, source: 'controller' }])
  })

  test('a controller search for the query the person already typed claims neither its search event nor a tab change', async () => {
    const { c, set, setQuery } = finding()
    set({ query: 'apple', settled: false })
    const events: ViewerEvent[] = []
    c.on((e) => events.push(e))
    const pending = c.search('apple')
    await Promise.resolve()
    set({ settled: true, hits: [APPLES[1], APPLES[0]], active: 0, sheet: 's2' })
    expect(await pending).toMatchObject({ total: 2 })
    expect(setQuery).not.toHaveBeenCalled()
    expect(events).toEqual([{ type: 'search', query: 'apple', total: 2, source: 'user' }, { type: 'navigate', page: 1, source: 'user' }])
  })

  test('two concurrent moves each label their own tab change', async () => {
    let active = 's1'
    const three = () => [{ id: 's1', name: 'One' }, { id: 's2', name: 'Two' }, { id: 's3', name: 'Three' }]
    const { ref, c, publish } = stubbed({ sheets: three, activeSheet: () => active })
    const events: ViewerEvent[] = []
    c.on((e) => events.push(e))
    const a = c.goTo({ sheet: 'Two' })
    const b = c.goTo({ sheet: 'Three' })
    await waitFor(() => expect(ref.current!.activate).toHaveBeenCalledTimes(2))
    active = 's2'
    publish(stub(ref, 1, { sheets: three, activeSheet: () => active }))
    active = 's3'
    publish(stub(ref, 1, { sheets: three, activeSheet: () => active }))
    await Promise.all([a, b])
    expect(events).toEqual([{ type: 'navigate', page: 1, source: 'controller' }, { type: 'navigate', page: 2, source: 'controller' }])
  })
})
