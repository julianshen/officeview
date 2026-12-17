/**
 * LLM assistant Stage 2b Task 3: the controller on a tiles-mode stream. RemoteSheetView hands the host's controller
 * ref to InteractiveSheetDoc, so the remote controller delegates to the sheet controller; `cells` reads through the
 * server copy op (`sheets.view.copy`, TSV) of the rectangle clipped to the sheet's used extent and to CELLS_MAX
 * visible cells, mapped back to source cells by the view's visible rows and columns.
 *
 * Sheet "Second" (id 1): row 2 hidden, column B collapsed (zero width); its layout loads when first asked.
 */
import { afterEach, describe, expect, it, vi } from 'vitest'
import { act, cleanup, render, waitFor } from '@testing-library/react'
import { createRef, StrictMode } from 'react'
import { OfficeDoc } from '../../src/components/OfficeDoc'
import type { OfficeViewerHandle } from '../../src/components/present'
import { streamShellFor } from '../../src/components/remote/RemoteSheetView'
import { CELLS_MAX } from '../../src/components/controller/cells'
import { clipSheetArea, parseSheetTsv, sheetCellsOf } from '../../src/components/controller/remoteText'
import type { ViewerController, ViewerEvent } from '../../src/components/controller/types'
import { StreamSessionError } from '../../src/stream/remote/errors'
import type { RemoteOfficeDoc } from '../../src/stream/remote/remote-doc'
import type { SheetOrder, StreamSheetLayout, WireSelection } from '../../src/stream/sheet-wire'

/** Resolves 'late' after 100 ms: a race against it asserts an answer that does not wait out a timeout. */
const soon = () => new Promise<'late'>((r) => setTimeout(() => r('late'), 100))
function deferred<T>() {
  let resolve!: (v: T) => void, reject!: (e: unknown) => void
  const promise = new Promise<T>((a, b) => { resolve = a; reject = b })
  return { promise, resolve, reject }
}

function wire(sheetId: string, o: Partial<StreamSheetLayout> = {}): StreamSheetLayout {
  return {
    sheetId, viewGen: 0, defaults: { rowPx: 20, colPx: 64 }, rows: [], cols: [], collapsedRows: [], collapsedCols: [],
    merges: [], filters: [], sort: null, filterSummary: [], authorHidden: false, counts: { visibleRows: 40, totalRows: 40 },
    used: { r0: 0, c0: 0, r1: 39, c1: 9 },
    ...(sheetId === '1' ? { collapsedRows: [{ start: 1, end: 1 }], collapsedCols: [{ start: 1, end: 1 }] } : {}),
    ...o,
  } as StreamSheetLayout
}

type Copy = (sheetId: string, viewGen: number, sel: WireSelection) => Promise<string>
type Find = (q: { query: string; matchCase?: boolean }, signal?: AbortSignal) => Promise<{ hits: Array<{ sheetIndex: number; row: number; col: number }>; total: number; truncated: boolean }>
function fakeDoc(o: { sheetView?: boolean; copy?: boolean; layout?: (sheetId: string) => Promise<StreamSheetLayout>; sortOps?: boolean } = {}) {
  const listeners = new Set<() => void>()
  const ended = deferred<StreamSessionError | undefined>()
  const list = [{ sheetId: '0', name: 'First' }, { sheetId: '1', name: 'Second' }]
  const view = {
    find: vi.fn<Find>(async () => ({ hits: [], total: 0, truncated: false })),
    copy: vi.fn<Copy>(async () => ''),
    a11y: vi.fn(async () => []), fit: vi.fn(async () => 64), resize: vi.fn(),
  }
  const sheets = {
    list,
    layout: vi.fn(o.layout ?? (async (sheetId: string) => wire(sheetId))),
    tiles: vi.fn((_req: unknown, _onTile: unknown, signal?: AbortSignal) => new Promise((resolve) => signal?.addEventListener('abort', () => resolve({ refused: [], cancelled: true }), { once: true }))),
    ...(o.sheetView === false ? {} : { view }),
    ...(o.sortOps ? { sortOps: { typedFilters: false, sort: vi.fn(), filter: vi.fn(), order: vi.fn(), values: vi.fn(), detect: vi.fn() } } : {}),
  }
  const doc = {
    kind: 'remote',
    manifest: {
      v: 1, docRef: 'doc-ref:controller', name: 'book.xlsx', kind: 'xlsx', units: { count: 2, list: [{ w: 300, h: 200 }, { w: 300, h: 200 }] },
      can: { search: true, copy: o.copy ?? true, print: false, textA11y: false, present: false, notes: false, links: false },
      caps: { copy: null, a11y: 'off', print: { maxPages: null, maxSessionPages: null } },
      recorder: { scalesBuckets: [1, 2] }, notices: [],
      sheetMode: 'tiles', sheets: list,
      tiles: { px: 512, zoomSteps: [0.25, 0.5, 1, 2], dprs: [1, 2], palettes: ['light', 'dark'], maxBatch: 64 },
      ...(o.sheetView === false ? {} : { sheetView: 1 }),
      ...(o.sortOps ? { sheetSort: 1 } : {}),
    },
    onManifestChange: vi.fn((cb: () => void) => { listeners.add(cb); return () => { listeners.delete(cb) } }),
    /** A resume replacing the manifest (R3), then the listeners. */
    resume(can: Record<string, boolean>) {
      doc.manifest = { ...doc.manifest, can: { ...doc.manifest.can, ...can } }
      act(() => { for (const l of [...listeners]) l() })
    },
    units: async () => [{ widthPx: 300, heightPx: 200 }, { widthPx: 300, heightPx: 200 }],
    paint: vi.fn(async () => {}), paintNotes: vi.fn(async () => {}),
    search: vi.fn(async () => ({ total: 0, truncated: false })), select: vi.fn(async () => ({ units: [], paragraphs: 0 })),
    copy: vi.fn(async () => ''), a11y: vi.fn(async () => []), print: vi.fn(async () => []),
    close: vi.fn(),
    ended: ended.promise,
    end: (e?: StreamSessionError) => act(async () => { ended.resolve(e) }),
    sheets,
  }
  return { doc, view, sheets }
}
type Fake = ReturnType<typeof fakeDoc>['doc']
const asRemote = (d: Fake) => d as unknown as RemoteOfficeDoc

afterEach(() => { cleanup(); vi.restoreAllMocks() })

async function mount(doc: Fake) {
  const ref = createRef<OfficeViewerHandle>()
  const v = render(<OfficeDoc ref={ref} document={asRemote(doc)} />)
  const c: ViewerController = await ref.current!.controller()
  // The first call waits for the lazy viewer chunk to publish its bridge.
  await waitFor(async () => expect(await c.outline()).not.toHaveProperty('error'), { timeout: 20_000 })
  const events: ViewerEvent[] = []
  c.on((e) => events.push(e))
  return { ref, v, c, events }
}
/** The TSV of a grid of fields, as serializeSelection writes it. */
const tsvOf = (rows: string[][]) => rows.map((r) => r.map((f) => (/["\t\r\n]/.test(f) ? `"${f.replace(/"/g, '""')}"` : f)).join('\t')).join('\n')
const one = (rows: [number, number], cols: [number, number]) => expect.objectContaining({ ranges: [{ rows: [rows], cols: [cols] }] })

describe('remoteText sheet helpers', () => {
  it('parseSheetTsv: fields on tabs, rows on newlines; a quoted field keeps tabs, newlines and doubled quotes', () => {
    expect(parseSheetTsv('a\tb\nc\td')).toEqual([['a', 'b'], ['c', 'd']])
    expect(parseSheetTsv('"x\ty\nz"\t"say ""hi"""\n\t')).toEqual([['x\ty\nz', 'say "hi"'], ['', '']])
    expect(parseSheetTsv('')).toEqual([['']])
    expect(parseSheetTsv('"a\r\nb"')).toEqual([['a\r\nb']])
  })

  it('clipSheetArea: clipped to the used extent, whole rows while rows × visible columns fit; one wide row clips columns', () => {
    const all = () => true
    expect(clipSheetArea({ top: 0, left: 0, bottom: 99, right: 99 }, { r0: 2, c0: 1, r1: 4, c1: 3 }, all, all, 100)).toEqual({ rows: [2, 3, 4], cols: [1, 2, 3], truncated: false })
    expect(clipSheetArea({ top: 0, left: 0, bottom: 9, right: 9 }, { r0: 0, c0: 0, r1: 9, c1: 9 }, (r) => r !== 1, (c) => c !== 0, 20)).toEqual({ rows: [0, 2], cols: [1, 2, 3, 4, 5, 6, 7, 8, 9], truncated: true })
    expect(clipSheetArea({ top: 0, left: 0, bottom: 0, right: 99 }, { r0: 0, c0: 0, r1: 5, c1: 99 }, all, all, 10)).toEqual({ rows: [0], cols: [0, 1, 2, 3, 4, 5, 6, 7, 8, 9], truncated: true })
    expect(clipSheetArea({ top: 50, left: 0, bottom: 60, right: 3 }, { r0: 0, c0: 0, r1: 9, c1: 9 }, all, all, 10)).toEqual({ rows: [], cols: [], truncated: false })
    expect(clipSheetArea({ top: 0, left: 0, bottom: 3, right: 3 }, undefined, all, all, 10)).toEqual({ rows: [], cols: [], truncated: false })
  })

  it('sheetCellsOf: fields mapped to the given rows and columns, empty fields dropped; another shape is undefined', () => {
    expect(sheetCellsOf('a\t\n\tb', [0, 5], [2, 7])).toEqual([{ row: 0, col: 2, text: 'a' }, { row: 5, col: 7, text: 'b' }])
    expect(sheetCellsOf('a\tb', [0, 1], [0, 1])).toBeUndefined()
    expect(sheetCellsOf('a\tb\tc', [0], [0, 1])).toBeUndefined()
  })
})

describe('controller() on a tiles-mode stream', { timeout: 30_000 }, () => {
  it('resolves; outline lists the sheet names; goTo({ sheet: 1 }) switches the tab', async () => {
    const { doc } = fakeDoc()
    const { v, c, events } = await mount(doc)
    expect(await c.outline()).toEqual({ kind: 'sheets', count: 2, sheets: ['First', 'Second'], copyAllowed: true })
    expect(await c.goTo({ sheet: 1 })).toMatchObject({ kind: 'sheets', page: 1, sheet: 'Second' })
    expect(v.getByRole('tab', { name: 'Second' }).getAttribute('aria-selected')).toBe('true')
    expect(events).toEqual([{ type: 'navigate', page: 1, source: 'controller' }])
  })

  it('presentFrom is not-supported on a tiles-mode workbook, and document-changed once its session ended', async () => {
    const { doc } = fakeDoc()
    const { c } = await mount(doc)
    expect(c.presentFrom!(0)).toMatchObject({ error: 'not-supported' })
    await doc.end(new StreamSessionError('revoked'))
    expect(c.presentFrom!(0)).toEqual({ error: 'document-changed', message: 'the stream session ended; the host must reopen the document' })
  })

  it('cells reads one copy op of one range and maps the TSV back: hidden row and zero-width column skipped, a quoted field kept whole', async () => {
    const { doc, view } = fakeDoc()
    view.copy.mockImplementation(async () => tsvOf([['a1', 'c1', ''], ['x\ty\nz', '', 'c3 "q"']]))
    const { c } = await mount(doc)
    // Never shown: its layout loads first; no local table or pivot styles are waited for.
    const got = await Promise.race([c.cells('Second', 'A1:D3'), soon()])
    expect(got).toEqual({
      sheet: 'Second', range: 'A1:D3', truncated: false,
      cells: [{ ref: 'A1', text: 'a1' }, { ref: 'C1', text: 'c1' }, { ref: 'A3', text: 'x\ty\nz' }, { ref: 'D3', text: 'c3 "q"' }],
    })
    expect(view.copy).toHaveBeenCalledTimes(1)
    expect(view.copy).toHaveBeenCalledWith('1', 0, one([0, 2], [0, 3]))
    expect(doc.copy).not.toHaveBeenCalled()
  })

  it('a TSV of the wrong shape is not-ready, never shifted refs', async () => {
    const { doc, view } = fakeDoc()
    view.copy.mockImplementation(async () => tsvOf([['a1', 'c1']]))
    const { c } = await mount(doc)
    expect(await c.cells('Second', 'A1:D3')).toMatchObject({ error: 'not-ready' })
  })

  it('the viewGen moving during the copy is not-ready', async () => {
    const { doc, view } = fakeDoc()
    const gate = deferred<string>()
    view.copy.mockImplementation(() => gate.promise)
    const { c } = await mount(doc)
    const pending = c.cells('First', 'A1:B2')
    await waitFor(() => expect(view.copy).toHaveBeenCalled())
    act(() => { streamShellFor(asRemote(doc)).source.applyView({ sheetId: '0', viewGen: 3, change: { axis: 'col', index: 5, size: 90 } }) })
    gate.resolve(tsvOf([['a', 'b'], ['c', 'd']]))
    expect(await pending).toMatchObject({ error: 'not-ready' })
  })

  it('a range over CELLS_MAX visible cells is clipped to whole rows and truncated', async () => {
    const { doc, view } = fakeDoc({ layout: async (id) => wire(id, { used: { r0: 0, c0: 0, r1: 99_999, c1: 9 } }) })
    const rows = CELLS_MAX / 10
    view.copy.mockImplementation(async () => tsvOf(Array.from({ length: rows }, (_, r) => Array.from({ length: 10 }, (_, k) => (r === 0 && k === 0 ? 'top' : '')))))
    const { c } = await mount(doc)
    const got = await c.cells('First', 'A1:Z100000')
    expect(got).toMatchObject({ truncated: true, cells: [{ ref: 'A1', text: 'top' }] })
    expect(view.copy).toHaveBeenCalledWith('0', 0, one([0, rows - 1], [0, 9]))
  })

  it('copy off: text-unavailable without sending', async () => {
    const { doc, view } = fakeDoc({ copy: false })
    const { c } = await mount(doc)
    expect(await c.cells('First', 'A1')).toMatchObject({ error: 'text-unavailable' })
    expect(view.copy).not.toHaveBeenCalled()
  })

  it('no sheetView: cells and search are not-supported, nothing sent; outline and goTo work', async () => {
    const { doc } = fakeDoc({ sheetView: false })
    const { c } = await mount(doc)
    expect(await c.cells('First', 'A1')).toEqual({ error: 'not-supported', message: 'this stream does not serve sheet text' })
    expect(await c.search('x')).toEqual({ error: 'not-supported', message: 'this stream does not serve sheet text' })
    expect(doc.copy).not.toHaveBeenCalled()
    expect(doc.search).not.toHaveBeenCalled()
    expect(await c.outline()).toMatchObject({ sheets: ['First', 'Second'], copyAllowed: false })
    expect(await c.goTo({ sheet: 'Second' })).toMatchObject({ sheet: 'Second' })
  })

  it('search returns positions with sheet and cell and no snippet; showMatch reveals across sheets', async () => {
    const { doc, view } = fakeDoc()
    view.find.mockImplementation(async () => ({ hits: [{ sheetIndex: 1, row: 2, col: 0 }, { sheetIndex: 0, row: 0, col: 1 }], total: 2, truncated: false }))
    const { v, c } = await mount(doc)
    const got = await c.search('x')
    expect(got).toEqual({ query: 'x', total: 2, matches: [{ index: 0, page: 1, sheet: 'Second', cell: 'A3' }, { index: 1, page: 0, sheet: 'First', cell: 'B1' }] })
    expect(view.find).toHaveBeenCalledTimes(1)
    expect(await c.showMatch(1)).toEqual({ page: 0 })
    expect(v.getByRole('tab', { name: 'First' }).getAttribute('aria-selected')).toBe('true')
    expect(await c.showMatch(0)).toEqual({ page: 1 })
    expect(c.where()).toMatchObject({ sheet: 'Second' })
  })

  it('a sorted view is sorted-view, before any copy op', async () => {
    const { doc, view } = fakeDoc({ sortOps: true })
    const { c } = await mount(doc)
    const order: SheetOrder = {
      head: { sheetId: '0', viewGen: 2, counts: { visible: 40, total: 40 }, sort: { range: { r0: 0, r1: 2, c0: 0, c1: 0, header: 0, totals: 0 }, keys: [{ col: 0, order: 'desc' }] }, filterSummary: [] },
      bands: [{ r0: 0, r1: 2, sourceAtOffset: Uint32Array.from([2, 1, 0]) }], mask: null,
    }
    act(() => { streamShellFor(asRemote(doc)).source.applyOrder(order) })
    expect(await c.cells('First', 'A1:B3')).toEqual({ error: 'sorted-view', message: expect.stringContaining('clear the sort') })
    expect(view.copy).not.toHaveBeenCalled()
  })

  it('a document swapped during the copy is document-changed', async () => {
    const { doc, view } = fakeDoc()
    view.copy.mockImplementation(() => new Promise(() => {}))
    const { v, c, ref } = await mount(doc)
    const pending = c.cells('First', 'A1:B2')
    await waitFor(() => expect(view.copy).toHaveBeenCalled())
    const next = fakeDoc()
    v.rerender(<OfficeDoc ref={ref} document={asRemote(next.doc)} />)
    expect(await Promise.race([pending, soon()])).toMatchObject({ error: 'document-changed' })
    expect(next.view.copy).not.toHaveBeenCalled()
  })

  it('a document swapped while a never-shown sheet\'s layout loads is document-changed', async () => {
    const { doc, view } = fakeDoc({ layout: (id) => (id === '1' ? new Promise(() => {}) : Promise.resolve(wire(id))) })
    const { v, c, ref } = await mount(doc)
    const pending = c.cells('Second', 'A1:B2')
    await act(async () => { await new Promise((r) => setTimeout(r, 20)) })
    v.rerender(<OfficeDoc ref={ref} document={asRemote(fakeDoc().doc)} />)
    expect(await Promise.race([pending, soon()])).toMatchObject({ error: 'document-changed' })
    expect(view.copy).not.toHaveBeenCalled()
  })

  it('a sheet whose layout fails to load is not-ready, nothing sent', async () => {
    const { doc, view } = fakeDoc({ layout: (id) => (id === '1' ? Promise.reject(new StreamSessionError('layout-too-large' as never, 'too big')) : Promise.resolve(wire(id))) })
    const { c } = await mount(doc)
    expect(await Promise.race([c.cells('Second', 'A1:B2'), soon()])).toMatchObject({ error: 'not-ready' })
    expect(view.copy).not.toHaveBeenCalled()
  })

  it('copy turned off by a resume during the copy: text-unavailable, the text is not returned', async () => {
    const { doc, view } = fakeDoc()
    const gate = deferred<string>()
    view.copy.mockImplementation(() => gate.promise)
    const { c } = await mount(doc)
    const pending = c.cells('First', 'A1:B2')
    await waitFor(() => expect(view.copy).toHaveBeenCalled())
    doc.resume({ copy: false })
    gate.resolve(tsvOf([['a', 'b'], ['c', 'd']]))
    expect(await pending).toMatchObject({ error: 'text-unavailable' })
  })

  it('the copy op\'s refusals map to the controller\'s codes; a closed session is document-changed', async () => {
    const { doc, view } = fakeDoc()
    const { c } = await mount(doc)
    const cases: Array<[string, string]> = [['copy-too-large', 'too-large'], ['copy-quota-exhausted', 'quota-exhausted'], ['rate-limited', 'rate-limited'], ['session-rotated', 'not-ready'], ['text-unavailable', 'text-unavailable'], ['closed', 'document-changed']]
    for (const [code, error] of cases) {
      view.copy.mockImplementationOnce(async () => { throw new StreamSessionError(code as never, code) })
      expect(await c.cells('First', 'A1')).toMatchObject({ error })
    }
  })

  it('fix round 1 I1: copy permission is read live from the manifest, without waiting for a re-render', async () => {
    const { doc, view } = fakeDoc({ copy: false })
    view.copy.mockImplementation(async () => tsvOf([['a', 'b']]))
    const { c } = await mount(doc)
    // A resume replaced the manifest; its listeners have not run, so nothing re-rendered.
    doc.manifest = { ...doc.manifest, can: { ...doc.manifest.can, copy: true } }
    expect(await c.outline()).toMatchObject({ copyAllowed: true })
    expect(await c.cells('First', 'A1:B1')).toMatchObject({ cells: [{ ref: 'A1', text: 'a' }, { ref: 'B1', text: 'b' }] })
    const gate = deferred<string>()
    view.copy.mockImplementation(() => gate.promise)
    const pending = c.cells('First', 'A1:B1')
    await waitFor(() => expect(view.copy).toHaveBeenCalledTimes(2))
    doc.manifest = { ...doc.manifest, can: { ...doc.manifest.can, copy: false } }
    gate.resolve(tsvOf([['a', 'b']]))
    expect(await pending).toMatchObject({ error: 'text-unavailable' })
    expect(await c.cells('First', 'A1')).toMatchObject({ error: 'text-unavailable' })
    expect(view.copy).toHaveBeenCalledTimes(2)
  })

  it('fix round 1 A: a filter applied just before cells, before any re-render: the filtered view\'s refs, never shifted ones', async () => {
    const { doc, view } = fakeDoc({ sortOps: true })
    view.copy.mockImplementation(async (_id, _gen, sel) => {
      const [r0, r1] = sel.ranges[0]!.rows[0]!
      // The server's view at viewGen 2: row 2 (source row 1) hidden by the filter.
      return tsvOf(Array.from({ length: r1 - r0 + 1 }, (_, i) => r0 + i).filter((r) => r !== 1).map((r) => [`A${r + 1}`, `B${r + 1}`]))
    })
    const { c } = await mount(doc)
    const order: SheetOrder = {
      head: { sheetId: '0', viewGen: 2, counts: { visible: 39, total: 40 }, sort: null, filterSummary: [{ col: 0, kind: 'values' }], filterRange: { r0: 0, r1: 2, c0: 0, c1: 1, header: 0, totals: 0 } },
      bands: [], mask: { r0: 0, r1: 2, words: Uint32Array.from([0b101]) },
    }
    // Not inside act: the viewer has not re-rendered when the call reads the view.
    streamShellFor(asRemote(doc)).source.applyOrder(order)
    const got = await c.cells('First', 'A1:B3')
    expect(view.copy).toHaveBeenCalledWith('0', 2, one([0, 2], [0, 1]))
    expect(got).toEqual({ sheet: 'First', range: 'A1:B3', truncated: false, cells: [{ ref: 'A1', text: 'A1' }, { ref: 'B1', text: 'B1' }, { ref: 'A3', text: 'A3' }, { ref: 'B3', text: 'B3' }] })
  })
})

describe('final review fix wave on a tiles-mode stream', { timeout: 30_000 }, () => {
  it('I2: search then clearSearch in the same tick: the search is search-changed and the find bar stays empty', async () => {
    const { doc, view } = fakeDoc()
    view.find.mockImplementation(async () => ({ hits: [{ sheetIndex: 0, row: 0, col: 1 }], total: 1, truncated: false }))
    const { v, c } = await mount(doc)
    const p = c.search('x')
    c.clearSearch()
    expect(await p).toMatchObject({ error: 'search-changed' })
    await act(async () => {})
    const box = v.queryByLabelText('Search document') as HTMLInputElement | null
    expect(box?.value ?? '').toBe('')
    expect(view.find).not.toHaveBeenCalled()
  })

  it('Minor 2: the session ending emits one document event; calls then say the session ended', async () => {
    const { doc, view } = fakeDoc()
    const { c, events } = await mount(doc)
    await doc.end(new StreamSessionError('revoked'))
    await act(async () => {})
    expect(events).toEqual([{ type: 'document', source: 'user' }])
    const ended = { error: 'document-changed', message: 'the stream session ended; the host must reopen the document' }
    for (const got of [await c.outline(), await c.goTo({ sheet: 1 }), await c.cells('First', 'A1'), await c.search('x'), await c.showMatch(0)]) expect(got).toEqual(ended)
    expect(view.copy).not.toHaveBeenCalled()
    expect(view.find).not.toHaveBeenCalled()
    expect(events).toHaveLength(1)
  })

  it('Minor 2: a cells call in flight when the session ends says the session ended', async () => {
    const { doc, view } = fakeDoc()
    view.copy.mockImplementation(() => new Promise(() => {}))
    const { c } = await mount(doc)
    const pending = c.cells('First', 'A1:B2')
    await waitFor(() => expect(view.copy).toHaveBeenCalled())
    await doc.end(new StreamSessionError('revoked'))
    expect(await Promise.race([pending, soon()])).toEqual({ error: 'document-changed', message: 'the stream session ended; the host must reopen the document' })
  })

  it('Minor 2: under StrictMode, mounting emits nothing and the end emits one document event', async () => {
    const { doc } = fakeDoc()
    const ref = createRef<OfficeViewerHandle>()
    render(<StrictMode><OfficeDoc ref={ref} document={asRemote(doc)} /></StrictMode>)
    const c = await ref.current!.controller()
    await waitFor(async () => expect(await c.outline()).not.toHaveProperty('error'), { timeout: 20_000 })
    const events: ViewerEvent[] = []
    c.on((e) => events.push(e))
    await act(async () => {})
    expect(await c.goTo({ sheet: 1 })).toMatchObject({ sheet: 'Second' })
    expect(events).toEqual([{ type: 'navigate', page: 1, source: 'controller' }])
    await doc.end(new StreamSessionError('revoked'))
    await act(async () => {})
    expect(events).toEqual([{ type: 'navigate', page: 1, source: 'controller' }, { type: 'document', source: 'user' }])
  })

  it('browser-run B: a viewer mounted over a stream already ended gives one document event and the ended message', async () => {
    const a = fakeDoc(), b = fakeDoc()
    const { v, c, ref, events } = await mount(a.doc)
    await a.doc.end(new StreamSessionError('revoked'))
    await act(async () => {})
    v.rerender(<OfficeDoc ref={ref} document={asRemote(b.doc)} />)
    await waitFor(async () => expect(await c.outline()).not.toHaveProperty('error'), { timeout: 20_000 })
    expect(events).toEqual([{ type: 'document', source: 'user' }, { type: 'document', source: 'user' }])
    v.rerender(<OfficeDoc ref={ref} document={asRemote(a.doc)} />)
    const ended = { error: 'document-changed', message: 'the stream session ended; the host must reopen the document' }
    await waitFor(() => expect(events).toHaveLength(3), { timeout: 20_000 })
    expect(await c.outline()).toEqual(ended)
    expect(await c.cells('First', 'A1')).toEqual(ended)
    await act(async () => { await new Promise((r) => setTimeout(r, 50)) })
    expect(events).toEqual([{ type: 'document', source: 'user' }, { type: 'document', source: 'user' }, { type: 'document', source: 'user' }])
  })

  it('Minor 9: a range entirely outside the used extent: no copy op, no cells, not truncated', async () => {
    const { doc, view } = fakeDoc()
    const { c } = await mount(doc)
    expect(await c.cells('First', 'Z100:AB120')).toEqual({ sheet: 'First', range: 'Z100:AB120', cells: [], truncated: false })
    expect(view.copy).not.toHaveBeenCalled()
  })
})

describe('Codex round 1 on a tiles-mode stream', { timeout: 30_000 }, () => {
  it('F1: a copy-enabled stream under allowCopy={false}: outline says no copy, cells is text-unavailable, no copy op', async () => {
    const { doc, view } = fakeDoc()
    view.copy.mockImplementation(async () => tsvOf([['a', 'b']]))
    const ref = createRef<OfficeViewerHandle>()
    render(<OfficeDoc ref={ref} document={asRemote(doc)} allowCopy={false} />)
    const c = await ref.current!.controller()
    await waitFor(async () => expect(await c.outline()).not.toHaveProperty('error'), { timeout: 20_000 })
    expect(await c.outline()).toMatchObject({ copyAllowed: false })
    expect(await c.cells('First', 'A1:B1')).toMatchObject({ error: 'text-unavailable' })
    expect(view.copy).not.toHaveBeenCalled()
  })

  it('F1: the host turning allowCopy off during a cells copy: text-unavailable, the text is not returned', async () => {
    const { doc, view } = fakeDoc()
    const gate = deferred<string>()
    view.copy.mockImplementation(() => gate.promise)
    const { v, c, ref } = await mount(doc)
    const pending = c.cells('First', 'A1:B2')
    await waitFor(() => expect(view.copy).toHaveBeenCalled())
    v.rerender(<OfficeDoc ref={ref} document={asRemote(doc)} allowCopy={false} />)
    gate.resolve(tsvOf([['secret', 'b'], ['c', 'd']]))
    const got = await pending
    expect(got).toMatchObject({ error: 'text-unavailable' })
    expect(JSON.stringify(got)).not.toContain('secret')
  })

  it('F6: a never-shown sheet whose layout failed: a later cells call asks for the layout again and reads', async () => {
    const ok = { v: false }
    const { doc, view, sheets } = fakeDoc({ layout: (id) => (id === '1' && !ok.v ? Promise.reject(new StreamSessionError('layout-failed' as never, 'transient')) : Promise.resolve(wire(id))) })
    view.copy.mockImplementation(async () => tsvOf([['a1', 'c1'], ['', '']]))
    const { c } = await mount(doc)
    expect(await Promise.race([c.cells('Second', 'A1:C3'), soon()])).toMatchObject({ error: 'not-ready' })
    expect(view.copy).not.toHaveBeenCalled()
    ok.v = true
    expect(await Promise.race([c.cells('Second', 'A1:C3'), soon()])).toMatchObject({ sheet: 'Second', cells: [{ ref: 'A1', text: 'a1' }, { ref: 'C1', text: 'c1' }] })
    expect(sheets.layout.mock.calls.filter(([id]) => id === '1').length).toBe(2)
  })

  it('F6: a layout still failing: one new request per call, then not-ready (no request loop)', async () => {
    const { doc, view, sheets } = fakeDoc({ layout: (id) => (id === '1' ? Promise.reject(new StreamSessionError('layout-failed' as never, 'down')) : Promise.resolve(wire(id))) })
    const { c } = await mount(doc)
    expect(await Promise.race([c.cells('Second', 'A1:B2'), soon()])).toMatchObject({ error: 'not-ready' })
    expect(await Promise.race([c.cells('Second', 'A1:B2'), soon()])).toMatchObject({ error: 'not-ready' })
    expect(sheets.layout.mock.calls.filter(([id]) => id === '1').length).toBe(2)
    expect(view.copy).not.toHaveBeenCalled()
  })
})

describe('Codex round 1 on a tiles-mode stream: a controller query does not follow the document (F4)', { timeout: 30_000 }, () => {
  it('a settled controller search on A, then the host swaps to B: B is never searched and its find box is empty', async () => {
    const a = fakeDoc(), b = fakeDoc()
    a.view.find.mockImplementation(async () => ({ hits: [{ sheetIndex: 0, row: 0, col: 1 }], total: 1, truncated: false }))
    const { v, c, ref } = await mount(a.doc)
    expect(await c.search('x')).toMatchObject({ total: 1 })
    v.rerender(<OfficeDoc ref={ref} document={asRemote(b.doc)} />)
    await waitFor(async () => expect(await c.outline()).not.toHaveProperty('error'), { timeout: 20_000 })
    await act(async () => { await new Promise((r) => setTimeout(r, 500)) })
    expect(b.view.find).not.toHaveBeenCalled()
    const box = v.queryByLabelText('Search document') as HTMLInputElement | null
    expect(box?.value ?? '').toBe('')
  })
})

describe('Codex round 2 on a tiles-mode stream', { timeout: 30_000 }, () => {
  it('Important 1: the host turning allowCopy off while a never-shown sheet\'s layout loads: text-unavailable, no copy op', async () => {
    const gate = deferred<StreamSheetLayout>()
    const { doc, view } = fakeDoc({ layout: (id) => (id === '1' ? gate.promise : Promise.resolve(wire(id))) })
    view.copy.mockImplementation(async () => tsvOf([['a', 'b'], ['c', 'd']]))
    const { v, c, ref } = await mount(doc)
    const pending = c.cells('Second', 'A1:C3')
    await waitFor(() => expect(doc.sheets.layout).toHaveBeenCalledWith('1', expect.anything()))
    v.rerender(<OfficeDoc ref={ref} document={asRemote(doc)} allowCopy={false} />)
    await act(async () => { gate.resolve(wire('1')) })
    expect(await pending).toMatchObject({ error: 'text-unavailable' })
    expect(view.copy).not.toHaveBeenCalled()
  })

  it('Important 1: the server turning copy off (no re-render) while the layout loads: text-unavailable, no copy op', async () => {
    const gate = deferred<StreamSheetLayout>()
    const { doc, view } = fakeDoc({ layout: (id) => (id === '1' ? gate.promise : Promise.resolve(wire(id))) })
    const { c } = await mount(doc)
    const pending = c.cells('Second', 'A1:C3')
    await waitFor(() => expect(doc.sheets.layout).toHaveBeenCalledWith('1', expect.anything()))
    doc.manifest = { ...doc.manifest, can: { ...doc.manifest.can, copy: false } }
    await act(async () => { gate.resolve(wire('1')) })
    expect(await pending).toMatchObject({ error: 'text-unavailable' })
    expect(view.copy).not.toHaveBeenCalled()
  })
})
