import { describe, test, expect, vi, beforeEach, afterEach } from 'vitest'
import { render, waitFor, fireEvent, act, type RenderResult } from '@testing-library/react'
import { createRef, useLayoutEffect } from 'react'
import { OfficeDoc } from '../src/components/OfficeDoc'
import { showLoader, type OfficeViewerHandle, type PresentPlatform } from '../src/components/present'
import { sessionDeps, type SessionController } from '../src/slideshow/player/session'
import { ManualClock } from '../src/slideshow/clock'
import type { Stage } from '../src/slideshow/player/stage'
import type { ViewerController, ViewerEvent } from '../src/components/controller/types'
import { OfficePackage } from '../src/core/zip'
import { parseDocx } from '../src/docx/parse'
import { parseXlsx } from '../src/xlsx/parse'
import { parsePptx } from '../src/pptx/parse'
import { buildDocx, buildPptxDeck, buildXlsx } from '../src/testdata/ooxml-builders'
import { buildTextIndex, findMatches } from '../src/core/search'
import { textForRange } from '../src/core/selection'
import { pageOffsets } from '../src/components/scrollPan'
import type { DocxDocument } from '../src/docx/types'
import { docxModel, fakePaintables, mockViewerLayout, type FakePage } from './helpers/paged-viewer'
import { colName, repeat, xlsxBytes } from './helpers/xlsx-package'
import { FIRST_PAINT_TEST, FIRST_PAINT_WAIT } from './helpers/viewer-timing'
import type { XlsxDocument } from '../src/xlsx/types'

// Synthetic pages when `h.pages` is set; the real painter otherwise. `gate`
// holds every getPaintables call until it settles.
const h = vi.hoisted(() => ({ pages: null as FakePage[] | null, gate: null as Promise<void> | null, onFind: null as ((query: string) => void) | null, showIndex: null as ((read: (...a: unknown[]) => Promise<unknown>, ...args: unknown[]) => Promise<unknown>) | null }))
vi.mock('../src/core/search', async (importOriginal) => {
  const m = await importOriginal<typeof import('../src/core/search')>()
  return { ...m, findMatches: (...args: Parameters<typeof m.findMatches>) => { h.onFind?.(args[1]); return m.findMatches(...args) } }
})
// With h.showIndex set, the controller's hidden-slide read (readShowIndex) goes through it.
vi.mock('../src/slideshow/read/deck', async (importOriginal) => {
  const m = await importOriginal<typeof import('../src/slideshow/read/deck')>()
  return { ...m, readShowIndex: (...args: Parameters<typeof m.readShowIndex>) => (h.showIndex ? h.showIndex(m.readShowIndex as unknown as (...a: unknown[]) => Promise<unknown>, ...(args as unknown[])) : m.readShowIndex(...args)) }
})
vi.mock('../src/render/paint', async (importOriginal) => {
  const m = await importOriginal<typeof import('../src/render/paint')>()
  const { fakePaintables: fake } = await import('./helpers/paged-viewer')
  return {
    ...m,
    getPaintables: (doc: never, opts: never) => {
      if (!h.pages) return m.getPaintables(doc, opts)
      const pages = h.pages
      return h.gate ? h.gate.then(() => fake(pages)) : Promise.resolve(fake(pages))
    },
  }
})

const PAD = 16
const size = { width: 1000, height: 800 }
// 24 + 1 "beta" hits: page 1 carries 24, page 3 one.
const PAGES: FakePage[] = [
  { w: 600, h: 800, text: `alpha ${'beta '.repeat(24).trim()}` },
  { w: 600, h: 800, text: 'gamma delta' },
  { w: 600, h: 800, text: 'beta omega' },
]
const offsets = pageOffsets(PAGES.map((p) => ({ widthPx: p.w, heightPx: p.h })), 600, 16)

let restoreLayout: () => void
beforeEach(() => {
  h.pages = PAGES
  h.gate = null
  h.onFind = null
  h.showIndex = null
  restoreLayout = mockViewerLayout(size)
})
afterEach(() => { restoreLayout() })

type Mounted = RenderResult & { region: HTMLElement; c: ViewerController; ref: React.RefObject<OfficeViewerHandle | null> }

async function mount(props: Record<string, unknown> = {}): Promise<Mounted> {
  const ref = createRef<OfficeViewerHandle>()
  const ui = render(<OfficeDoc ref={ref} document={docxModel(['x'])} {...props} />)
  await waitFor(() => expect(ui.container.querySelectorAll('canvas').length).toBe(h.pages!.length))
  const c = await ref.current!.controller()
  return { ...ui, region: ui.getByRole('region', { name: 'Document viewer' }), c, ref }
}
const frame = () => act(() => new Promise<void>((resolve) => requestAnimationFrame(() => resolve())))
async function withTrackingFrames(ui: RenderResult, check: () => Promise<void>) {
  // The chrome installs tracking in an effect. Drain its initial frame, then
  // drive the tracking frames inside act, before goTo's settle deadline.
  await ui.findByRole('searchbox', {}, FIRST_PAINT_WAIT)
  await frame()
  vi.useFakeTimers({ toFake: ['requestAnimationFrame', 'cancelAnimationFrame', 'Date', 'setTimeout', 'clearTimeout'] })
  try {
    await check()
  } finally {
    vi.useRealTimers()
  }
}
async function expectNavigation(ui: RenderResult, c: ViewerController, region: HTMLElement, events: ViewerEvent[]) {
  await withTrackingFrames(ui, async () => {
    const move = c.goTo({ page: 1 })
    await act(async () => { await vi.advanceTimersByTimeAsync(16) })
    expect(region.scrollTop).toBe(PAD + offsets.top[1])
    expect(events).toContainEqual({ type: 'navigate', page: 1, source: 'controller' })
    expect(await move).toMatchObject({ page: 1 })
    region.scrollTop = PAD + offsets.top[2]
    fireEvent.scroll(region)
    await act(async () => { await vi.advanceTimersByTimeAsync(16) })
    expect(events).toContainEqual({ type: 'navigate', page: 2, source: 'user' })
  })
}
async function scrollTo(region: HTMLElement, top: number) {
  region.scrollTop = top
  fireEvent.scroll(region)
  await frame()
}
const indexOf = () => buildTextIndex(fakePaintables(PAGES))

describe('the viewer handle controller()', () => {
  test('the handle exposes controller() resolving to a controller for a docx', async () => {
    h.pages = null
    const doc = await parseDocx(await OfficePackage.load(await buildDocx([{ runs: [{ text: 'alpha beta' }] }])))
    const ref = createRef<OfficeViewerHandle>()
    const utils = render(<OfficeDoc ref={ref} document={doc} />)
    await waitFor(() => expect(ref.current).toBeTruthy())
    const controller = await ref.current!.controller()
    expect(typeof controller.outline).toBe('function')
    utils.unmount()
  })

  test('controller() on an interactive sheet resolves the sheet controller (tests/sheet-controller.test.tsx)', FIRST_PAINT_TEST, async () => {
    h.pages = null
    const book = await parseXlsx(await OfficePackage.load(await buildXlsx([{ name: 'S1', rows: [{ r: 1, cells: [{ ref: 'A1', v: 'x' }] }] }])))
    const ref = createRef<OfficeViewerHandle>()
    const utils = render(<OfficeDoc ref={ref} document={book} interactiveSheets />)
    await waitFor(() => expect(ref.current).toBeTruthy())
    // The first interactive mount of this file: a call made while the lazy viewer chunk is still loading answers
    // not-ready after the controller's own 2 s, which a cold start can pass. Wait for the first paint, as
    // tests/sheet-controller.test.tsx does.
    await waitFor(() => expect(utils.getAllByRole('gridcell').length).toBeGreaterThan(0), FIRST_PAINT_WAIT)
    const controller = await ref.current!.controller()
    expect(await controller.outline()).toMatchObject({ kind: 'sheets', sheets: ['S1'] })
    utils.unmount()
  })
})

function headingDoc(): DocxDocument {
  const doc = docxModel(['Intro', 'Body text', 'Detail', 'Body level'])
  const paras = doc.sections[0].blocks.map((b) => (b as { paragraph: { outlineLevel?: number } }).paragraph)
  paras[0].outlineLevel = 0
  paras[2].outlineLevel = 1
  // Level 9 is Word's "Body Text" outline level, not a heading.
  paras[3].outlineLevel = 9
  return doc
}

describe('legacy controller subscription', () => {
  test('on() before the viewer has published its bridge still delivers events once it does', async () => {
    const { createLegacyController } = await import('../src/components/controller/legacy')
    type Bridge = import('../src/components/controller/bridge').LegacyBridge
    const viewerListeners = new Set<() => void>()
    const subscribe = (fn: () => void) => (viewerListeners.add(fn), () => { viewerListeners.delete(fn) })
    const ref: { current: Bridge | null } = { current: null }
    const c = createLegacyController(ref, subscribe)
    const events: ViewerEvent[] = []
    c.on((e) => events.push(e))
    let query = '', matches: never[] = [], page = 0
    const bridge = (): Bridge => ({
      epoch: 1, document: docxModel(['x']), copyAllowed: () => true, pageCount: () => 3, current: () => page, viewPage: () => page, tracking: () => true,
      goTo: () => {}, ensureIndex: () => Promise.reject(new Error('unused')), query: () => query, caseSensitive: () => false,
      setQuery: () => {}, matches: () => matches, setActive: () => {}, matchInView: () => false, show: () => null, subscribe,
    })
    // The viewer publishes its first bridge, then the person scrolls and searches.
    ref.current = bridge()
    viewerListeners.forEach((fn) => fn())
    page = 2
    ref.current = bridge()
    viewerListeners.forEach((fn) => fn())
    query = 'gamma'; matches = [{}] as never[]
    ref.current = bridge()
    viewerListeners.forEach((fn) => fn())
    expect(events).toEqual([
      { type: 'navigate', page: 2, source: 'user' },
      { type: 'search', query: 'gamma', total: 1, source: 'user' },
    ])
  })
})

/** A hand-made legacy bridge over PAGES whose state the test drives: `set` republishes it (a commit). */
async function legacyStub() {
  const { createLegacyController } = await import('../src/components/controller/legacy')
  type Bridge = import('../src/components/controller/bridge').LegacyBridge
  const viewerListeners = new Set<() => void>()
  const subscribe = (fn: () => void) => (viewerListeners.add(fn), () => { viewerListeners.delete(fn) })
  const index = indexOf()
  // `view` is where the scroll position is (viewPage); `page` is what tracking has reported (current).
  const state = { query: '', matches: [] as ReturnType<typeof findMatches>, page: 0, view: undefined as number | undefined, inView: true }
  const ref: { current: Bridge | null } = { current: null }
  const setQuery = vi.fn((q: string) => { state.query = q })
  const goTo = vi.fn()
  const setActive = vi.fn()
  const make = (): Bridge => ({
    epoch: 1, document: docxModel(['x']), copyAllowed: () => true, pageCount: () => 3, current: () => state.page, viewPage: () => state.view ?? state.page, tracking: () => true,
    goTo, ensureIndex: async () => index, query: () => state.query, caseSensitive: () => false,
    setQuery, matches: () => state.matches, setActive, matchInView: () => state.inView, show: () => null, subscribe,
  })
  ref.current = make()
  const set = (next: Partial<typeof state>) => { act(() => { Object.assign(state, next); ref.current = make(); viewerListeners.forEach((fn) => fn()) }) }
  return { c: createLegacyController(ref, subscribe), set, setQuery, goTo, setActive, index, ref, viewerListeners, state }
}

describe('legacy controller races (stub bridge)', () => {
  test('a search that loses to the person\'s query leaves a concurrent goTo\'s page change the controller\'s', async () => {
    const { c, set, setQuery, goTo } = await legacyStub()
    const events: ViewerEvent[] = []
    c.on((e) => events.push(e))
    const searching = c.search('omega')
    await waitFor(() => expect(setQuery).toHaveBeenCalledWith('omega', false))
    set({})
    const moving = c.goTo({ page: 1 })
    await waitFor(() => expect(goTo).toHaveBeenCalledWith(1))
    set({ query: 'gamma' })
    expect(await searching).toMatchObject({ error: 'search-changed' })
    set({ page: 1 })
    expect(await moving).toMatchObject({ page: 1 })
    expect(events.filter((e) => e.type === 'navigate')).toEqual([{ type: 'navigate', page: 1, source: 'controller' }])
  })
})

/** Real time, past the controller's 250 ms settle wait and well inside its 2 s ready wait. */
const SLOW_MS = 600
const pause = (ms: number) => new Promise<void>((resolve) => setTimeout(resolve, ms))

describe('legacy controller on a slow viewer (stub bridge)', () => {
  test('a late report belongs to the pending goTo, but a later visit belongs to the user', async () => {
    const { c, set, state, goTo } = await legacyStub()
    const events: ViewerEvent[] = []
    c.on(e => events.push(e))
    vi.useFakeTimers()
    try {
      const moving = c.goTo({ page: 2 })
      await vi.advanceTimersByTimeAsync(0)
      expect(goTo).toHaveBeenCalledWith(2)
      state.view = 2
      await vi.advanceTimersByTimeAsync(1200)
      set({ page: 1 }) // Only the requested page can belong to the late move.
      set({ page: 2 })
      expect(await moving).toMatchObject({ page: 2 })
      set({ page: 1 })
      set({ page: 2 })
      expect(events.filter(e => e.type === 'navigate')).toEqual([
        { type: 'navigate', page: 1, source: 'user' },
        { type: 'navigate', page: 2, source: 'controller' },
        { type: 'navigate', page: 1, source: 'user' },
        { type: 'navigate', page: 2, source: 'user' },
      ])
    } finally { vi.useRealTimers() }
  })

  test('goTo waits for a move the view has made and not yet reported', async () => {
    const { c, set, state } = await legacyStub()
    const moving = c.goTo({ page: 2 })
    state.view = 2
    await pause(SLOW_MS)
    set({ page: 2 })
    expect(await moving).toMatchObject({ page: 2 })
  })

  test('goTo on a view that did not move answers not-moved without the long wait', async () => {
    const { c } = await legacyStub()
    const started = Date.now()
    expect(await c.goTo({ page: 2 })).toMatchObject({ error: 'not-moved' })
    expect(Date.now() - started).toBeLessThan(1500)
  })

  const searched = async () => {
    const stub = await legacyStub()
    const searching = stub.c.search('omega')
    await waitFor(() => expect(stub.setQuery).toHaveBeenCalledWith('omega', false))
    stub.set({ query: 'omega', matches: findMatches(await stub.index, 'omega') })
    expect(await searching).toMatchObject({ total: 1 })
    stub.state.inView = false
    return stub
  }

  test('showMatch waits for a viewer that has not committed yet', async () => {
    const { c, set } = await searched()
    const showing = c.showMatch(0)
    await pause(SLOW_MS)
    set({ inView: true })
    expect(await showing).toEqual({ page: 2 })
  })

  test('showMatch on a viewer that committed without showing the match answers not-moved without the long wait', async () => {
    const { c, set, setActive } = await searched()
    const started = Date.now()
    const showing = c.showMatch(0)
    await waitFor(() => expect(setActive).toHaveBeenCalledWith(0))
    set({})
    expect(await showing).toMatchObject({ error: 'not-moved' })
    expect(Date.now() - started).toBeLessThan(1500)
  })
})

describe('legacy controller search readiness (stub bridge)', () => {
  test('the person commits a query before search resumes: search-changed, nothing written', async () => {
    const { c, set, setQuery } = await legacyStub()
    const pending = c.search('agent')
    set({ query: 'person' })
    expect(await pending).toMatchObject({ error: 'search-changed', message: expect.stringContaining('person') })
    expect(setQuery).not.toHaveBeenCalled()
  })
})

describe('legacy controller', () => {
  test('outline of a docx', async () => {
    h.pages = [{ w: 600, h: 800 }]
    const ui = await mount({ document: headingDoc() })
    expect(await ui.c.outline()).toEqual({
      kind: 'document', count: 1,
      headings: [{ level: 1, text: 'Intro' }, { level: 2, text: 'Detail' }],
      copyAllowed: true,
    })
    ui.unmount()
  })

  test('outline of a pptx', async () => {
    h.pages = [{ w: 960, h: 540 }, { w: 960, h: 540 }, { w: 960, h: 540 }]
    const box = { off: ['457200', '274638'] as [string, string], ext: ['8229600', '1143000'] as [string, string] }
    const deck = await parsePptx(await OfficePackage.load(await buildPptxDeck({
      slides: [
        { shapes: [{ ...box, placeholder: { type: 'ctrTitle' }, paragraphs: [{ runs: [{ text: 'Welcome' }] }] }] },
        { shapes: [{ ...box, id: 3, paragraphs: [{ runs: [{ text: 'not a title' }] }] }] },
        { shapes: [{ ...box, placeholder: { type: 'title' }, paragraphs: [{ runs: [{ text: 'Agenda' }, { text: ' today' }] }] }] },
      ],
    })))
    const ui = await mount({ document: deck })
    expect(await ui.c.outline()).toEqual({
      kind: 'slides', count: 3,
      titles: [{ slide: 0, text: 'Welcome' }, { slide: 2, text: 'Agenda today' }],
      hidden: [],
      copyAllowed: true,
    })
    ui.unmount()
  })

  test('outline with allowCopy=false omits titles and headings', async () => {
    h.pages = [{ w: 600, h: 800 }]
    const ui = await mount({ document: headingDoc(), allowCopy: false })
    expect(await ui.c.outline()).toEqual({ kind: 'document', count: 1, copyAllowed: false })
    ui.unmount()
  })

  test('text of page 2', FIRST_PAINT_TEST, async () => {
    const ui = await mount()
    const index = await indexOf()
    const lines = index.pages[1].lines
    const expected = textForRange(index, {
      start: { pageIndex: 1, lineIndex: 0, charIndex: 0 },
      end: { pageIndex: 1, lineIndex: lines.length - 1, charIndex: lines[lines.length - 1].text.length },
    })
    expect(expected).toContain('gamma delta')
    const before = ui.region.scrollTop
    expect(await ui.c.text({ page: 1 })).toEqual({ text: expected })
    expect(await ui.c.text({ page: 1 }, { reveal: false })).toEqual({ text: expected })
    expect(ui.region.scrollTop).toBe(before)
    await withTrackingFrames(ui, async () => {
      const reveal = ui.c.text({ page: 1 }, { reveal: true })
      await act(async () => { await vi.advanceTimersByTimeAsync(16) })
      expect(await reveal).toEqual({ text: expected })
    })
    expect(ui.region.scrollTop).toBe(PAD + offsets.top[1])
    expect(await ui.c.text({ page: 3 })).toMatchObject({ error: 'no-such-page' })
    ui.unmount()
  })

  test('text with allowCopy=false', async () => {
    const ui = await mount({ allowCopy: false })
    expect(await ui.c.text({ page: 0 })).toMatchObject({ error: 'text-unavailable' })
    ui.unmount()
  })

  test('search sets the visible find state', FIRST_PAINT_TEST, async () => {
    const ui = await mount()
    const result = await ui.c.search('beta')
    expect((await ui.findByRole('searchbox', {}, FIRST_PAINT_WAIT) as HTMLInputElement).value).toBe('beta')
    const total = findMatches(await indexOf(), 'beta').length
    expect(total).toBe(25)
    if ('error' in result) throw new Error(result.message)
    expect(result.query).toBe('beta')
    expect(result.total).toBe(total)
    expect(result.matches).toHaveLength(20)
    expect(result.matches.map((m) => m.index)).toEqual([...Array(20).keys()])
    for (const m of result.matches) {
      expect(m.page).toBe(0)
      expect(m.snippet!.length).toBeLessThanOrEqual(80)
      expect(m.snippet).toContain('beta')
    }
    await waitFor(() => expect(ui.getByTestId('officeview-search-status').textContent).toBe('1 of 25'))
    const all = await ui.c.search('beta', { limit: 30 })
    if ('error' in all) throw new Error(all.message)
    expect(all.matches).toHaveLength(25)
    expect(all.matches[24]).toMatchObject({ index: 24, page: 2, snippet: 'beta omega' })
    ui.unmount()
  })

  test('search with allowCopy=false has no snippets', async () => {
    const ui = await mount({ allowCopy: false })
    const result = await ui.c.search('beta')
    if ('error' in result) throw new Error(result.message)
    expect(result.total).toBe(25)
    for (const m of result.matches) expect('snippet' in m).toBe(false)
    ui.unmount()
  })

  test('empty query', FIRST_PAINT_TEST, async () => {
    const ui = await mount()
    const box = await ui.findByRole('searchbox', {}, FIRST_PAINT_WAIT) as HTMLInputElement
    fireEvent.change(box, { target: { value: 'gamma' } })
    await waitFor(() => expect(ui.getByTestId('officeview-search-status').textContent).toBe('1 of 1'))
    expect(await ui.c.search('  ')).toMatchObject({ error: 'empty-query' })
    expect(box.value).toBe('gamma')
    expect(ui.getByTestId('officeview-search-status').textContent).toBe('1 of 1')
    ui.unmount()
  })

  test('showMatch(n) with the toolbar hidden', async () => {
    const ui = await mount({ showToolbar: false })
    const result = await ui.c.search('beta')
    if ('error' in result) throw new Error(result.message)
    expect(ui.region.scrollTop).toBe(0)
    const last = findMatches(await indexOf(), 'beta')[24]
    expect(await ui.c.showMatch(24)).toEqual({ page: 2 })
    const y = offsets.top[2] + last.rects[0].y
    await waitFor(() => expect(ui.region.scrollTop).toBe(PAD + Math.max(offsets.top[2], y - size.height / 3)))
    const at = ui.region.scrollTop
    expect(await ui.c.showMatch(result.total)).toMatchObject({ error: 'no-such-match' })
    expect(await ui.c.showMatch(-1)).toMatchObject({ error: 'no-such-match' })
    expect(ui.region.scrollTop).toBe(at)
    ui.unmount()
  })

  test('showMatch after the person retyped the query', FIRST_PAINT_TEST, async () => {
    const ui = await mount()
    await ui.c.search('beta')
    const box = await ui.findByRole('searchbox', {}, FIRST_PAINT_WAIT) as HTMLInputElement
    fireEvent.change(box, { target: { value: 'omega' } })
    await waitFor(() => expect(ui.getByTestId('officeview-search-status').textContent).toBe('1 of 1'))
    expect(await ui.c.showMatch(3)).toMatchObject({ error: 'search-changed' })
    expect(ui.getByTestId('officeview-search-status').textContent).toBe('1 of 1')
    expect(box.value).toBe('omega')
    ui.unmount()
  })

  test('goTo', async () => {
    const ui = await mount()
    const moved = ui.c.goTo({ page: 2 })
    const result = await moved
    expect(ui.region.scrollTop).toBe(PAD + offsets.top[2])
    await scrollTo(ui.region, ui.region.scrollTop)
    expect(ui.c.where()).toEqual({ kind: 'document', page: 2, count: 3, presenting: false })
    expect(result).toMatchObject({ kind: 'document', count: 3, presenting: false })
    for (const page of [-1, 3]) expect(await ui.c.goTo({ page })).toMatchObject({ error: 'no-such-page' })
    expect(await ui.c.goTo({ sheet: 'x' })).toMatchObject({ error: 'not-a-spreadsheet' })
    expect(ui.region.scrollTop).toBe(PAD + offsets.top[2])
    ui.unmount()
  })

  test('events', FIRST_PAINT_TEST, async () => {
    const ui = await mount()
    const events: ViewerEvent[] = []
    const off = ui.c.on((e) => events.push(e))
    await expectNavigation(ui, ui.c, ui.region, events)
    fireEvent.change(ui.getByRole('searchbox'), { target: { value: 'omega' } })
    await waitFor(() => expect(events).toContainEqual({ type: 'search', query: 'omega', total: 1, source: 'user' }))
    await ui.c.search('gamma')
    await waitFor(() => expect(events).toContainEqual({ type: 'search', query: 'gamma', total: 1, source: 'controller' }))
    off()
    const seen = events.length
    await scrollTo(ui.region, 0)
    expect(events).toHaveLength(seen)
    ui.unmount()
  })

  test('clearSearch: its search event is the controller\'s; the person clearing later is the person\'s', FIRST_PAINT_TEST, async () => {
    const ui = await mount()
    const box = await ui.findByRole('searchbox', {}, FIRST_PAINT_WAIT) as HTMLInputElement
    const events: ViewerEvent[] = []
    ui.c.on((e) => events.push(e))
    await ui.c.search('gamma')
    act(() => ui.c.clearSearch())
    await waitFor(() => expect(events).toContainEqual({ type: 'search', query: '', total: 0, source: 'controller' }))
    // A clear of an empty query changes nothing, so it claims nothing.
    act(() => ui.c.clearSearch())
    fireEvent.change(box, { target: { value: 'omega' } })
    await waitFor(() => expect(events).toContainEqual({ type: 'search', query: 'omega', total: 1, source: 'user' }))
    fireEvent.change(box, { target: { value: '' } })
    await waitFor(() => expect(events.filter((e) => e.type === 'search' && e.query === '')).toHaveLength(2))
    expect(events.filter((e) => e.type === 'search')).toEqual([
      { type: 'search', query: 'gamma', total: 1, source: 'controller' },
      { type: 'search', query: '', total: 0, source: 'controller' },
      { type: 'search', query: 'omega', total: 1, source: 'user' },
      { type: 'search', query: '', total: 0, source: 'user' },
    ])
    ui.unmount()
  })

  test('unmount while a call waits for the viewer resolves document-changed at once', async () => {
    h.gate = new Promise<void>(() => {})
    const ref = createRef<OfficeViewerHandle>()
    const ui = render(<OfficeDoc ref={ref} document={docxModel(['x'])} />)
    await waitFor(() => expect(ref.current).toBeTruthy())
    const c = await ref.current!.controller()
    const started = Date.now()
    const pending = c.text({ page: 0 })
    ui.unmount()
    expect(await pending).toMatchObject({ error: 'document-changed' })
    expect(Date.now() - started).toBeLessThan(500)
  })

  test('a case-sensitive search highlights exactly its own matches; typing resets case', async () => {
    h.pages = [{ w: 600, h: 800, text: 'Beta beta BETA' }, { w: 600, h: 800, text: 'beta' }]
    const ui = await mount()
    const result = await ui.c.search('Beta', { caseSensitive: true })
    if ('error' in result) throw new Error(result.message)
    expect(result.total).toBe(1)
    await waitFor(() => expect(ui.getByTestId('officeview-search-status').textContent).toBe('1 of 1'))
    expect(await ui.c.showMatch(0)).toEqual({ page: 0 })
    const box = ui.getByRole('searchbox') as HTMLInputElement
    fireEvent.change(box, { target: { value: 'Bet' } })
    fireEvent.change(box, { target: { value: 'Beta' } })
    await waitFor(() => expect(ui.getByTestId('officeview-search-status').textContent).toBe('1 of 4'))
    expect(await ui.c.showMatch(0)).toMatchObject({ error: 'search-changed' })
    ui.unmount()
  })

  test('showMatch on the already active match scrolls it back into view', async () => {
    const ui = await mount({ showToolbar: false })
    await ui.c.search('beta')
    expect(ui.region.scrollTop).toBe(0)
    await scrollTo(ui.region, PAD + offsets.top[2])
    expect(await ui.c.showMatch(0)).toEqual({ page: 0 })
    await waitFor(() => expect(ui.region.scrollTop).toBe(PAD))
    ui.unmount()
  })

  test('showMatch scrolls with Find and the toolbar both off', async () => {
    const ui = await mount({ showToolbar: false, showSearch: false })
    const result = await ui.c.search('beta')
    if ('error' in result) throw new Error(result.message)
    expect(ui.region.scrollTop).toBe(0)
    expect(await ui.c.showMatch(24)).toEqual({ page: 2 })
    await waitFor(() => expect(ui.region.scrollTop).toBe(PAD + offsets.top[2]))
    ui.unmount()
  })

  test('controller() returns one controller per viewer, so search state is shared', async () => {
    const ui = await mount()
    const other = await ui.ref.current!.controller()
    expect(other).toBe(ui.c)
    await ui.c.search('beta')
    expect(await other.showMatch(24)).toEqual({ page: 2 })
    ui.unmount()
  })

  test('outline of an unmounted viewer is an error', async () => {
    const ui = await mount()
    ui.unmount()
    expect(await ui.c.outline()).toMatchObject({ error: 'document-changed' })
  })

  test('a controller held past unmount answers document-changed', async () => {
    const ui = await mount()
    ui.unmount()
    const started = Date.now()
    expect(await ui.c.goTo({ page: 1 })).toMatchObject({ error: 'document-changed' })
    expect(await ui.c.text({ page: 0 })).toMatchObject({ error: 'document-changed' })
    expect(Date.now() - started).toBeLessThan(500)
  })

  test('the person typing while a controller search waits for the viewer resolves search-changed', FIRST_PAINT_TEST, async () => {
    const ui = await mount()
    const box = await ui.findByRole('searchbox', {}, FIRST_PAINT_WAIT) as HTMLInputElement
    let calls = 0
    // The second "omega" search is the viewer's own, made after the controller's query is shown.
    h.onFind = (q) => { if (q === 'omega' && ++calls === 2) fireEvent.change(box, { target: { value: 'gamma' } }) }
    const started = Date.now()
    expect(await ui.c.search('omega')).toMatchObject({ error: 'search-changed' })
    expect(Date.now() - started).toBeLessThan(1000)
    expect(box.value).toBe('gamma')
    await waitFor(() => expect(ui.getByTestId('officeview-search-status').textContent).toBe('1 of 1'))
    expect(await ui.c.showMatch(0)).toMatchObject({ error: 'search-changed' })
    ui.unmount()
  })

  test('when the person\'s query wins over a controller search, the view move it causes is the person\'s', FIRST_PAINT_TEST, async () => {
    const ui = await mount()
    const box = await ui.findByRole('searchbox', {}, FIRST_PAINT_WAIT) as HTMLInputElement
    const events: ViewerEvent[] = []
    ui.c.on((e) => events.push(e))
    let calls = 0
    h.onFind = (q) => { if (q === 'omega' && ++calls === 2) fireEvent.change(box, { target: { value: 'gamma' } }) }
    expect(await ui.c.search('omega')).toMatchObject({ error: 'search-changed' })
    await waitFor(() => expect(events.filter((e) => e.type === 'navigate')).toEqual([{ type: 'navigate', page: 1, source: expect.any(String) }]))
    expect(events.filter((e) => e.type === 'navigate')[0]).toMatchObject({ source: 'user' })
    ui.unmount()
  })

  test('when the person\'s query wins over showMatch, the view move it causes is the person\'s', FIRST_PAINT_TEST, async () => {
    const ui = await mount()
    const box = await ui.findByRole('searchbox', {}, FIRST_PAINT_WAIT) as HTMLInputElement
    await ui.c.search('beta')
    await waitFor(() => expect(ui.getByTestId('officeview-search-status').textContent).toBe('1 of 25'))
    await frame()
    const events: ViewerEvent[] = []
    ui.c.on((e) => events.push(e))
    const scroll = ui.region.scrollTo?.bind(ui.region)
    let typed = false
    Object.defineProperty(ui.region, 'scrollTo', {
      configurable: true,
      value: (o: ScrollToOptions) => {
        if (typed) { if (scroll) scroll(o); else ui.region.scrollTop = o.top ?? 0; return }
        typed = true
        setTimeout(() => fireEvent.change(box, { target: { value: 'gamma' } }))
      },
    })
    expect(await ui.c.showMatch(24)).toMatchObject({ error: 'search-changed' })
    fireEvent.scroll(ui.region)
    await frame()
    await waitFor(() => expect(events.filter((e) => e.type === 'navigate')).toHaveLength(1))
    expect(events.filter((e) => e.type === 'navigate')[0]).toMatchObject({ page: 1, source: 'user' })
    ui.unmount()
  })

  test('the person typing while a controller search waits for the text index resolves search-changed', FIRST_PAINT_TEST, async () => {
    const ui = await mount()
    const box = await ui.findByRole('searchbox', {}, FIRST_PAINT_WAIT) as HTMLInputElement
    let open!: () => void
    h.gate = new Promise<void>((resolve) => { open = resolve })
    const pending = ui.c.search('omega')
    await frame()
    fireEvent.change(box, { target: { value: 'gamma' } })
    open()
    expect(await pending).toMatchObject({ error: 'search-changed' })
    expect(box.value).toBe('gamma')
    await waitFor(() => expect(ui.getByTestId('officeview-search-status').textContent).toBe('1 of 1'))
    expect(await ui.c.showMatch(0)).toMatchObject({ error: 'no-such-match' })
    ui.unmount()
  })

  test('the person changing the query while showMatch waits for the reveal resolves search-changed', FIRST_PAINT_TEST, async () => {
    const ui = await mount()
    const box = await ui.findByRole('searchbox', {}, FIRST_PAINT_WAIT) as HTMLInputElement
    await ui.c.search('beta')
    await waitFor(() => expect(ui.getByTestId('officeview-search-status').textContent).toBe('1 of 25'))
    await frame()
    await scrollTo(ui.region, PAD + offsets.top[2])
    expect(ui.region.scrollTop).toBe(PAD + offsets.top[2])
    // The reveal never lands: the person types "omega" instead, whose first match is the one on screen.
    let typed = false
    Object.defineProperty(ui.region, 'scrollTo', {
      configurable: true,
      value: () => { if (!typed) { typed = true; setTimeout(() => fireEvent.change(box, { target: { value: 'omega' } })) } },
    })
    expect(await ui.c.showMatch(0)).toMatchObject({ error: 'search-changed' })
    expect(box.value).toBe('omega')
    ui.unmount()
  })

  test('a document swap emits a document event', async () => {
    const ui = await mount()
    const events: ViewerEvent[] = []
    ui.c.on((e) => events.push(e))
    ui.rerender(<OfficeDoc ref={ui.ref} document={docxModel(['y'])} />)
    await waitFor(() => expect(events).toContainEqual({ type: 'document', source: 'user' }))
    ui.unmount()
  })

  test('on() right after mount, before pages are laid out, delivers every event', FIRST_PAINT_TEST, async () => {
    let open!: () => void
    h.gate = new Promise<void>((resolve) => { open = resolve })
    const ref = createRef<OfficeViewerHandle>()
    const ui = render(<OfficeDoc ref={ref} document={docxModel(['x'])} />)
    await waitFor(() => expect(ref.current).toBeTruthy())
    const c = await ref.current!.controller()
    const events: ViewerEvent[] = []
    c.on((e) => events.push(e))
    open()
    await waitFor(() => expect(ui.container.querySelectorAll('canvas').length).toBe(3))
    const region = ui.getByRole('region', { name: 'Document viewer' })
    await expectNavigation(ui, c, region, events)
    await c.search('gamma')
    await waitFor(() => expect(events).toContainEqual({ type: 'search', query: 'gamma', total: 1, source: 'controller' }))
    ui.unmount()
  })

  test('on() called between commits (no bridge yet) still subscribes', async () => {
    const ref = createRef<OfficeViewerHandle>()
    let c!: ViewerController
    const events: ViewerEvent[] = []
    // A layout effect runs before the viewer publishes its bridge (a passive effect).
    function Host() {
      useLayoutEffect(() => { void ref.current!.controller().then((x) => { c = x; x.on((e) => events.push(e)) }) }, [])
      return <OfficeDoc ref={ref} document={docxModel(['x'])} />
    }
    const ui = render(<Host />)
    await waitFor(() => expect(c).toBeTruthy())
    await waitFor(() => expect(ui.container.querySelectorAll('canvas').length).toBe(3))
    await c.search('gamma')
    await waitFor(() => expect(events).toContainEqual({ type: 'search', query: 'gamma', total: 1, source: 'controller' }))
    ui.unmount()
  })

  test('a showMatch that lands the view on a neighbouring page is still the controller\'s move', async () => {
    // The match sits low on page 2: revealed a third of the way down, page 3 becomes the most visible.
    h.pages = [{ w: 600, h: 800, text: 'alpha' }, { w: 600, h: 800, text: 'beta low', y: 700 }, { w: 600, h: 800, text: 'omega' }]
    const ui = await mount({ showToolbar: false })
    const events: ViewerEvent[] = []
    ui.c.on((e) => events.push(e))
    await ui.c.search('beta')
    expect(await ui.c.showMatch(0)).toEqual({ page: 1 })
    await waitFor(() => expect(ui.region.scrollTop).toBeGreaterThan(PAD + offsets.top[1]))
    fireEvent.scroll(ui.region)
    await frame()
    await waitFor(() => expect(events.filter((e) => e.type === 'navigate')).toHaveLength(1))
    expect(events.filter((e) => e.type === 'navigate')[0]).toMatchObject({ source: 'controller' })
    ui.unmount()
  })

  test('right after a swap, a layout effect already sees the new document', async () => {
    const ref = createRef<OfficeViewerHandle>()
    const seen: string[] = []
    let c: ViewerController | undefined
    // A parent's layout effect runs in the same commit as the viewer's, after it.
    function Host({ doc }: { doc: import('../src/components/OfficeDoc').OfficeDocSource }) {
      useLayoutEffect(() => { if (c) seen.push(c.where().kind) }, [doc])
      return <OfficeDoc ref={ref} document={doc} />
    }
    const ui = render(<Host doc={docxModel(['x'])} />)
    await waitFor(() => expect(ui.container.querySelectorAll('canvas').length).toBe(3))
    c = await ref.current!.controller()
    ui.rerender(<Host doc={{ slides: [{}, {}], widthEmu: 1, heightEmu: 1 } as never} />)
    expect(seen).toEqual(['slides'])
    ui.unmount()
  })

  test('goTo and showMatch on a viewer that cannot scroll answer not-moved', async () => {
    const ui = await mount()
    // A host that sizes the viewer to its content: the region never scrolls.
    Object.defineProperty(ui.region, 'scrollTop', { configurable: true, get: () => 0, set: () => {} })
    Object.defineProperty(ui.region, 'scrollTo', { configurable: true, value: () => {} })
    expect(await ui.c.goTo({ page: 2 })).toMatchObject({ error: 'not-moved' })
    await ui.c.search('beta')
    expect(await ui.c.showMatch(24)).toMatchObject({ error: 'not-moved' })
    expect(await ui.c.text({ page: 2 }, { reveal: true })).toMatchObject({ error: 'not-moved' })
    ui.unmount()
  })

  test('showMatch on the next page of a viewer that cannot scroll answers not-moved', async () => {
    const ui = await mount()
    Object.defineProperty(ui.region, 'scrollTop', { configurable: true, get: () => 0, set: () => {} })
    Object.defineProperty(ui.region, 'scrollTo', { configurable: true, value: () => {} })
    const result = await ui.c.search('gamma')
    if ('error' in result) throw new Error(result.message)
    expect(result.matches).toMatchObject([{ index: 0, page: 1 }])
    expect(ui.c.where().page).toBe(0)
    expect(await ui.c.showMatch(0)).toMatchObject({ error: 'not-moved' })
    ui.unmount()
  })

  test('showMatch on a match panned sideways out of view brings it back into view', async () => {
    const ui = await mount()
    const content = ui.getByTestId('officeview-content')
    const plus = await waitFor(() => ui.getByRole('button', { name: 'Zoom in' }))
    for (let i = 0; i < 3; i++) fireEvent.click(plus)
    await waitFor(() => expect(content.style.transform).toContain('scale(3.375)'))
    const drag = (id: number, x: number) => ({ pointerId: id, clientX: x, clientY: 400, pointerType: 'mouse', button: 0, bubbles: true, isPrimary: true })
    fireEvent.pointerDown(ui.region, drag(1, 900))
    fireEvent.pointerMove(ui.region, drag(1, -3000))
    fireEvent.pointerUp(ui.region, drag(1, -3000))
    const view = () => {
      const [, panX, panY] = /translate3d\((-?[\d.]+)px, (-?[\d.]+)px/.exec(content.style.transform)!.map(Number)
      return { panX, panY, zoom: 3.375 }
    }
    const result = await ui.c.search('alpha')
    if ('error' in result) throw new Error(result.message)
    const m = findMatches(await indexOf(), 'alpha')[0]
    const r = m.rects[0]
    const across = (t: { panX: number; zoom: number }) => [PAD + t.panX + r.x * t.zoom, PAD + t.panX + (r.x + r.width) * t.zoom]
    expect(across(view())[1]).toBeLessThan(0)
    expect(await ui.c.showMatch(0)).toEqual({ page: 0 })
    const [left, right] = across(view())
    expect(left).toBeGreaterThanOrEqual(0)
    expect(right).toBeLessThanOrEqual(size.width)
    const { panY, zoom } = view()
    expect(PAD + panY + r.y * zoom).toBeGreaterThanOrEqual(0)
    expect(PAD + panY + (r.y + r.height) * zoom).toBeLessThanOrEqual(size.height)
    ui.unmount()
  })

  test('text with reveal answers text-unavailable when copying is turned off while the view moves', FIRST_PAINT_TEST, async () => {
    const doc = docxModel(['x'])
    const ui = await mount({ document: doc })
    // The host turns copying off as the view starts to move.
    const scrollTo = ui.region.scrollTo?.bind(ui.region)
    Object.defineProperty(ui.region, 'scrollTo', {
      configurable: true,
      value: (o: ScrollToOptions) => { ui.rerender(<OfficeDoc ref={ui.ref} document={doc} allowCopy={false} />); if (scrollTo) scrollTo(o); else ui.region.scrollTop = o.top ?? 0 },
    })
    await withTrackingFrames(ui, async () => {
      const reveal = ui.c.text({ page: 2 }, { reveal: true })
      await act(async () => { await vi.advanceTimersByTimeAsync(16) })
      expect(await reveal).toMatchObject({ error: 'text-unavailable' })
      expect(ui.c.where().page).toBe(2)
    })
    ui.unmount()
  })

  test('goTo resolves on the reached page without a scroll event', async () => {
    const ui = await mount()
    expect(await ui.c.goTo({ page: 2 })).toEqual({ kind: 'document', page: 2, count: 3, presenting: false })
    ui.unmount()
  })

  test('document swapped mid-call', async () => {
    const ui = await mount()
    let open!: () => void
    h.gate = new Promise<void>((resolve) => { open = resolve })
    const pending = ui.c.text({ page: 0 })
    ui.rerender(<OfficeDoc ref={ui.ref} document={docxModel(['y'])} />)
    open()
    expect(await pending).toMatchObject({ error: 'document-changed' })
    ui.unmount()
  })
})

/**
 * "Data": A1 "Name" B1 "Amount", A2 "Rent" B2 1234.5 (shown "1,234.50"), A3 "Hidden" B3 7 on a hidden row,
 * C2 "x" and D2 "secret" (D a hidden column), C1 a blank cell with a number format; "Notes": A1 "hello".
 */
async function sheetsBook() {
  const book = await parseXlsx(await OfficePackage.load(await buildXlsx([
    {
      name: 'Data',
      cols: '<col min="4" max="4" width="9" hidden="1"/>',
      rows: [
        { r: 1, cells: [{ ref: 'A1', v: 0, t: 's' }, { ref: 'B1', v: 1, t: 's' }, { ref: 'C1', style: 2 }] },
        { r: 2, cells: [{ ref: 'A2', v: 2, t: 's' }, { ref: 'B2', v: 1234.5, style: 2 }, { ref: 'C2', v: 5, t: 's' }, { ref: 'D2', v: 6, t: 's' }] },
        { r: 3, cells: [{ ref: 'A3', v: 3, t: 's' }, { ref: 'B3', v: 7 }] },
        { r: 4, cells: [{ ref: 'C4', v: 4, t: 's' }] },
      ],
    },
    { name: 'Notes', rows: [{ r: 1, cells: [{ ref: 'A1', v: 4, t: 's' }] }] },
  ], ['Name', 'Amount', 'Rent', 'Hidden', 'hello', 'x', 'secret'])))
  const data = book.sheets[0]
  data.rows.find((r) => r.index === 2)!.hidden = true
  const amount = data.rows.find((r) => r.index === 1)!.cells.find((c) => c.ref === 'B2')!
  amount.style = { ...amount.style!, numFmtId: 4 }
  return book
}
/** Every formula cell of the book with no value, as a file saved without cached values reads. */
const uncached = (book: XlsxDocument) => {
  for (const sheet of book.sheets) for (const row of sheet.rows) for (const cell of row.cells) if (cell.formula !== undefined) { cell.value = null; cell.hasCachedValue = false }
}
/** Row 1: `max - 1` value cells, then two formula cells with no cached value. */
const boundRow = (max: number) => `<row r="1">${repeat(max - 1, (i) => `<c r="${colName(i)}1"><v>1</v></c>`)}<c r="${colName(max - 1)}1"><f>A1*2</f></c><c r="${colName(max)}1"><f>A1*3</f></c></row>`
const SHEET_PAGES: FakePage[] = [{ w: 600, h: 800, text: 'Name Amount' }, { w: 600, h: 800, text: 'hello' }]

describe('legacy controller on a spreadsheet', () => {
  test('outline lists the sheets', async () => {
    h.pages = SHEET_PAGES
    const ui = await mount({ document: await sheetsBook() })
    expect(await ui.c.outline()).toEqual({ kind: 'sheets', count: 2, sheets: ['Data', 'Notes'], copyAllowed: true })
    ui.unmount()
  })

  test('goTo a sheet by name or index', FIRST_PAINT_TEST, async () => {
    h.pages = SHEET_PAGES
    const ui = await mount({ document: await sheetsBook() })
    await withTrackingFrames(ui, async () => {
      const show = async (sheet: string | number) => {
        const move = ui.c.goTo({ sheet })
        await act(async () => { await vi.advanceTimersByTimeAsync(16) })
        return move
      }
      expect(await show('Notes')).toMatchObject({ kind: 'sheets', page: 1, sheet: 'Notes' })
      expect(ui.c.where()).toMatchObject({ page: 1, sheet: 'Notes' })
      expect(await show(0)).toMatchObject({ page: 0, sheet: 'Data' })
      expect(await show(1)).toMatchObject({ page: 1, sheet: 'Notes' })
    })
    const at = ui.region.scrollTop
    expect(await ui.c.goTo({ sheet: 'Nope' })).toMatchObject({ error: 'no-such-sheet' })
    expect(await ui.c.goTo({ sheet: 2 })).toMatchObject({ error: 'no-such-sheet' })
    expect(await ui.c.goTo({ sheet: -1 })).toMatchObject({ error: 'no-such-sheet' })
    expect(ui.region.scrollTop).toBe(at)
    ui.unmount()
  })

  test('cells reads the displayed text of visible, non-empty cells in row-major order', async () => {
    h.pages = SHEET_PAGES
    const ui = await mount({ document: await sheetsBook() })
    expect(await ui.c.cells('Data', 'A1:C4')).toEqual({
      sheet: 'Data', range: 'A1:C4', truncated: false,
      cells: [
        { ref: 'A1', text: 'Name' }, { ref: 'B1', text: 'Amount' },
        { ref: 'A2', text: 'Rent' }, { ref: 'B2', text: '1,234.50' }, { ref: 'C2', text: 'x' },
        { ref: 'C4', text: 'hello' },
      ],
    })
    expect(await ui.c.cells('Data', 'C4:A1')).toMatchObject({ range: 'A1:C4' })
    expect(await ui.c.cells(0, 'B2')).toEqual({ sheet: 'Data', range: 'B2', truncated: false, cells: [{ ref: 'B2', text: '1,234.50' }] })
    expect(await ui.c.cells('Data', 'D2')).toEqual({ sheet: 'Data', range: 'D2', truncated: false, cells: [] })
    expect(await ui.c.cells('Data', 'A3:B3')).toMatchObject({ cells: [] })
    expect(await ui.c.cells('Notes', 'A1:XFD1048576')).toMatchObject({ cells: [{ ref: 'A1', text: 'hello' }] })
    for (const range of ['Z', '', 'A1:B2:C3', 'A0']) expect(await ui.c.cells('Data', range)).toMatchObject({ error: 'bad-range' })
    expect(await ui.c.cells(5, 'A1')).toMatchObject({ error: 'no-such-sheet' })
    expect(await ui.c.cells('Nope', 'A1')).toMatchObject({ error: 'no-such-sheet' })
    ui.unmount()
  })

  test('cells stops at CELLS_MAX and says it was truncated', async () => {
    const { CELLS_MAX } = await import('../src/components/controller/cells')
    expect(CELLS_MAX).toBe(5000)
    const width = 100, rows = Math.ceil((CELLS_MAX + 1) / width)
    const big = await parseXlsx(await OfficePackage.load(await buildXlsx([{
      name: 'Big',
      rows: Array.from({ length: rows }, (_, r) => ({ r: r + 1, cells: Array.from({ length: width }, (_, c) => ({ ref: `${c < 26 ? '' : String.fromCharCode(64 + Math.floor(c / 26))}${String.fromCharCode(65 + (c % 26))}${r + 1}`, v: r * width + c })) })),
    }])))
    h.pages = [{ w: 600, h: 800 }]
    const ui = await mount({ document: big })
    const all = await ui.c.cells('Big', 'A1:CV100')
    if ('error' in all) throw new Error(all.message)
    expect(all.truncated).toBe(true)
    expect(all.cells).toHaveLength(CELLS_MAX)
    expect(all.cells[0]).toEqual({ ref: 'A1', text: '0' })
    expect(all.cells[CELLS_MAX - 1]).toEqual({ ref: `CV${CELLS_MAX / width}`, text: String(CELLS_MAX - 1) })
    const exact = await ui.c.cells('Big', `A1:CV${CELLS_MAX / width}`)
    if ('error' in exact) throw new Error(exact.message)
    expect(exact.truncated).toBe(false)
    expect(exact.cells).toHaveLength(CELLS_MAX)
    ui.unmount()
  })

  test('cells: a formula whose value is unavailable is listed, not dropped', async () => {
    h.pages = [{ w: 600, h: 800 }]
    const book = await parseXlsx(await OfficePackage.load(xlsxBytes({ sheetData: '<row r="1"><c r="A1" t="inlineStr"><is><t>gamma</t></is></c><c r="B1"><f>C1*2</f></c><c r="C1"><v>3</v></c></row>' })))
    uncached(book)
    const ui = await mount({ document: book })
    expect(await ui.c.cells(0, 'A1:C1')).toEqual({ sheet: 'S', range: 'A1:C1', truncated: false, cells: [{ ref: 'A1', text: 'gamma' }, { ref: 'C1', text: '3' }], unavailable: ['B1'] })
    ui.unmount()
  })

  test('cells: unavailable formulas count toward CELLS_MAX', async () => {
    const { CELLS_MAX } = await import('../src/components/controller/cells')
    h.pages = [{ w: 600, h: 800 }]
    const book = await parseXlsx(await OfficePackage.load(xlsxBytes({ sheetData: boundRow(CELLS_MAX) })))
    uncached(book)
    const ui = await mount({ document: book })
    const at = await ui.c.cells(0, `A1:${colName(CELLS_MAX - 1)}1`)
    if ('error' in at) throw new Error(at.message)
    expect(at).toMatchObject({ truncated: false, unavailable: [`${colName(CELLS_MAX - 1)}1`] })
    expect(at.cells).toHaveLength(CELLS_MAX - 1)
    const over = await ui.c.cells(0, `A1:${colName(CELLS_MAX)}1`)
    if ('error' in over) throw new Error(over.message)
    expect(over).toMatchObject({ truncated: true, unavailable: [`${colName(CELLS_MAX - 1)}1`] })
    expect(over.cells).toHaveLength(CELLS_MAX - 1)
    ui.unmount()
  })

  test('on a docx, cells and a sheet target are not-a-spreadsheet', async () => {
    const ui = await mount()
    expect(await ui.c.cells('x', 'A1')).toMatchObject({ error: 'not-a-spreadsheet' })
    expect(await ui.c.goTo({ sheet: 'x' })).toMatchObject({ error: 'not-a-spreadsheet' })
    expect(await ui.c.text({ sheet: 0 })).toMatchObject({ error: 'not-a-spreadsheet' })
    ui.unmount()
  })

  test('allowCopy=false: cells is text-unavailable, the outline still lists the sheets', async () => {
    h.pages = SHEET_PAGES
    const ui = await mount({ document: await sheetsBook(), allowCopy: false })
    expect(await ui.c.cells('Data', 'A1:B2')).toMatchObject({ error: 'text-unavailable' })
    expect(await ui.c.outline()).toEqual({ kind: 'sheets', count: 2, sheets: ['Data', 'Notes'], copyAllowed: false })
    ui.unmount()
  })

  test('cells moves the view only with reveal', FIRST_PAINT_TEST, async () => {
    h.pages = SHEET_PAGES
    const ui = await mount({ document: await sheetsBook() })
    const before = ui.region.scrollTop
    expect(await ui.c.cells('Notes', 'A1')).toMatchObject({ cells: [{ ref: 'A1', text: 'hello' }] })
    expect(ui.region.scrollTop).toBe(before)
    expect(ui.c.where()).toMatchObject({ page: 0, sheet: 'Data' })
    await withTrackingFrames(ui, async () => {
      const reveal = ui.c.cells('Notes', 'A1', { reveal: true })
      await act(async () => { await vi.advanceTimersByTimeAsync(16) })
      expect(await reveal).toMatchObject({ cells: [{ ref: 'A1', text: 'hello' }] })
    })
    expect(ui.c.where()).toMatchObject({ page: 1, sheet: 'Notes' })
    ui.unmount()
  })

  test('cells with reveal answers text-unavailable when copying is turned off while the view moves', FIRST_PAINT_TEST, async () => {
    h.pages = SHEET_PAGES
    const book = await sheetsBook()
    const ui = await mount({ document: book })
    const scrollTo = ui.region.scrollTo?.bind(ui.region)
    Object.defineProperty(ui.region, 'scrollTo', {
      configurable: true,
      value: (o: ScrollToOptions) => { ui.rerender(<OfficeDoc ref={ui.ref} document={book} allowCopy={false} />); if (scrollTo) scrollTo(o); else ui.region.scrollTop = o.top ?? 0 },
    })
    await withTrackingFrames(ui, async () => {
      const reveal = ui.c.cells('Notes', 'A1', { reveal: true })
      await act(async () => { await vi.advanceTimersByTimeAsync(16) })
      expect(await reveal).toMatchObject({ error: 'text-unavailable' })
      expect(ui.c.where().page).toBe(1)
    })
    ui.unmount()
  })

  test('a document swapped while cells waits for the viewer resolves document-changed', async () => {
    h.pages = SHEET_PAGES
    const book = await sheetsBook()
    const ui = await mount({ document: book })
    let open!: () => void
    h.gate = new Promise<void>((resolve) => { open = resolve })
    ui.rerender(<OfficeDoc ref={ui.ref} document={await sheetsBook()} />)
    const pending = ui.c.cells('Data', 'A1')
    ui.rerender(<OfficeDoc ref={ui.ref} document={book} />)
    open()
    expect(await pending).toMatchObject({ error: 'document-changed' })
    ui.unmount()
  })

  test('a workbook replaced before a call resumes: document-changed, the old one is not read and the new one does not move', async () => {
    h.pages = SHEET_PAGES
    const ui = await mount({ document: await sheetsBook() })
    const other = await sheetsBook()
    const reading = ui.c.cells('Data', 'A1')
    const revealing = ui.c.cells('Notes', 'A1', { reveal: true })
    const outlining = ui.c.outline()
    const at = ui.region.scrollTop
    ui.rerender(<OfficeDoc ref={ui.ref} document={other} />)
    expect(await reading).toMatchObject({ error: 'document-changed' })
    expect(await revealing).toMatchObject({ error: 'document-changed' })
    expect(await outlining).toMatchObject({ error: 'document-changed' })
    expect(ui.region.scrollTop).toBe(at)
    ui.unmount()
  })

  test('search matches on a spreadsheet name their sheet', async () => {
    h.pages = SHEET_PAGES
    const ui = await mount({ document: await sheetsBook() })
    const result = await ui.c.search('hello')
    if ('error' in result) throw new Error(result.message)
    expect(result.matches).toEqual([{ index: 0, page: 1, sheet: 'Notes', snippet: 'hello' }])
    ui.unmount()
  })
})

describe('a held controller when the viewer switches path', () => {
  test('interactive sheet to paged: the sheet controller emits document once and its calls answer document-changed', FIRST_PAINT_TEST, async () => {
    h.pages = SHEET_PAGES
    const book = await sheetsBook()
    const ref = createRef<OfficeViewerHandle>()
    const ui = render(<OfficeDoc ref={ref} document={book} interactiveSheets />)
    await waitFor(() => expect(ui.getAllByRole('gridcell').length).toBeGreaterThan(0), FIRST_PAINT_WAIT)
    const c = await ref.current!.controller()
    expect(await c.outline()).toMatchObject({ kind: 'sheets', sheets: ['Data', 'Notes'] })
    const events: ViewerEvent[] = []
    c.on((e) => events.push(e))
    ui.rerender(<OfficeDoc ref={ref} document={book} />)
    await waitFor(() => expect(events).toEqual([{ type: 'document', source: 'user' }]))
    expect(await c.cells(0, 'A1')).toMatchObject({ error: 'document-changed' })
    const paged = await ref.current!.controller()
    expect(paged).not.toBe(c)
    expect(await paged.cells('Notes', 'A1')).toMatchObject({ cells: [{ ref: 'A1', text: 'hello' }] })
    // Back on the sheet path the same controller serves the new viewer, without replaying the old one's state.
    ui.rerender(<OfficeDoc ref={ref} document={book} interactiveSheets />)
    await waitFor(() => expect(ui.getAllByRole('gridcell').length).toBeGreaterThan(0), FIRST_PAINT_WAIT)
    expect(await ref.current!.controller()).toBe(c)
    expect(await c.outline()).toMatchObject({ kind: 'sheets', sheets: ['Data', 'Notes'] })
    expect(events).toEqual([{ type: 'document', source: 'user' }])
    ui.unmount()
  })

  test('paged to interactive sheet: the paged controller emits document once and its calls answer document-changed', FIRST_PAINT_TEST, async () => {
    h.pages = SHEET_PAGES
    const book = await sheetsBook()
    const ui = await mount({ document: book })
    const events: ViewerEvent[] = []
    ui.c.on((e) => events.push(e))
    ui.rerender(<OfficeDoc ref={ui.ref} document={book} interactiveSheets />)
    await waitFor(() => expect(events).toEqual([{ type: 'document', source: 'user' }]))
    const started = Date.now()
    expect(await ui.c.goTo({ sheet: 1 })).toMatchObject({ error: 'document-changed' })
    expect(Date.now() - started).toBeLessThan(500)
    await waitFor(() => expect(ui.getAllByRole('gridcell').length).toBeGreaterThan(0), FIRST_PAINT_WAIT)
    expect(await (await ui.ref.current!.controller()).outline()).toMatchObject({ kind: 'sheets', sheets: ['Data', 'Notes'] })
    expect(events).toEqual([{ type: 'document', source: 'user' }])
    ui.unmount()
  })

  test('a controller that only listened, never called, still answers document-changed once its viewer is gone', async () => {
    const ui = await mount()
    const events: ViewerEvent[] = []
    ui.c.on((e) => events.push(e))
    ui.unmount()
    await waitFor(() => expect(events).toEqual([{ type: 'document', source: 'user' }]))
    expect(await ui.c.outline()).toMatchObject({ error: 'document-changed' })
  })
})

describe('legacy controller readiness', () => {
  test('a call on a viewer that never lays out pages answers not-ready', async () => {
    h.gate = new Promise<void>(() => {})
    const ref = createRef<OfficeViewerHandle>()
    const ui = render(<OfficeDoc ref={ref} document={docxModel(['x'])} />)
    await waitFor(() => expect(ref.current).toBeTruthy())
    const c = await ref.current!.controller()
    expect(await c.outline()).toMatchObject({ error: 'not-ready' })
    ui.unmount()
  }, 10_000)
})

/**
 * slideshow() over the real local show (runShow with the slideshow-session test's stage, clock and
 * frame seams). Canvas rects follow the region's scrollTop, so the show's exit scroll (viewerCallbacks) lands.
 */
describe('legacy controller slideshow()', () => {
  const DECK_PAGES: FakePage[] = [{ w: 600, h: 800 }, { w: 600, h: 800 }, { w: 600, h: 800 }]
  const showPlatform = (): PresentPlatform => ({
    hasActivation: () => true, requestFullscreen: async () => {}, exitFullscreen: async () => {}, fullscreenElement: () => null, open: () => null,
  })
  const stage = (): Stage => ({
    leave() {}, async enter() {}, slideTime: (t) => t, frame: () => undefined, stateAt: () => new Map(),
    plan: undefined, toSlide: () => undefined, runAt: () => undefined, resize() {}, level: 'full', backend: 'canvas2d', backingStore: { w: 1, h: 1, dpr: 1 }, transition: undefined, inspect: () => ({ current: undefined, slides: [], lastDraws: [] }), dispose() {},
  })
  const settle = () => act(async () => { for (let i = 0; i < 20; i++) await new Promise((r) => setTimeout(r, 0)) })
  beforeEach(() => {
    h.pages = DECK_PAGES
    vi.spyOn(sessionDeps, 'clock').mockImplementation(() => new ManualClock())
    vi.spyOn(sessionDeps, 'stage').mockImplementation(() => stage())
    vi.spyOn(sessionDeps, 'frames').mockImplementation(() => () => {})
    const rect = Element.prototype.getBoundingClientRect
    vi.spyOn(Element.prototype, 'getBoundingClientRect').mockImplementation(function (this: Element) {
      const region = this.closest('[aria-label="Document viewer"]') as HTMLElement | null
      if (this.tagName !== 'CANVAS' || !region) return rect.call(this)
      const i = [...region.querySelectorAll('canvas')].indexOf(this as HTMLCanvasElement)
      const top = PAD + offsets.top[i] - region.scrollTop
      return { top, bottom: top + offsets.height[i], left: 0, right: 600, width: 600, height: offsets.height[i], x: 0, y: top, toJSON() {} } as DOMRect
    })
  })
  afterEach(() => { vi.restoreAllMocks() })

  /** Three slides; `hidden` lists the hidden ones. */
  const deck = async (hidden: number[] = []) => parsePptx(await OfficePackage.load(await buildPptxDeck({
    slides: [0, 1, 2].map((i) => ({ shapes: [], ...(hidden.includes(i) ? { hidden: true } : {}) })),
  })))
  async function presenting(hidden: number[] = []) {
    const ui = await mount({ document: await deck(hidden), __presentPlatform: showPlatform() })
    expect(ui.c.slideshow()).toBeNull()
    await act(async () => { await ui.ref.current!.present() })
    await settle()
    return ui
  }

  test('null before a show; during it page and where().page follow next(); after exit() and ended, null and where() is the viewer again', async () => {
    const ui = await presenting()
    const show = ui.c.slideshow()!
    expect(show).not.toBeNull()
    expect(ui.c.slideshow()).toBe(show)
    expect(show.page).toBe(0)
    expect(ui.c.where()).toMatchObject({ kind: 'slides', page: 0, presenting: true })
    act(() => show.next())
    await settle()
    expect(show.page).toBe(1)
    expect(ui.c.where()).toMatchObject({ page: 1, presenting: true })
    act(() => show.exit())
    await show.ended
    await settle()
    await scrollTo(ui.region, ui.region.scrollTop)
    expect(ui.c.slideshow()).toBeNull()
    expect(ui.c.where()).toMatchObject({ page: 1, presenting: false })
    ui.unmount()
  })

  test('a hidden second slide: next() from the first lands on page 2; goTo refuses the hidden page and out-of-range pages', async () => {
    const ui = await presenting([1])
    const show = ui.c.slideshow()!
    expect(show.page).toBe(0)
    act(() => show.next())
    await settle()
    expect(show.page).toBe(2)
    expect(ui.c.where().page).toBe(2)
    act(() => show.previous())
    await settle()
    expect(show.page).toBe(0)
    let got: unknown
    act(() => { got = show.goTo(1) })
    expect(got).toMatchObject({ error: 'no-such-page' })
    await settle()
    expect(show.page).toBe(0)
    act(() => { got = show.goTo(2) })
    expect(got).toBeUndefined()
    await settle()
    expect(show.page).toBe(2)
    for (const bad of [99, -1, 1.5]) expect(show.goTo(bad)).toMatchObject({ error: 'no-such-page' })
    expect(show.page).toBe(2)
    act(() => show.exit())
    await show.ended
    ui.unmount()
  })

  test('a show that ended: the held ViewerShow does nothing, goTo answers not-ready, page keeps its last value', async () => {
    const ui = await presenting()
    const show = ui.c.slideshow()!
    act(() => show.next())
    await settle()
    act(() => show.exit())
    await show.ended
    await settle()
    act(() => { show.next(); show.previous(); show.exit() })
    expect(show.goTo(0)).toEqual({ error: 'not-ready', message: 'the slideshow has ended' })
    expect(show.page).toBe(1)
    ui.unmount()
  })

  test('after a document swap the held controller answers null and a held ViewerShow does nothing (goTo: document-changed)', async () => {
    const ui = await presenting()
    const show = ui.c.slideshow()!
    act(() => show.next())
    await settle()
    ui.rerender(<OfficeDoc ref={ui.ref} document={await deck()} __presentPlatform={showPlatform()} />)
    await settle()
    expect(ui.c.slideshow()).toBeNull()
    act(() => { show.next(); show.previous(); show.exit() })
    expect(show.goTo(0)).toMatchObject({ error: 'document-changed' })
    expect(show.page).toBe(1)
    ui.unmount()
  })

  test('outline lists the 0-based pages of hidden slides, an empty list without any, and keeps it with copying off', async () => {
    const shown = await mount({ document: await deck(), __presentPlatform: showPlatform() })
    expect(await shown.c.outline()).toMatchObject({ kind: 'slides', count: 3, hidden: [] })
    shown.unmount()
    const one = await mount({ document: await deck([1]), __presentPlatform: showPlatform() })
    expect(await one.c.outline()).toMatchObject({ kind: 'slides', count: 3, hidden: [1] })
    one.unmount()
    const locked = await mount({ document: await deck([1, 2]), __presentPlatform: showPlatform(), allowCopy: false })
    const outline = await locked.c.outline()
    expect(outline).toMatchObject({ kind: 'slides', copyAllowed: false, hidden: [1, 2] })
    expect(outline).not.toHaveProperty('titles')
    locked.unmount()
  })

  test('copy revoked while the hidden slides are read: the outline says copyAllowed false and has no titles', async () => {
    const box = { off: ['457200', '274638'] as [string, string], ext: ['8229600', '1143000'] as [string, string] }
    const titled = await parsePptx(await OfficePackage.load(await buildPptxDeck({
      slides: [0, 1, 2].map(() => ({ shapes: [{ ...box, placeholder: { type: 'title' }, paragraphs: [{ runs: [{ text: 'Secret title' }] }] }] })),
    })))
    const ui = await mount({ document: titled, __presentPlatform: showPlatform() })
    let release!: () => void
    let reached!: () => void
    const gate = new Promise<void>((r) => { release = r })
    const reading = new Promise<void>((r) => { reached = r })
    h.showIndex = async (read, ...args) => { reached(); await gate; return read(...args) }
    const pending = ui.c.outline()
    await reading
    ui.rerender(<OfficeDoc ref={ui.ref} document={titled} __presentPlatform={showPlatform()} allowCopy={false} />)
    await settle()
    release()
    const outline = await pending
    expect(outline).toMatchObject({ kind: 'slides', copyAllowed: false, hidden: [] })
    expect(outline).not.toHaveProperty('titles')
    ui.unmount()
  })

  test('a failed or diagnosed hidden read answers [] for that call and is read again next time', async () => {
    const ui = await mount({ document: await deck([1]), __presentPlatform: showPlatform() })
    let calls = 0
    h.showIndex = async (read, ...args) => {
      calls += 1
      if (calls === 1) throw new Error('package busy')
      const index = (await read(...args)) as { slides: Array<{ index: number; hidden: boolean }>; diagnostics: unknown[] }
      if (calls === 2) return { ...index, slides: index.slides.map((sl) => ({ ...sl, hidden: false })), diagnostics: [{ code: 'slide-root', message: 'Slide root refused', slideIndex: 1 }] }
      return index
    }
    expect(await ui.c.outline()).toMatchObject({ hidden: [] })
    expect(await ui.c.outline()).toMatchObject({ hidden: [] })
    expect(await ui.c.outline()).toMatchObject({ hidden: [1] })
    expect(await ui.c.outline()).toMatchObject({ hidden: [1] })
    expect(calls).toBe(3)
    ui.unmount()
  })

  test('a docx outline has no hidden list', async () => {
    const ui = await mount()
    expect(await ui.c.outline()).not.toHaveProperty('hidden')
    ui.unmount()
  })

  test('a docx controller answers null', async () => {
    const ui = await mount()
    expect(ui.c.slideshow()).toBeNull()
    ui.unmount()
  })

  test('slideshow() and where().presenting agree at once: right after present() resolves, and right after exit()', async () => {
    const ui = await mount({ document: await deck(), __presentPlatform: showPlatform() })
    const session = await ui.ref.current!.present()
    const show = ui.c.slideshow()
    expect(show).not.toBeNull()
    expect(ui.c.where().presenting).toBe(true)
    session.exit()
    expect(ui.c.slideshow()).toBeNull()
    expect(ui.c.where().presenting).toBe(false)
    await show!.ended
    expect(show!.goTo(0)).toEqual({ error: 'not-ready', message: 'the slideshow has ended' })
    await settle()
    ui.unmount()
  })

  test('a show that fails to start leaves slideshow() null', async () => {
    const ui = await mount({ document: await deck(), __presentPlatform: showPlatform() })
    vi.spyOn(showLoader, 'load').mockRejectedValue(new Error('chunk failed'))
    await act(async () => { await ui.ref.current!.present().catch(() => {}) })
    expect(ui.c.slideshow()).toBeNull()
    expect(ui.c.where().presenting).toBe(false)
    ui.unmount()
  })

  test('a second show on the same viewer: a ViewerShow held from the first one is ended', async () => {
    const ui = await presenting()
    const first = ui.c.slideshow()!
    act(() => first.next())
    await settle()
    act(() => first.exit())
    await first.ended
    await settle()
    await act(async () => { await ui.ref.current!.present() })
    await settle()
    const second = ui.c.slideshow()!
    expect(second).not.toBeNull()
    expect(second).not.toBe(first)
    act(() => { first.next(); first.exit() })
    expect(first.goTo(2)).toEqual({ error: 'not-ready', message: 'the slideshow has ended' })
    expect(ui.c.slideshow()).toBe(second)
    act(() => second.exit())
    await second.ended
    ui.unmount()
  })

  describe('the in-show layer and summon (Stage 5)', () => {
    const host = () => document.querySelector<HTMLElement>('[data-officeview-show]')!
    const key = (target: EventTarget, k: string, o: KeyboardEventInit = {}) => {
      const e = new KeyboardEvent('keydown', { key: k, bubbles: true, cancelable: true, ...o })
      act(() => { target.dispatchEvent(e) })
      return e
    }
    /** An input inside the layer, focused, the way the assistant's callout holds one. */
    const field = (layer: HTMLElement) => {
      const input = document.createElement('input')
      layer.append(input)
      input.focus()
      return input
    }

    test('layer() is inside the show host, outside the audience surface, the same element each call; gone and null after the show ends', async () => {
      const ui = await presenting()
      const show = ui.c.slideshow()!
      const layer = show.layer!()!
      expect(layer).not.toBeNull()
      expect(layer.parentElement).toBe(host())
      expect(host().querySelector('[data-officeview-show-surface]')!.contains(layer)).toBe(false)
      expect(show.layer!()).toBe(layer)
      expect(ui.c.slideshow()!.layer!()).toBe(layer)
      act(() => show.exit())
      await show.ended
      await settle()
      expect(layer.isConnected).toBe(false)
      expect(show.layer!()).toBeNull()
      ui.unmount()
    })

    test('with a listener, A on the show calls it; A inside an input in the layer does not; without listeners A does nothing', async () => {
      const ui = await presenting()
      const show = ui.c.slideshow()!
      const l = vi.fn()
      const off = show.onSummon!(l)
      expect(key(host(), 'a').defaultPrevented).toBe(true)
      expect(key(host(), 'A').defaultPrevented).toBe(true)
      expect(l).toHaveBeenCalledTimes(2)
      const input = field(show.layer!()!)
      expect(key(input, 'a').defaultPrevented).toBe(false)
      expect(l).toHaveBeenCalledTimes(2)
      off()
      host().focus()
      expect(key(host(), 'a').defaultPrevented).toBe(false)
      expect(l).toHaveBeenCalledTimes(2)
      expect(show.page).toBe(0)
      act(() => show.exit())
      await show.ended
      ui.unmount()
    })

    test('Space, N, P, digits, B and W typed into an input in the layer do not act on the show', async () => {
      const ui = await presenting()
      const show = ui.c.slideshow()!
      act(() => show.next())
      await settle()
      expect(show.page).toBe(1)
      const input = field(show.layer!()!)
      for (const k of [' ', 'n', 'N', 'p', 'P', '3', 'Enter', 'b', 'w', 'ArrowRight']) key(input, k)
      await settle()
      expect(show.page).toBe(1)
      expect(host().querySelector('[data-officeview-show-surface]')!.getAttribute('data-screen')).toBe('slide')
      act(() => show.exit())
      await show.ended
      ui.unmount()
    })

    test('Esc in the layer: one stopped by the layer content leaves the show running; one it lets through ends the show', async () => {
      const ui = await presenting()
      const show = ui.c.slideshow()!
      const input = field(show.layer!()!)
      const own = (e: KeyboardEvent) => { if (e.key === 'Escape' && input.value) { e.preventDefault(); e.stopPropagation(); input.value = '' } }
      input.addEventListener('keydown', own)
      input.value = 'typing'
      key(input, 'Escape')
      await settle()
      expect(ui.c.slideshow()).toBe(show)
      expect(ui.c.where().presenting).toBe(true)
      key(input, 'Escape')
      await show.ended
      await settle()
      expect(ui.c.slideshow()).toBeNull()
      ui.unmount()
    })

    test('the corner menu: none without a listener; with one it shows on pointer move and its Assistant item calls the listener; unsubscribing removes it', async () => {
      const ui = await presenting()
      const show = ui.c.slideshow()!
      const menu = () => host().querySelector<HTMLElement>('[data-officeview-show-menu]')
      act(() => { host().dispatchEvent(new Event('pointermove', { bubbles: true })) })
      expect(menu()).toBeNull()
      const l = vi.fn()
      const off = show.onSummon!(l)
      act(() => { host().dispatchEvent(new Event('pointermove', { bubbles: true })) })
      expect(menu()!.hasAttribute('data-shown')).toBe(true)
      expect(host().querySelector('[data-officeview-show-surface]')!.contains(menu())).toBe(false)
      act(() => { menu()!.querySelector<HTMLButtonElement>('button[aria-haspopup="menu"]')!.click() })
      const item = menu()!.querySelector<HTMLElement>('[role="menuitem"]')!
      expect(item.textContent).toBe('Assistant')
      act(() => { item.click() })
      await settle()
      expect(l).toHaveBeenCalledTimes(1)
      expect(show.page).toBe(0)
      off()
      expect(menu()).toBeNull()
      act(() => show.exit())
      await show.ended
      ui.unmount()
    })

    test('the swapped-in Presenter View holds neither the layer nor the menu, and they are hidden while it is up; the preview frame is a surface canvas', async () => {
      const ui = await mount({ document: await deck(), __presentPlatform: showPlatform() })
      let session!: SessionController
      await act(async () => { session = await ui.ref.current!.present() as SessionController })
      await settle()
      const show = ui.c.slideshow()!
      show.onSummon!(() => {})
      const layer = show.layer!()!
      const menu = host().querySelector<HTMLElement>('[data-officeview-show-menu]')!
      key(host(), 'F5', { altKey: true })
      await settle()
      const swap = host().querySelector<HTMLElement>('[data-officeview-presenter-swap]')!
      expect(swap).not.toBeNull()
      expect(swap.contains(layer)).toBe(false)
      expect(swap.querySelector('[data-officeview-show-layer], [data-officeview-show-menu]')).toBeNull()
      expect(layer.hidden).toBe(true)
      expect(menu.hidden).toBe(true)
      const frame = session.presenterSource.audienceFrame()!
      expect(frame.tagName).toBe('CANVAS')
      expect(host().querySelector('[data-officeview-show-surface]')!.contains(frame)).toBe(true)
      key(host(), 'F5', { altKey: true })
      await settle()
      expect(layer.hidden).toBe(false)
      expect(menu.hidden).toBe(false)
      act(() => show.exit())
      await show.ended
      ui.unmount()
    })

    test('fix round 1: the menu button keeps only Enter and Space (PageDown moves the show); the Assistant item hands focus back to the host; keys in a contenteditable in the layer are not show input', async () => {
      const ui = await presenting()
      const show = ui.c.slideshow()!
      show.onSummon!(() => {})
      const menu = host().querySelector<HTMLElement>('[data-officeview-show-menu]')!
      const button = menu.querySelector<HTMLButtonElement>('button[aria-haspopup="menu"]')!
      button.focus()
      expect(key(button, 'Enter').defaultPrevented).toBe(false)
      expect(key(button, ' ').defaultPrevented).toBe(false)
      await settle()
      expect(show.page).toBe(0)
      key(button, 'PageDown')
      await settle()
      expect(show.page).toBe(1)
      act(() => { button.click() })
      act(() => { menu.querySelector<HTMLElement>('[role="menuitem"]')!.click() })
      expect(document.activeElement).toBe(host())
      const editable = document.createElement('div')
      editable.setAttribute('contenteditable', 'true')
      editable.tabIndex = 0
      show.layer!()!.append(editable)
      editable.focus()
      for (const k of [' ', 'n', 'N', 'PageDown', 'p', '2', 'Enter', 'b']) key(editable, k)
      await settle()
      expect(show.page).toBe(1)
      expect(host().querySelector('[data-officeview-show-surface]')!.getAttribute('data-screen')).toBe('slide')
      act(() => show.exit())
      await show.ended
      ui.unmount()
    })

    test('A on a button inside the layer does not summon and is not show input', async () => {
      const ui = await presenting()
      const show = ui.c.slideshow()!
      const l = vi.fn()
      show.onSummon!(l)
      const button = document.createElement('button')
      show.layer!()!.append(button)
      button.focus()
      expect(key(button, 'a').defaultPrevented).toBe(false)
      expect(l).not.toHaveBeenCalled()
      act(() => show.exit())
      await show.ended
      ui.unmount()
    })

    test('A on a black, white or paused screen summons and does not resume', async () => {
      const ui = await presenting()
      const show = ui.c.slideshow()!
      const l = vi.fn()
      show.onSummon!(l)
      const screen = () => host().querySelector('[data-officeview-show-surface]')!.getAttribute('data-screen')
      for (const [k, want] of [['b', 'black'], ['w', 'white']] as const) {
        key(host(), k)
        await settle()
        expect(screen()).toBe(want)
        expect(key(host(), 'a').defaultPrevented).toBe(true)
        await settle()
        expect(screen()).toBe(want)
        key(host(), k)
        await settle()
      }
      expect(screen()).toBe('slide')
      const session = document.querySelector('[data-officeview-show]')!
      key(session, 's')
      key(session, 'a')
      await settle()
      expect(l).toHaveBeenCalledTimes(3)
      expect(show.page).toBe(0)
      act(() => show.exit())
      await show.ended
      ui.unmount()
    })

    test('a wheel over the layer is not show input', async () => {
      const ui = await presenting()
      const show = ui.c.slideshow()!
      const box = document.createElement('div')
      show.layer!()!.append(box)
      act(() => { box.dispatchEvent(new WheelEvent('wheel', { deltaY: 500, bubbles: true, cancelable: true })) })
      await settle()
      expect(show.page).toBe(0)
      act(() => show.exit())
      await show.ended
      ui.unmount()
    })

    test('a ViewerShow after the show ended or held across a document swap: layer() null, onSummon a no-op, A does nothing', async () => {
      const ui = await presenting()
      const show = ui.c.slideshow()!
      ui.rerender(<OfficeDoc ref={ui.ref} document={await deck()} __presentPlatform={showPlatform()} />)
      await settle()
      expect(show.layer!()).toBeNull()
      const l = vi.fn()
      const off = show.onSummon!(l)
      expect(() => off()).not.toThrow()
      expect(l).not.toHaveBeenCalled()
      ui.unmount()
    })
  })
})

describe('legacy controller presentFrom()', () => {
  const deck = async (hidden: number[] = []) => parsePptx(await OfficePackage.load(await buildPptxDeck({
    slides: [0, 1, 2].map((i) => ({ shapes: [], ...(hidden.includes(i) ? { hidden: true } : {}) })),
  })))

  test('a deck with a hidden second slide: the page itself, hidden slides counted', async () => {
    h.pages = [{ w: 600, h: 800 }, { w: 600, h: 800 }, { w: 600, h: 800 }]
    const ui = await mount({ document: await deck([1]) })
    expect(ui.c.presentFrom!(0)).toBe(0)
    expect(ui.c.presentFrom!(1)).toBe(1)
    expect(ui.c.presentFrom!(2)).toBe(2)
    ui.unmount()
  })

  test('a page outside the deck is no-such-page', async () => {
    h.pages = [{ w: 600, h: 800 }, { w: 600, h: 800 }, { w: 600, h: 800 }]
    const ui = await mount({ document: await deck() })
    for (const bad of [3, 99, -1, 1.5, Number.NaN]) expect(ui.c.presentFrom!(bad)).toMatchObject({ error: 'no-such-page' })
    ui.unmount()
  })

  test('a document and a workbook are not-supported', async () => {
    h.pages = [{ w: 600, h: 800 }]
    const docx = await mount()
    expect(docx.c.presentFrom!(0)).toMatchObject({ error: 'not-supported' })
    docx.unmount()
    h.pages = SHEET_PAGES
    const book = await mount({ document: await sheetsBook() })
    expect(book.c.presentFrom!(0)).toMatchObject({ error: 'not-supported' })
    book.unmount()
  })

  test('a controller held past unmount answers document-changed', async () => {
    h.pages = [{ w: 600, h: 800 }, { w: 600, h: 800 }, { w: 600, h: 800 }]
    const ui = await mount({ document: await deck() })
    expect(ui.c.presentFrom!(0)).toBe(0)
    ui.unmount()
    expect(ui.c.presentFrom!(0)).toMatchObject({ error: 'document-changed' })
  })

  test('a controller held across a switch to the interactive sheet path answers document-changed', FIRST_PAINT_TEST, async () => {
    h.pages = SHEET_PAGES
    const book = await sheetsBook()
    const ui = await mount({ document: book })
    ui.rerender(<OfficeDoc ref={ui.ref} document={book} interactiveSheets />)
    await waitFor(() => expect(ui.c.presentFrom!(0)).toMatchObject({ error: 'document-changed' }))
    ui.unmount()
  })
})
