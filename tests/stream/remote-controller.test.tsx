/**
 * LLM assistant Stage 2b Task 1: the streamed (units-mode) controller. The handle's controller() on a streamed
 * document lazy-loads controller/remote.ts over the RemoteBridge the units view publishes: outline, where, goTo and
 * text (the server copy op of one page), its events, and the held controller across documents and path families.
 *
 * Geometry: jsdom lays nothing out, so canvases report a rect from their unit index and the scroller's scrollTop:
 * units are 400 px tall with a 16 px gap, the scroller 300 px tall.
 */
import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest'
import { act, cleanup, fireEvent, render, waitFor } from '@testing-library/react'
import { createRef, StrictMode } from 'react'
import { OfficeDoc } from '../../src/components/OfficeDoc'
import RemoteDocView from '../../src/components/remote/RemoteDocView'
import type { OfficeViewerHandle, PresentPlatform, SlideShowSession } from '../../src/components/present'
import { remoteShowLoader } from '../../src/stream/remote/present-start'
import type { RemoteShowStart } from '../../src/stream/remote/show'
import { StreamSessionError } from '../../src/stream/remote/errors'
import type { RemoteOfficeDoc, RemoteRange } from '../../src/stream/remote/remote-doc'
import type { ViewerController, ViewerEvent } from '../../src/components/controller/types'
import type { RemoteBridge } from '../../src/components/controller/remoteBridge'
import type { SheetBridge, SheetHost } from '../../src/components/controller/sheetBridge'
import { hubOf } from '../../src/components/controller/sheetHub'
import { createRemoteController } from '../../src/components/controller/remote'
import { pageRange, viewerErrorOf } from '../../src/components/controller/remoteText'
import { OfficePackage } from '../../src/core/zip'
import { parseXlsx } from '../../src/xlsx/parse'
import { buildXlsx } from '../../src/testdata/ooxml-builders'

const H = 400, W = 200, GAP = 16, VIEW = 300

/** Resolves 'late' after 100 ms: a race against it asserts an answer that does not wait out a timeout. */
const soon = () => new Promise<'late'>((r) => setTimeout(() => r('late'), 100))

function deferred<T>() {
  let resolve!: (v: T) => void, reject!: (e: unknown) => void
  const promise = new Promise<T>((a, b) => { resolve = a; reject = b })
  return { promise, resolve, reject }
}

type Kind = 'docx' | 'pptx' | 'xlsx'
function fakeDoc(o: { kind?: Kind; count?: number; hidden?: readonly number[]; copy?: boolean; present?: boolean } = {}) {
  const count = o.count ?? 3
  const list = Array.from({ length: count }, (_, i) => (o.hidden?.includes(i) ? { w: W, h: H, hidden: true as const } : { w: W, h: H }))
  const listeners = new Set<() => void>()
  const ended = deferred<StreamSessionError | undefined>()
  const doc = {
    kind: 'remote',
    manifest: {
      name: `doc.${o.kind ?? 'docx'}`, kind: o.kind ?? 'docx', units: { count, list },
      can: { search: true, copy: o.copy ?? true, print: false, textA11y: false, present: o.present ?? false, notes: false, links: false },
      caps: { copy: null, a11y: 'off', print: null }, recorder: { scalesBuckets: [1, 2] }, notices: [],
    },
    onManifestChange: vi.fn((cb: () => void) => { listeners.add(cb); return () => { listeners.delete(cb) } }),
    /** A resume replacing the manifest (R3), then the listeners. */
    resume(can: Partial<RemoteOfficeDoc['manifest']['can']>) {
      doc.manifest = { ...doc.manifest, can: { ...doc.manifest.can, ...can } }
      act(() => { for (const l of [...listeners]) l() })
    },
    units: async () => list.map((u) => ({ widthPx: u.w, heightPx: u.h })),
    paint: vi.fn(async () => {}),
    paintNotes: vi.fn(async () => {}),
    search: vi.fn(async () => ({ total: 0, truncated: false })),
    select: vi.fn(async () => ({ units: [], paragraphs: 0 })),
    copy: vi.fn(async (r: RemoteRange) => ('anchor' in r ? `text of unit ${r.anchor.unit}` : '')),
    a11y: vi.fn(), print: vi.fn(),
    close: vi.fn(),
    ended: ended.promise,
    end: (e?: StreamSessionError) => act(async () => { ended.resolve(e) }),
  }
  return doc
}
type Fake = ReturnType<typeof fakeDoc>
const asRemote = (d: Fake) => d as unknown as RemoteOfficeDoc

const platform = (): PresentPlatform => ({
  hasActivation: () => true,
  requestFullscreen: () => new Promise(() => {}),
  exitFullscreen: async () => {},
  fullscreenElement: () => null,
  open: () => null,
})

const rect = (top: number, bottom: number) => ({ top, bottom, height: bottom - top, left: 0, right: W, width: W, x: 0, y: top, toJSON() {} }) as DOMRect
beforeEach(() => {
  vi.spyOn(Element.prototype, 'getBoundingClientRect').mockImplementation(function (this: Element) {
    const el = this as HTMLElement
    const root = el.closest('[data-officeview-root]') as HTMLElement | null
    if (el.dataset?.unit === undefined || !root) return rect(0, VIEW)
    const top = GAP + Number(el.dataset.unit) * (H + GAP) - root.scrollTop
    return rect(top, top + H)
  })
})
afterEach(() => { cleanup(); vi.restoreAllMocks() })

const scroller = (v: ReturnType<typeof render>) => v.container.querySelector('[data-officeview-root]') as HTMLElement
/** The scrollTop that puts unit i at the top of the view. */
const topOf = (i: number) => i * (H + GAP)

async function mount(doc: Fake, props: Partial<Parameters<typeof OfficeDoc>[0]> = {}) {
  const ref = createRef<OfficeViewerHandle>()
  const v = render(<OfficeDoc ref={ref} document={asRemote(doc)} __presentPlatform={platform()} {...props} />)
  const c = await ref.current!.controller()
  // The first call waits for the lazy view to publish its bridge.
  expect(await c.outline()).not.toHaveProperty('error')
  const events: ViewerEvent[] = []
  c.on((e) => events.push(e))
  return { ref, v, c, events }
}

describe('controller() on a streamed document: outline and where', () => {
  it('a docx stream: kind document, every unit counted, copyAllowed, no titles or headings', async () => {
    const { c } = await mount(fakeDoc())
    const o = await c.outline()
    expect(o).toEqual({ kind: 'document', count: 3, copyAllowed: true })
  })

  it('a pptx stream with a hidden slide: kind slides, count includes the hidden unit', async () => {
    const { c } = await mount(fakeDoc({ kind: 'pptx', hidden: [1] }))
    expect(await c.outline()).toEqual({ kind: 'slides', count: 3, copyAllowed: true })
  })

  it('where() reports the unit in view; a person scroll is a user navigate event', async () => {
    const { v, c, events } = await mount(fakeDoc())
    expect(c.where()).toEqual({ kind: 'document', page: 0, count: 3, presenting: false })
    const s = scroller(v)
    s.scrollTop = topOf(2)
    fireEvent.scroll(s)
    expect(c.where().page).toBe(2)
    expect(events).toEqual([{ type: 'navigate', page: 2, source: 'user' }])
  })
})

describe('the units view under StrictMode', () => {
  it('a replayed effect keeps the epoch: no document event, and calls work', async () => {
    const doc = fakeDoc()
    const ref = createRef<OfficeViewerHandle>()
    const v = render(<StrictMode><OfficeDoc ref={ref} document={asRemote(doc)} /></StrictMode>)
    const c = await ref.current!.controller()
    const events: ViewerEvent[] = []
    c.on((e) => events.push(e))
    expect(await c.outline()).toEqual({ kind: 'document', count: 3, copyAllowed: true })
    v.rerender(<StrictMode><OfficeDoc ref={ref} document={asRemote(doc)} /></StrictMode>)
    expect(await c.text({ page: 0 })).toEqual({ text: 'text of unit 0' })
    await act(async () => {})
    expect(events).toEqual([])
  })

  it('a units view mounting under a listening controller publishes one epoch: no document event', async () => {
    const link: { current: RemoteBridge | SheetBridge | null } = { current: null }
    const c = createRemoteController(link, { n: 0, up: true })
    const events: ViewerEvent[] = []
    c.on((e) => events.push(e))
    render(<StrictMode><RemoteDocView document={asRemote(fakeDoc())} controllerRef={link} /></StrictMode>)
    expect(await c.outline()).toEqual({ kind: 'document', count: 3, copyAllowed: true })
    await act(async () => {})
    expect(events).toEqual([])
  })
})

describe('goTo on a streamed document', () => {
  it('scrolls its own scroller to the unit; the navigate event is the controller\'s', async () => {
    const { v, c, events } = await mount(fakeDoc())
    const at = await c.goTo({ page: 2 })
    expect(at).toEqual({ kind: 'document', page: 2, count: 3, presenting: false })
    expect(scroller(v).scrollTop).toBe(topOf(2))
    expect(events).toEqual([{ type: 'navigate', page: 2, source: 'controller' }])
  })

  it('out of range is no-such-page; a sheet target on a docx is not-a-spreadsheet; neither scrolls', async () => {
    const { v, c, events } = await mount(fakeDoc())
    expect(await c.goTo({ page: 9 })).toMatchObject({ error: 'no-such-page' })
    expect(await c.goTo({ page: -1 })).toMatchObject({ error: 'no-such-page' })
    expect(await c.goTo({ sheet: 'x' })).toMatchObject({ error: 'not-a-spreadsheet' })
    expect(scroller(v).scrollTop).toBe(0)
    expect(events).toEqual([])
  })

  it('a slide target works on a pptx stream, not on a docx', async () => {
    const deck = await mount(fakeDoc({ kind: 'pptx' }))
    expect(await deck.c.goTo({ slide: 1 })).toMatchObject({ kind: 'slides', page: 1 })
    cleanup()
    const doc = await mount(fakeDoc())
    expect(await doc.c.goTo({ slide: 1 })).toMatchObject({ error: 'not-supported' })
  })

  it('a scroller that cannot scroll is not-moved', async () => {
    const { v, c, events } = await mount(fakeDoc())
    Object.defineProperty(scroller(v), 'scrollTop', { configurable: true, get: () => 0, set: () => {} })
    expect(await c.goTo({ page: 2 })).toMatchObject({ error: 'not-moved' })
    expect(events).toEqual([])
  })
})

describe('text on a streamed document', () => {
  it('reads one page through one copy op of the page range, without moving the view', async () => {
    const doc = fakeDoc()
    const { v, c, events } = await mount(doc)
    expect(await c.text({ page: 1 })).toEqual({ text: 'text of unit 1' })
    expect(doc.copy).toHaveBeenCalledTimes(1)
    expect(doc.copy).toHaveBeenCalledWith({ anchor: { unit: 1, x: 0, y: 0 }, focus: { unit: 1, x: W, y: H } })
    expect(doc.copy.mock.calls[0]![0]).toEqual(pageRange(doc.manifest.units.list, 1))
    expect(scroller(v).scrollTop).toBe(0)
    expect(events).toEqual([])
  })

  it('{ reveal: true } scrolls to the page it read', async () => {
    const { v, c, events } = await mount(fakeDoc())
    expect(await c.text({ page: 1 }, { reveal: true })).toEqual({ text: 'text of unit 1' })
    expect(scroller(v).scrollTop).toBe(topOf(1))
    expect(events).toEqual([{ type: 'navigate', page: 1, source: 'controller' }])
  })

  it('out of range is no-such-page without a copy', async () => {
    const doc = fakeDoc()
    const { c } = await mount(doc)
    expect(await c.text({ page: 3 })).toMatchObject({ error: 'no-such-page' })
    expect(doc.copy).not.toHaveBeenCalled()
  })

  it('copy off: text-unavailable without a copy op, and outline says copyAllowed false', async () => {
    const doc = fakeDoc({ copy: false })
    const { c } = await mount(doc)
    expect(await c.text({ page: 0 })).toMatchObject({ error: 'text-unavailable' })
    expect(doc.copy).not.toHaveBeenCalled()
    expect(await c.outline()).toMatchObject({ copyAllowed: false })
  })

  it('copy turned off by a resume while the copy is pending: text-unavailable, the text is not returned', async () => {
    const doc = fakeDoc()
    const { c } = await mount(doc)
    const copy = deferred<string>()
    doc.copy.mockReturnValueOnce(copy.promise)
    const pending = c.text({ page: 0 })
    await waitFor(() => expect(doc.copy).toHaveBeenCalledTimes(1))
    doc.resume({ copy: false })
    copy.resolve('secret')
    const got = await pending
    expect(got).toMatchObject({ error: 'text-unavailable' })
    expect(JSON.stringify(got)).not.toContain('secret')
  })

  it.each([
    ['copy-too-large', 'too-large'],
    ['copy-quota-exhausted', 'quota-exhausted'],
    ['rate-limited', 'rate-limited'],
    ['session-rotated', 'not-ready'],
    ['copy-timeout', 'not-ready'],
    ['text-unavailable', 'text-unavailable'],
  ] as const)('a copy refused %s answers %s', async (code, error) => {
    const doc = fakeDoc()
    const { c } = await mount(doc)
    doc.copy.mockRejectedValueOnce(new StreamSessionError(code, code, { limit: 2, requested: 3 }))
    expect(await c.text({ page: 0 })).toMatchObject({ error })
  })

  it('a document swapped during a pending copy: document-changed, one document event, nothing read from the new one', async () => {
    const first = fakeDoc(), second = fakeDoc()
    const { v, c, events } = await mount(first)
    first.copy.mockReturnValueOnce(new Promise(() => {}))
    const pending = c.text({ page: 0 })
    await waitFor(() => expect(first.copy).toHaveBeenCalledTimes(1))
    v.rerender(<OfficeDoc document={asRemote(second)} __presentPlatform={platform()} />)
    expect(await pending).toMatchObject({ error: 'document-changed' })
    await act(async () => {})
    expect(events.filter((e) => e.type === 'document')).toEqual([{ type: 'document', source: 'user' }])
    expect(second.copy).not.toHaveBeenCalled()
    // The held controller works on the new document.
    expect(await c.text({ page: 2 })).toEqual({ text: 'text of unit 2' })
    expect(second.copy).toHaveBeenCalledTimes(1)
  })

  it('the session ending during a call: document-changed, and so is every later call', async () => {
    const doc = fakeDoc()
    const { c } = await mount(doc)
    doc.copy.mockReturnValueOnce(new Promise(() => {}))
    const pending = c.text({ page: 0 })
    await waitFor(() => expect(doc.copy).toHaveBeenCalledTimes(1))
    await doc.end(new StreamSessionError('revoked'))
    expect(await pending).toMatchObject({ error: 'document-changed' })
    expect(await c.outline()).toMatchObject({ error: 'document-changed' })
    expect(await c.goTo({ page: 1 })).toMatchObject({ error: 'document-changed' })
    expect(doc.copy).toHaveBeenCalledTimes(1)
  })

  it('a session closed by the host (ended settles undefined) is document-changed too', async () => {
    const doc = fakeDoc()
    const { c } = await mount(doc)
    await doc.end(undefined)
    expect(await c.text({ page: 0 })).toMatchObject({ error: 'document-changed' })
    expect(doc.copy).not.toHaveBeenCalled()
  })
})

describe('cells on a streamed units document', () => {
  it('docx is not-a-spreadsheet; a units-mode xlsx is not-supported', async () => {
    const a = await mount(fakeDoc())
    expect(await a.c.cells(0, 'A1')).toMatchObject({ error: 'not-a-spreadsheet' })
    cleanup()
    const b = await mount(fakeDoc({ kind: 'xlsx' }))
    expect(await b.c.outline()).toEqual({ kind: 'sheets', count: 3, copyAllowed: true })
    const got = await b.c.cells(0, 'A1')
    expect(got).toMatchObject({ error: 'not-supported' })
    expect((got as { message: string }).message).toContain('use text')
    expect(await b.c.goTo({ sheet: 0 })).toMatchObject({ error: 'not-supported' })
  })
})

describe('a show on a streamed deck', () => {
  it('started through the handle: slideshow started, where().presenting; its end: ended', async () => {
    let start: RemoteShowStart | undefined
    const session = { slideIndex: 0 } as unknown as SlideShowSession
    vi.spyOn(remoteShowLoader, 'load').mockResolvedValue({
      runRemoteShow: async (s: RemoteShowStart) => { start = s; s.callbacks.onStart?.(); return session },
    } as unknown as typeof import('../../src/stream/remote/show'))
    const onSlideShowStart = vi.fn()
    const { ref, c, events } = await mount(fakeDoc({ kind: 'pptx', present: true }), { onSlideShowStart })
    await act(async () => { await ref.current!.present() })
    expect(onSlideShowStart).toHaveBeenCalledTimes(1)
    expect(c.where().presenting).toBe(true)
    expect(events).toEqual([{ type: 'slideshow', state: 'started' }])
    act(() => { start!.callbacks.onEnd?.() })
    expect(c.where().presenting).toBe(false)
    expect(events).toEqual([{ type: 'slideshow', state: 'started' }, { type: 'slideshow', state: 'ended' }])
  })
})

describe('search on a streamed units document (Task 2)', () => {
  it('is not-ready until the find bridge lands; clearSearch is a no-op', async () => {
    const doc = fakeDoc()
    const { c } = await mount(doc)
    expect(await c.search('x')).toMatchObject({ error: 'not-ready' })
    expect(await c.showMatch(0)).toMatchObject({ error: 'not-ready' })
    c.clearSearch()
    expect(doc.search).not.toHaveBeenCalled()
  })
})

describe('viewerErrorOf', () => {
  it('maps close codes and closed to document-changed, unknown codes to not-ready with the code', () => {
    expect(viewerErrorOf(new StreamSessionError('revoked')).error).toBe('document-changed')
    expect(viewerErrorOf(new StreamSessionError('session-expired')).error).toBe('document-changed')
    expect(viewerErrorOf(new StreamSessionError('closed')).error).toBe('document-changed')
    const odd = viewerErrorOf(new StreamSessionError('policy-refused', 'bad answer'))
    expect(odd.error).toBe('not-ready')
    expect(odd.message).toContain('policy-refused')
    expect(viewerErrorOf(new Error('boom')).error).toBe('not-ready')
  })
  it('a too-large refusal states the cap', () => {
    expect(viewerErrorOf(new StreamSessionError('copy-too-large', 'x', { limit: 2, requested: 3 })).message).toMatch(/3.*2|2.*3/)
  })
})

describe('the held controller across path families', () => {
  const book = async () => parseXlsx(await OfficePackage.load(await buildXlsx([{ name: 'Data', rows: [{ r: 1, cells: [{ ref: 'A1', v: 0, t: 's' }] }] }], ['x'])))

  it('local interactive sheet -> stream -> local sheet: each held controller ends with one document event; a fresh one works', async () => {
    const wb = await book()
    const ref = createRef<OfficeViewerHandle>()
    const v = render(<OfficeDoc ref={ref} document={wb} interactiveSheets />)
    const sheet = await ref.current!.controller()
    expect(await sheet.outline()).toMatchObject({ kind: 'sheets', sheets: ['Data'] })
    const sheetEvents: ViewerEvent[] = []
    sheet.on((e) => sheetEvents.push(e))

    const doc = fakeDoc()
    v.rerender(<OfficeDoc ref={ref} document={asRemote(doc)} interactiveSheets />)
    await waitFor(() => expect(sheetEvents).toEqual([{ type: 'document', source: 'user' }]))
    expect(await sheet.outline()).toMatchObject({ error: 'document-changed' })
    const stream = await ref.current!.controller()
    expect(stream).not.toBe(sheet)
    expect(await stream.outline()).toEqual({ kind: 'document', count: 3, copyAllowed: true })
    const streamEvents: ViewerEvent[] = []
    stream.on((e) => streamEvents.push(e))

    v.rerender(<OfficeDoc ref={ref} document={wb} interactiveSheets />)
    await waitFor(() => expect(streamEvents).toEqual([{ type: 'document', source: 'user' }]))
    expect(await stream.outline()).toMatchObject({ error: 'document-changed' })
    expect(await sheet.outline()).toMatchObject({ error: 'document-changed' })
    const again = await ref.current!.controller()
    expect(again).not.toBe(sheet)
    expect(await again.outline()).toMatchObject({ kind: 'sheets', sheets: ['Data'] })
    expect(sheetEvents).toHaveLength(1)
  })
})

/** A units bridge by hand, for the controller's own dispatch: 3 docx units, unit 0 in view. */
function unitsBridge(ref: { current: RemoteBridge | SheetBridge | null }, epoch: number, over: Partial<RemoteBridge> = {}): RemoteBridge {
  return {
    type: 'units', epoch, kind: () => 'docx', units: () => [{ w: W, h: H }, { w: W, h: H }, { w: W, h: H }],
    ended: () => false, copyAllowed: () => true, copy: async (r) => ('anchor' in r ? `unit ${r.anchor.unit}` : ''),
    currentUnit: () => 0, scrollToUnit: () => {}, unitInView: (u) => u === 0, presenting: () => false,
    subscribe: hubOf(ref).subscribe,
    ...over,
  }
}
/** A tiles-mode sheet bridge by hand: one sheet "Tiles". */
function sheetBridge(ref: { current: RemoteBridge | SheetBridge | null }, epoch: number): SheetBridge {
  return {
    type: 'sheet', epoch,
    sheets: () => [{ id: '0', name: 'Tiles' }], activeSheet: () => '0', activate: vi.fn(), activeCell: () => undefined, copyAllowed: () => true,
    readCells: async () => ({ cells: [], truncated: false }), stylesReady: () => true, reveal: vi.fn(), cellInView: () => true,
    query: () => '', queryRev: () => 0, setQuery: vi.fn(), searchSettled: () => true, searchError: () => undefined,
    hits: () => [], totalKnown: () => 0, complete: () => true, activeHit: () => -1, setActiveHit: vi.fn(),
    subscribe: hubOf(ref).subscribe,
  }
}

describe('the remote controller dispatches per call on the published bridge', () => {
  function rig() {
    const ref: { current: RemoteBridge | SheetBridge | null } = { current: null }
    const host: SheetHost = { n: 0, up: true }
    const c: ViewerController = createRemoteController(ref, host)
    const publish = (b: RemoteBridge | SheetBridge | null) => act(() => { ref.current = b; hubOf(ref).notify() })
    return { ref, host, c, publish }
  }

  it('units -> tiles under a held controller: a spanning call is document-changed, one document event, then it works on the sheet', async () => {
    const { ref, c, publish } = rig()
    const copy = deferred<string>()
    publish(unitsBridge(ref, 1, { copy: () => copy.promise }))
    const events: ViewerEvent[] = []
    c.on((e) => events.push(e))
    const pending = c.text({ page: 1 })
    publish(sheetBridge(ref, 2))
    copy.resolve('stale')
    expect(await pending).toMatchObject({ error: 'document-changed' })
    await act(async () => {})
    expect(events).toEqual([{ type: 'document', source: 'user' }])
    expect(await c.outline()).toEqual({ kind: 'sheets', count: 1, sheets: ['Tiles'], copyAllowed: true })
    expect(c.where()).toMatchObject({ kind: 'sheets', sheet: 'Tiles' })
  })

  it('tiles -> units: one document event; the held controller reads the units', async () => {
    const { ref, c, publish } = rig()
    publish(sheetBridge(ref, 1))
    const events: ViewerEvent[] = []
    c.on((e) => events.push(e))
    expect(await c.outline()).toMatchObject({ kind: 'sheets' })
    publish(null)
    publish(unitsBridge(ref, 2))
    await act(async () => {})
    expect(events).toEqual([{ type: 'document', source: 'user' }])
    expect(await c.text({ page: 2 })).toEqual({ text: 'unit 2' })
  })

  it('waits for the first bridge while the host is up; a host that leaves meanwhile is document-changed', async () => {
    const { ref, host, c, publish } = rig()
    const first = c.outline()
    publish(unitsBridge(ref, 1))
    expect(await first).toMatchObject({ kind: 'document', count: 3 })
    const r2 = rig()
    const waiting = r2.c.outline()
    r2.host.n++
    r2.host.on?.()
    // At the host's wake-up, not at READY_MS.
    expect(await Promise.race([waiting, soon()])).toMatchObject({ error: 'document-changed' })
    host.up = false
  })

  /** A units bridge whose view moves only when the test says so: `at` is the unit in view. */
  function slow(ref: { current: RemoteBridge | SheetBridge | null }, epoch: number) {
    const state = { at: 0, allowed: true, ended: false }
    const b = unitsBridge(ref, epoch, { currentUnit: () => state.at, scrollToUnit: vi.fn(), copyAllowed: () => state.allowed, ended: () => state.ended })
    return { b, state, move: (at: number) => act(() => { state.at = at; hubOf(ref).notify() }) }
  }

  it('copy turned off while a text reveal waits for the view: text-unavailable', async () => {
    const { ref, c, publish } = rig()
    const s = slow(ref, 1)
    publish(s.b)
    const pending = c.text({ page: 1 }, { reveal: true })
    await waitFor(() => expect(s.b.scrollToUnit).toHaveBeenCalledWith(1))
    s.state.allowed = false
    s.move(1)
    const got = await pending
    expect(got).toMatchObject({ error: 'text-unavailable' })
    expect(JSON.stringify(got)).not.toContain('unit 1')
  })

  it('a document swap while goTo waits for the view: document-changed', async () => {
    const { ref, c, publish } = rig()
    const s = slow(ref, 1)
    publish(s.b)
    const pending = c.goTo({ page: 2 })
    await waitFor(() => expect(s.b.scrollToUnit).toHaveBeenCalledWith(2))
    publish(unitsBridge(ref, 2))
    expect(await pending).toMatchObject({ error: 'document-changed' })
  })

  it('the session ending while goTo waits for the view: document-changed at once', async () => {
    const { ref, c, publish } = rig()
    const s = slow(ref, 1)
    publish(s.b)
    const pending = c.goTo({ page: 2 })
    await waitFor(() => expect(s.b.scrollToUnit).toHaveBeenCalledWith(2))
    s.state.ended = true
    act(() => hubOf(ref).notify())
    expect(await Promise.race([pending, soon()])).toMatchObject({ error: 'document-changed' })
  })

  it('the person scrolling elsewhere while goTo waits: their change is user, and goTo is not-moved', async () => {
    const { ref, c, publish } = rig()
    const s = slow(ref, 1)
    publish(s.b)
    const events: ViewerEvent[] = []
    c.on((e) => events.push(e))
    const pending = c.goTo({ page: 2 })
    await waitFor(() => expect(s.b.scrollToUnit).toHaveBeenCalledWith(2))
    s.move(1)
    expect(await pending).toMatchObject({ error: 'not-moved' })
    expect(events).toEqual([{ type: 'navigate', page: 1, source: 'user' }])
  })

  it('the host leaving its viewer during a copy (before the view notifies) is document-changed at once', async () => {
    const { ref, host, c, publish } = rig()
    publish(unitsBridge(ref, 1, { copy: () => new Promise(() => {}) }))
    const pending = c.text({ page: 0 })
    await act(async () => {})
    host.n++
    host.on?.()
    expect(await Promise.race([pending, soon()])).toMatchObject({ error: 'document-changed' })
  })
})
