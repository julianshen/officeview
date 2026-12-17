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
import { createRef, startTransition, StrictMode } from 'react'
import { flushSync } from 'react-dom'
import { createRoot } from 'react-dom/client'
import { OfficeDoc } from '../../src/components/OfficeDoc'
import RemoteDocView from '../../src/components/remote/RemoteDocView'
import { SEARCH_DEBOUNCE_MS } from '../../src/components/remote/RemoteText'
import type { OfficeViewerHandle, PresentPlatform, RunningShow } from '../../src/components/present'
import { remoteShowLoader } from '../../src/stream/remote/present-start'
import type { RemoteShowStart } from '../../src/stream/remote/show'
import { CLOSE_NAMES, StreamSessionError } from '../../src/stream/remote/errors'
import type { RemoteOfficeDoc, RemoteRange, RemoteSearchHit } from '../../src/stream/remote/remote-doc'
import type { ViewerController, ViewerEvent } from '../../src/components/controller/types'
import type { RemoteBridge, RemoteHit } from '../../src/components/controller/remoteBridge'
import type { SheetBridge, SheetHost } from '../../src/components/controller/sheetBridge'
import { hubOf } from '../../src/components/controller/sheetHub'
import { createRemoteController } from '../../src/components/controller/remote'
import { pageRange, viewerErrorOf } from '../../src/components/controller/remoteText'
import { OfficePackage } from '../../src/core/zip'
import { parseXlsx } from '../../src/xlsx/parse'
import { buildXlsx } from '../../src/testdata/ooxml-builders'

const H = 400, W = 200, GAP = 16, VIEW = 300
/** The units' height: H unless a test makes them shorter than half the view. */
let unitH = H

/** Resolves 'late' after 100 ms: a race against it asserts an answer that does not wait out a timeout. */
const soon = () => new Promise<'late'>((r) => setTimeout(() => r('late'), 100))

function deferred<T>() {
  let resolve!: (v: T) => void, reject!: (e: unknown) => void
  const promise = new Promise<T>((a, b) => { resolve = a; reject = b })
  return { promise, resolve, reject }
}

type Kind = 'docx' | 'pptx' | 'xlsx'
type SearchOpts = { caseSensitive?: boolean; signal?: AbortSignal; onHits?: (h: RemoteSearchHit[]) => void }
function fakeDoc(o: { kind?: Kind; count?: number; hidden?: readonly number[]; copy?: boolean; present?: boolean; search?: boolean } = {}) {
  const count = o.count ?? 3
  const list = Array.from({ length: count }, (_, i) => (o.hidden?.includes(i) ? { w: W, h: unitH, hidden: true as const } : { w: W, h: unitH }))
  const listeners = new Set<() => void>()
  const ended = deferred<StreamSessionError | undefined>()
  const doc = {
    kind: 'remote',
    manifest: {
      name: `doc.${o.kind ?? 'docx'}`, kind: o.kind ?? 'docx', units: { count, list },
      can: { search: o.search ?? true, copy: o.copy ?? true, print: false, textA11y: false, present: o.present ?? false, notes: false, links: false },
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
    search: vi.fn(async (_q: string, _o?: SearchOpts) => ({ total: 0, truncated: false })),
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

const rect = (top: number, bottom: number, left = 0, width = W) => ({ top, bottom, height: bottom - top, left, right: left + width, width, x: left, y: top, toJSON() {} }) as DOMRect
/** The view's width: as wide as a unit unless a test narrows it (units then scroll sideways by scrollLeft). */
let viewW = W
/**
 * An auto-height host: when set, the scroller is as tall as its content (it never scrolls) and the window is scrolled
 * by this many px; the window is WINDOW_H tall.
 */
let windowY: number | undefined
const WINDOW_H = 600
beforeEach(() => {
  viewW = W
  unitH = H
  windowY = undefined
  vi.spyOn(Element.prototype, 'getBoundingClientRect').mockImplementation(function (this: Element) {
    const el = this as HTMLElement
    const root = el.closest('[data-officeview-root]') as HTMLElement | null
    if (windowY !== undefined && root) {
      const count = root.querySelectorAll('canvas[data-unit]').length
      if (el === root) return rect(-windowY, -windowY + GAP + count * (unitH + GAP), 0, viewW)
      if (el.dataset?.unit !== undefined) {
        const top = GAP + Number(el.dataset.unit) * (unitH + GAP) - windowY
        return rect(top, top + unitH)
      }
    }
    if (el.dataset?.unit === undefined || !root) return rect(0, VIEW, 0, viewW)
    const top = GAP + Number(el.dataset.unit) * (unitH + GAP) - root.scrollTop
    return rect(top, top + unitH, -root.scrollLeft)
  })
})
afterEach(() => { cleanup(); vi.restoreAllMocks() })

const scroller = (v: ReturnType<typeof render>) => v.container.querySelector('[data-officeview-root]') as HTMLElement
/** The scrollTop that puts unit i at the top of the view. */
const topOf = (i: number) => i * (unitH + GAP)

/** As a browser does, the scroller's scrollTop stops at its bottom: content (padding, units, gaps) less the view. */
function clampScroll(el: HTMLElement, count: number) {
  let at = 0
  Object.defineProperty(el, 'scrollTop', { configurable: true, get: () => at, set: (y: number) => { at = Math.max(0, Math.min(y, GAP + count * (unitH + GAP) - VIEW)) } })
}

async function mount(doc: Fake, props: Partial<Parameters<typeof OfficeDoc>[0]> = {}) {
  const ref = createRef<OfficeViewerHandle>()
  const v = render(<OfficeDoc ref={ref} document={asRemote(doc)} __presentPlatform={platform()} {...props} />)
  await waitFor(() => expect(scroller(v)).not.toBeNull())
  clampScroll(scroller(v), doc.manifest.units.count)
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

  it('a pptx stream with a hidden slide: kind slides, count includes the hidden unit, hidden lists it', async () => {
    const { c } = await mount(fakeDoc({ kind: 'pptx', hidden: [1] }))
    expect(await c.outline()).toEqual({ kind: 'slides', count: 3, copyAllowed: true, hidden: [1] })
  })

  it('a pptx stream without hidden slides has an empty hidden list; copy off keeps the list', async () => {
    const plain = await mount(fakeDoc({ kind: 'pptx' }))
    expect(await plain.c.outline()).toEqual({ kind: 'slides', count: 3, copyAllowed: true, hidden: [] })
    plain.v.unmount()
    const locked = await mount(fakeDoc({ kind: 'pptx', hidden: [0, 2], copy: false }))
    expect(await locked.c.outline()).toEqual({ kind: 'slides', count: 3, copyAllowed: false, hidden: [0, 2] })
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
    const session = { slideIndex: 0, state: { order: [0, 1, 2] } } as unknown as RunningShow
    vi.spyOn(remoteShowLoader, 'load').mockResolvedValue({
      runRemoteShow: async (s: RemoteShowStart) => { start = s; s.token.release(); s.callbacks.onStart?.(session); return session },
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

  it('layer() and onSummon() reach the streamed session while it runs; after its end: null and a no-op, and a held listener is not called', async () => {
    let start: RemoteShowStart | undefined
    const layer = document.createElement('div')
    const summons = new Set<() => void>()
    let resolveEnded!: () => void
    const session = {
      slideIndex: 0, state: { order: [0, 1, 2] }, ended: new Promise<void>((r) => { resolveEnded = r }),
      layer: vi.fn(() => layer),
      onSummon: vi.fn((l: () => void) => { summons.add(l); return () => { summons.delete(l) } }),
    } as unknown as RunningShow
    vi.spyOn(remoteShowLoader, 'load').mockResolvedValue({
      runRemoteShow: async (s: RemoteShowStart) => { start = s; s.token.release(); s.callbacks.onStart?.(session); return session },
    } as unknown as typeof import('../../src/stream/remote/show'))
    const { ref, c } = await mount(fakeDoc({ kind: 'pptx', present: true }))
    await act(async () => { await ref.current!.present() })
    const show = c.slideshow()!
    expect(show.layer!()).toBe(layer)
    const l = vi.fn()
    const off = show.onSummon!(l)
    expect(summons.size).toBe(1)
    for (const s of summons) s()
    expect(l).toHaveBeenCalledTimes(1)
    off()
    expect(summons.size).toBe(0)
    const held = vi.fn()
    show.onSummon!(held)
    act(() => { start!.callbacks.onEnd?.() })
    resolveEnded()
    await flushAll()
    for (const s of [...summons]) s()
    expect(held).not.toHaveBeenCalled()
    expect(show.layer!()).toBeNull()
    const late = vi.fn()
    expect(() => show.onSummon!(late)()).not.toThrow()
    expect(summons.has(late)).toBe(false)
  })

  it('a stub session without layer or onSummon: layer() null, onSummon a no-op', async () => {
    const session = { slideIndex: 0, state: { order: [0, 1, 2] }, ended: new Promise<void>(() => {}) } as unknown as RunningShow
    vi.spyOn(remoteShowLoader, 'load').mockResolvedValue({
      runRemoteShow: async (s: RemoteShowStart) => { s.token.release(); s.callbacks.onStart?.(session); return session },
    } as unknown as typeof import('../../src/stream/remote/show'))
    const { ref, c } = await mount(fakeDoc({ kind: 'pptx', present: true }))
    await act(async () => { await ref.current!.present() })
    const show = c.slideshow()!
    expect(show.layer!()).toBeNull()
    expect(() => show.onSummon!(() => {})()).not.toThrow()
  })
})

const flushAll = async () => { for (let i = 0; i < 10; i++) await new Promise((r) => setTimeout(r, 0)) }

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
    // The sheet viewer answers not-ready until its grid has rendered (slow on CI runners).
    await waitFor(() => expect(v.getAllByRole('gridcell').length).toBeGreaterThan(0), { timeout: 20_000 })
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
    await waitFor(() => expect(v.getAllByRole('gridcell').length).toBeGreaterThan(0), { timeout: 20_000 })
    expect(await again.outline()).toMatchObject({ kind: 'sheets', sheets: ['Data'] })
    expect(sheetEvents).toHaveLength(1)
  }, 60_000)
})

/** A units bridge by hand, for the controller's own dispatch: 3 docx units, unit 0 in view. */
function unitsBridge(ref: { current: RemoteBridge | SheetBridge | null }, epoch: number, over: Partial<RemoteBridge> = {}): RemoteBridge {
  return {
    type: 'units', epoch, kind: () => 'docx', units: () => [{ w: W, h: H }, { w: W, h: H }, { w: W, h: H }],
    ended: () => false, copyAllowed: () => true, copy: async (r) => ('anchor' in r ? `unit ${r.anchor.unit}` : ''),
    currentUnit: () => 0, scrollToUnit: () => {}, unitInView: (u) => u === 0, presenting: () => false, show: () => null,
    searchAllowed: () => true, query: () => '', queryRev: () => 0, caseSensitive: () => false, setQuery: () => {},
    searchSettled: () => true, hits: () => [], searchDone: () => undefined, searchError: () => undefined,
    activeHit: () => -1, setActiveHit: () => {}, hitInView: () => false,
    subscribe: hubOf(ref).subscribe,
    ...over,
  }
}

/**
 * A units bridge's find state by hand: the test settles searches, types as the person, and says which hits are in
 * view. `setQuery` behaves as the view's: the same text and case, not failed, is no edit; '' closes; the edit commits
 * (and notifies) after the call.
 */
function finder(ref: { current: RemoteBridge | SheetBridge | null }) {
  const s = { q: '', cs: false, rev: 0, settled: 0, hits: [] as RemoteHit[], done: undefined as { total: number; truncated: boolean } | undefined, error: undefined as string | undefined, active: 0, allowed: true, inView: new Set<number>() }
  const edit = (q: string, cs: boolean) => { s.q = q; s.cs = cs; s.rev++; s.hits = []; s.done = undefined; s.error = undefined; s.active = 0; if (!q) s.settled = s.rev }
  const notify = () => act(() => hubOf(ref).notify())
  const members: Partial<RemoteBridge> = {
    searchAllowed: () => s.allowed, query: () => s.q, queryRev: () => s.rev, caseSensitive: () => s.cs,
    setQuery: vi.fn((q: string, cs: boolean) => { if (q === s.q && cs === s.cs && !(s.settled === s.rev && s.error)) return; edit(q, cs); queueMicrotask(() => hubOf(ref).notify()) }),
    searchSettled: () => s.settled === s.rev, hits: () => s.hits, searchDone: () => s.done, searchError: () => s.error,
    activeHit: () => (s.hits.length ? s.active : -1), setActiveHit: vi.fn((i: number) => { s.active = i }), hitInView: (i: number) => s.inView.has(i),
  }
  return {
    s, members, notify,
    settle(hits: RemoteHit[]) { s.hits = hits; s.done = { total: hits.length, truncated: false }; s.settled = s.rev; notify() },
    type(q: string) { edit(q, false); notify() },
  }
}
const rhit = (unit: number, y: number): RemoteHit => ({ unit, rects: [{ x: 10, y, w: 20, h: 10 }] })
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
    const { ref, c, publish } = rig()
    const first = c.outline()
    publish(unitsBridge(ref, 1))
    expect(await first).toMatchObject({ kind: 'document', count: 3 })
    const r2 = rig()
    const waiting = r2.c.outline()
    r2.host.n++
    r2.host.on?.()
    // At the host's wake-up, not at READY_MS.
    expect(await Promise.race([waiting, soon()])).toMatchObject({ error: 'document-changed' })
  })

  /** A units bridge whose view moves only when the test says so: `at` is the unit in view. */
  function slow(ref: { current: RemoteBridge | SheetBridge | null }, epoch: number) {
    const state = { at: 0, allowed: true, ended: false }
    const b = unitsBridge(ref, epoch, { currentUnit: () => state.at, unitInView: (u) => u === state.at, scrollToUnit: vi.fn(), copyAllowed: () => state.allowed, ended: () => state.ended })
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

/** A hit on unit `unit` at page y `y`, as the server sends it. */
const hit = (unit: number, y: number): RemoteSearchHit => ({ unit, rects: [{ x: 10, y, width: 20, height: 10 }] })
/** The fake server answers each query from the table (case ignored by the table). */
function answers(doc: Fake, table: Record<string, RemoteSearchHit[]>) {
  doc.search.mockImplementation(async (q: string, o?: SearchOpts) => {
    const h = table[q] ?? []
    o?.onHits?.(h)
    return { total: h.length, truncated: false }
  })
}
const input = (v: ReturnType<typeof render>) => v.container.querySelector('input[aria-label="Search document"]') as HTMLInputElement | null
const statusOf = (v: ReturnType<typeof render>) => v.getByTestId('officeview-search-status').textContent

describe('search on a streamed units document', () => {
  it('opens the bar with the query, highlights as if typed, and returns positions in the bar\'s order', async () => {
    const doc = fakeDoc()
    answers(doc, { alpha: [hit(2, 100), hit(0, 50), hit(1, 20)] })
    const { v, c } = await mount(doc)
    const got = await c.search('alpha')
    expect(got).toEqual({ query: 'alpha', total: 3, matches: [{ index: 0, page: 0 }, { index: 1, page: 1 }, { index: 2, page: 2 }] })
    expect(input(v)!.value).toBe('alpha')
    expect(statusOf(v)).toBe('1 of 3')
    expect(v.container.querySelectorAll('[data-hit]').length).toBe(3)
    // The bar does not take the person's focus, and the view does not move.
    expect(document.activeElement).not.toBe(input(v))
    expect(scroller(v).scrollTop).toBe(0)
    expect(await c.search('alpha', { limit: 1 })).toEqual({ query: 'alpha', total: 3, matches: [{ index: 0, page: 0 }] })
  })

  it('search B straight after a settled search A returns B\'s hits, never A\'s', async () => {
    const doc = fakeDoc()
    answers(doc, { alpha: [hit(0, 50)], beta: [hit(1, 50), hit(2, 100)] })
    const { c } = await mount(doc)
    expect(await c.search('alpha')).toEqual({ query: 'alpha', total: 1, matches: [{ index: 0, page: 0 }] })
    expect(await c.search('beta')).toEqual({ query: 'beta', total: 2, matches: [{ index: 0, page: 1 }, { index: 1, page: 2 }] })
  })

  it('a same-text repeat sends no second doc.search and returns the same result; a case flip sends a new one', async () => {
    const doc = fakeDoc()
    answers(doc, { alpha: [hit(0, 50)] })
    const { c } = await mount(doc)
    const first = await c.search('alpha')
    expect(await c.search('alpha')).toEqual(first)
    expect(doc.search).toHaveBeenCalledTimes(1)
    expect(await c.search('alpha', { caseSensitive: true })).toEqual(first)
    expect(doc.search).toHaveBeenCalledTimes(2)
    expect(doc.search.mock.calls[1]![1]).toMatchObject({ caseSensitive: true })
  })

  it('caseSensitive reaches doc.search; the person\'s typing resets it', async () => {
    const doc = fakeDoc()
    answers(doc, { Alpha: [hit(0, 50)], Alph: [] })
    const { v, c } = await mount(doc)
    await c.search('Alpha', { caseSensitive: true })
    expect(doc.search.mock.calls[0]![1]).toMatchObject({ caseSensitive: true })
    fireEvent.change(input(v)!, { target: { value: 'Alph' } })
    await waitFor(() => expect(doc.search).toHaveBeenCalledTimes(2))
    expect(doc.search.mock.calls[1]![0]).toBe('Alph')
    expect(doc.search.mock.calls[1]![1]!.caseSensitive).not.toBe(true)
  })

  it('doc.search is called exactly once per controller search: one search owner, no parallel request', async () => {
    const doc = fakeDoc()
    answers(doc, { alpha: [hit(0, 50)], beta: [hit(1, 50)] })
    const { c } = await mount(doc)
    await c.search('alpha')
    expect(doc.search).toHaveBeenCalledTimes(1)
    await c.search('beta')
    expect(doc.search).toHaveBeenCalledTimes(2)
    expect(doc.search.mock.calls.map((x) => x[0])).toEqual(['alpha', 'beta'])
  })

  it('hits clear at once when the person changes the query, not after the debounce', async () => {
    const doc = fakeDoc()
    answers(doc, { alpha: [hit(0, 50)] })
    const { v, c } = await mount(doc)
    await c.search('alpha')
    expect(v.container.querySelectorAll('[data-hit]').length).toBe(1)
    fireEvent.change(input(v)!, { target: { value: 'alp' } })
    expect(v.container.querySelectorAll('[data-hit]').length).toBe(0)
    expect(statusOf(v)).not.toBe('1 of 1')
  })

  it('the person typing during the search wait: search-changed, their query kept', async () => {
    const doc = fakeDoc()
    answers(doc, { alpha: [hit(0, 50)], mine: [hit(1, 50)] })
    const { v, c } = await mount(doc)
    const pending = c.search('alpha')
    await waitFor(() => expect(input(v)).not.toBeNull())
    fireEvent.change(input(v)!, { target: { value: 'mine' } })
    expect(await pending).toMatchObject({ error: 'search-changed' })
    expect(input(v)!.value).toBe('mine')
    await waitFor(() => expect(doc.search.mock.calls.map((x) => x[0])).toEqual(['mine']))
  })

  it('the person retyping the same text during the wait: search-changed (revision, not text)', async () => {
    const doc = fakeDoc()
    answers(doc, { alpha: [hit(0, 50)] })
    const { v, c } = await mount(doc)
    const pending = c.search('alpha')
    await waitFor(() => expect(input(v)).not.toBeNull())
    fireEvent.change(input(v)!, { target: { value: 'alph' } })
    fireEvent.change(input(v)!, { target: { value: 'alpha' } })
    expect(await pending).toMatchObject({ error: 'search-changed' })
    expect(input(v)!.value).toBe('alpha')
  })

  it('showMatch(1) brings hit 1 into the scroller\'s own view (centred), "2 of N"; never scrollIntoView; the person\'s Enter still uses it', async () => {
    const into = vi.fn()
    Object.defineProperty(Element.prototype, 'scrollIntoView', { configurable: true, writable: true, value: into })
    try {
      const doc = fakeDoc()
      answers(doc, { alpha: [hit(0, 50), hit(2, 200)] })
      const { v, c, events } = await mount(doc)
      await c.search('alpha')
      expect(await c.showMatch(1)).toEqual({ page: 2 })
      expect(statusOf(v)).toBe('2 of 2')
      // Hit 1's rect (y 200..210 on unit 2) is centred in the 300 px view.
      expect(scroller(v).scrollTop).toBe(GAP + 2 * (H + GAP) + 205 - VIEW / 2)
      expect(v.container.querySelector('[data-hit-active]')!.closest('[data-unit-wrap]')!.getAttribute('data-unit-wrap')).toBe('2')
      expect(into).not.toHaveBeenCalled()
      expect(events.filter((e) => e.type === 'navigate')).toEqual([{ type: 'navigate', page: 2, source: 'controller' }])
      fireEvent.keyDown(input(v)!, { key: 'Enter' })
      expect(statusOf(v)).toBe('1 of 2')
      expect(into).toHaveBeenCalledTimes(1)
    } finally {
      delete (Element.prototype as { scrollIntoView?: unknown }).scrollIntoView
    }
  })

  it('showMatch out of range, or before any search, is no-such-match without moving', async () => {
    const doc = fakeDoc()
    answers(doc, { alpha: [hit(0, 50)] })
    const { v, c } = await mount(doc)
    expect(await c.showMatch(0)).toMatchObject({ error: 'no-such-match' })
    await c.search('alpha')
    expect(await c.showMatch(1)).toMatchObject({ error: 'no-such-match' })
    expect(await c.showMatch(-1)).toMatchObject({ error: 'no-such-match' })
    expect(scroller(v).scrollTop).toBe(0)
  })

  it('a showMatch after the person changed the query is search-changed', async () => {
    const doc = fakeDoc()
    answers(doc, { alpha: [hit(0, 50), hit(1, 50)] })
    const { v, c } = await mount(doc)
    await c.search('alpha')
    fireEvent.change(input(v)!, { target: { value: 'alph' } })
    fireEvent.change(input(v)!, { target: { value: 'alpha' } })
    expect(await c.showMatch(1)).toMatchObject({ error: 'search-changed' })
  })

  it('clearSearch closes the bar and clears the query; an older pending search answers search-changed', async () => {
    const doc = fakeDoc()
    answers(doc, { alpha: [hit(0, 50)] })
    const { v, c, events } = await mount(doc)
    const before = c.search('alpha')
    c.clearSearch()
    expect(await before).toMatchObject({ error: 'search-changed' })
    const during = c.search('alpha')
    await waitFor(() => expect(input(v)).not.toBeNull())
    c.clearSearch()
    expect(await during).toMatchObject({ error: 'search-changed' })
    await waitFor(() => expect(input(v)).toBeNull())
    expect(v.container.querySelectorAll('[data-hit]').length).toBe(0)
    expect(events.filter((e) => e.type === 'search' && e.query === 'alpha')).toEqual([])
  })

  it('empty and over-long queries are refused without a request', async () => {
    const doc = fakeDoc()
    const { v, c } = await mount(doc)
    expect(await c.search('')).toMatchObject({ error: 'empty-query' })
    expect(await c.search('   ')).toMatchObject({ error: 'empty-query' })
    expect(await c.search('x'.repeat(257))).toMatchObject({ error: 'bad-query' })
    await new Promise((r) => setTimeout(r, 250))
    expect(doc.search).not.toHaveBeenCalled()
    expect(input(v)).toBeNull()
  })

  it('can.search false: text-unavailable, no request, no bar', async () => {
    const doc = fakeDoc({ search: false })
    const { v, c } = await mount(doc)
    expect(await c.search('alpha')).toMatchObject({ error: 'text-unavailable' })
    await new Promise((r) => setTimeout(r, 250))
    expect(doc.search).not.toHaveBeenCalled()
    expect(input(v)).toBeNull()
  })

  it('doc.search rejecting rate-limited answers rate-limited; the same query again searches again', async () => {
    const doc = fakeDoc()
    answers(doc, { alpha: [hit(0, 50)] })
    doc.search.mockRejectedValueOnce(new StreamSessionError('rate-limited'))
    const { c } = await mount(doc)
    expect(await c.search('alpha')).toMatchObject({ error: 'rate-limited' })
    expect(await c.search('alpha')).toEqual({ query: 'alpha', total: 1, matches: [{ index: 0, page: 0 }] })
    expect(doc.search).toHaveBeenCalledTimes(2)
  })

  it('search events: the controller\'s query is controller, the person\'s typed one user, a clear controller', async () => {
    const doc = fakeDoc()
    answers(doc, { alpha: [hit(0, 50)], mine: [hit(1, 50), hit(2, 50)] })
    const { v, c, events } = await mount(doc)
    await c.search('alpha')
    fireEvent.change(input(v)!, { target: { value: 'mine' } })
    await waitFor(() => expect(events.filter((e) => e.type === 'search')).toHaveLength(2))
    c.clearSearch()
    await waitFor(() => expect(events.filter((e) => e.type === 'search')).toHaveLength(3))
    expect(events.filter((e) => e.type === 'search')).toEqual([
      { type: 'search', query: 'alpha', total: 1, source: 'controller' },
      { type: 'search', query: 'mine', total: 2, source: 'user' },
      { type: 'search', query: '', total: 0, source: 'controller' },
    ])
  })

  it('after a document swap, the same query again waits for the new document\'s answer', async () => {
    const first = fakeDoc(), second = fakeDoc()
    answers(first, { alpha: [hit(0, 50)] })
    answers(second, { alpha: [hit(1, 50), hit(2, 50)] })
    const { v, c } = await mount(first)
    await c.search('alpha')
    v.rerender(<OfficeDoc document={asRemote(second)} __presentPlatform={platform()} />)
    expect(await c.search('alpha')).toEqual({ query: 'alpha', total: 2, matches: [{ index: 0, page: 1 }, { index: 1, page: 2 }] })
    expect(second.search).toHaveBeenCalledTimes(1)
  })

  it('a document swapped during the search wait: document-changed', async () => {
    const first = fakeDoc(), second = fakeDoc()
    answers(first, { alpha: [hit(0, 50)] })
    const { v, c } = await mount(first)
    const pending = c.search('alpha')
    await waitFor(() => expect(input(v)).not.toBeNull())
    v.rerender(<OfficeDoc document={asRemote(second)} __presentPlatform={platform()} />)
    expect(await pending).toMatchObject({ error: 'document-changed' })
  })
})

describe('search waits under a held controller (hand-made bridge)', () => {
  function rig() {
    const ref: { current: RemoteBridge | SheetBridge | null } = { current: null }
    const c = createRemoteController(ref, { n: 0, up: true })
    const f = finder(ref)
    const state = { ended: false }
    const b = unitsBridge(ref, 1, { ...f.members, ended: () => state.ended })
    act(() => { ref.current = b; hubOf(ref).notify() })
    const publish = (x: RemoteBridge | null) => act(() => { ref.current = x; hubOf(ref).notify() })
    return { ref, c, f, b, state, publish }
  }
  /** A settled search of `alpha` with hits on units 0 and 2. */
  async function searched(r: ReturnType<typeof rig>) {
    const pending = r.c.search('alpha')
    await waitFor(() => expect(r.b.setQuery).toHaveBeenCalled())
    r.f.settle([rhit(0, 50), rhit(2, 100)])
    expect(await pending).toMatchObject({ total: 2 })
  }

  it('the person retyping the same text during the search wait: search-changed', async () => {
    const r = rig()
    const pending = r.c.search('alpha')
    await waitFor(() => expect(r.b.setQuery).toHaveBeenCalledWith('alpha', false))
    r.f.type('alpha')
    expect(await Promise.race([pending, soon()])).toMatchObject({ error: 'search-changed' })
    expect(r.f.s.q).toBe('alpha')
  })

  it('the person typing before the call resumes from its ready wait: search-changed, nothing set', async () => {
    const r = rig()
    const pending = r.c.search('alpha')
    r.f.type('mine')
    expect(await pending).toMatchObject({ error: 'search-changed' })
    expect(r.b.setQuery).not.toHaveBeenCalled()
    expect(r.f.s.q).toBe('mine')
  })

  it('the person typing during the showMatch wait: search-changed', async () => {
    const r = rig()
    await searched(r)
    const pending = r.c.showMatch(1)
    await waitFor(() => expect(r.b.setActiveHit).toHaveBeenCalledWith(1))
    r.f.type('mine')
    expect(await Promise.race([pending, soon()])).toMatchObject({ error: 'search-changed' })
  })

  it('showMatch picks the hit by identity, not index: a match the view no longer lists is search-changed', async () => {
    const r = rig()
    await searched(r)
    r.f.s.hits = [rhit(0, 50), rhit(2, 999)]
    r.f.notify()
    expect(await r.c.showMatch(1)).toMatchObject({ error: 'search-changed' })
    expect(r.b.setActiveHit).not.toHaveBeenCalled()
  })

  it('showMatch finds its hit where the view lists it now', async () => {
    const r = rig()
    await searched(r)
    r.f.s.hits = [rhit(1, 10), rhit(0, 50), rhit(2, 100)]
    r.f.s.inView.add(2)
    r.f.notify()
    expect(await r.c.showMatch(1)).toEqual({ page: 2 })
    expect(r.b.setActiveHit).toHaveBeenCalledWith(2)
  })

  it('the person stepping to another hit during the showMatch wait: not-moved', async () => {
    const r = rig()
    await searched(r)
    const pending = r.c.showMatch(1)
    await waitFor(() => expect(r.b.setActiveHit).toHaveBeenCalledWith(1))
    r.f.s.active = 0
    r.f.s.inView.add(0)
    r.f.notify()
    expect(await pending).toMatchObject({ error: 'not-moved' })
  })

  it('a hit the view cannot bring into view: not-moved', async () => {
    const r = rig()
    await searched(r)
    expect(await r.c.showMatch(1)).toMatchObject({ error: 'not-moved' })
  })

  it('a document swap during the search wait, and during the showMatch wait: document-changed at once', async () => {
    const r = rig()
    const pending = r.c.search('alpha')
    await waitFor(() => expect(r.b.setQuery).toHaveBeenCalled())
    r.publish(unitsBridge(r.ref, 2))
    expect(await Promise.race([pending, soon()])).toMatchObject({ error: 'document-changed' })
    const s = rig()
    await searched(s)
    const move = s.c.showMatch(1)
    await waitFor(() => expect(s.b.setActiveHit).toHaveBeenCalled())
    s.publish(unitsBridge(s.ref, 2))
    expect(await Promise.race([move, soon()])).toMatchObject({ error: 'document-changed' })
  })

  it('the session ending during the search wait, and during the showMatch wait: document-changed at once', async () => {
    const r = rig()
    const pending = r.c.search('alpha')
    await waitFor(() => expect(r.b.setQuery).toHaveBeenCalled())
    r.state.ended = true
    r.f.notify()
    expect(await Promise.race([pending, soon()])).toMatchObject({ error: 'document-changed' })
    const s = rig()
    await searched(s)
    const move = s.c.showMatch(1)
    await waitFor(() => expect(s.b.setActiveHit).toHaveBeenCalled())
    s.state.ended = true
    s.f.notify()
    expect(await Promise.race([move, soon()])).toMatchObject({ error: 'document-changed' })
  })

  it('search turned off by a resume during the search wait: text-unavailable', async () => {
    const r = rig()
    const pending = r.c.search('alpha')
    await waitFor(() => expect(r.b.setQuery).toHaveBeenCalled())
    r.f.s.allowed = false
    r.f.settle([rhit(0, 50)])
    expect(await pending).toMatchObject({ error: 'text-unavailable' })
  })

  it('a search that never settles: not-ready after the wait', async () => {
    vi.useFakeTimers()
    try {
      const r = rig()
      const pending = r.c.search('alpha')
      await vi.advanceTimersByTimeAsync(60_000)
      expect(await pending).toMatchObject({ error: 'not-ready' })
    } finally {
      vi.useRealTimers()
    }
  })

  it('a later search wins over an earlier one still waiting: the earlier answers search-changed', async () => {
    const r = rig()
    const a = r.c.search('alpha')
    await waitFor(() => expect(r.b.setQuery).toHaveBeenCalledWith('alpha', false))
    const b = r.c.search('beta')
    await waitFor(() => expect(r.b.setQuery).toHaveBeenCalledWith('beta', false))
    expect(await a).toMatchObject({ error: 'search-changed' })
    r.f.settle([rhit(1, 5)])
    expect(await b).toEqual({ query: 'beta', total: 1, matches: [{ index: 0, page: 1 }] })
  })
})

describe('Task 1 review follow-ups', () => {
  it('M1: a target in view that cannot become the tracked page says the view is as close as it can scroll', async () => {
    const ref: { current: RemoteBridge | SheetBridge | null } = { current: null }
    const c = createRemoteController(ref, { n: 0, up: true })
    act(() => { ref.current = unitsBridge(ref, 1, { unitInView: () => true }); hubOf(ref).notify() })
    const got = await c.goTo({ page: 2 })
    expect(got).toMatchObject({ error: 'not-moved' })
    expect((got as { message: string }).message).toContain('as close as the view can scroll')
    expect((got as { message: string }).message).not.toContain('host')
  })

  it('M3: every session close name is terminal (document-changed) except rate-limited and policy-refused', () => {
    for (const name of Object.values(CLOSE_NAMES)) {
      const want = name === 'rate-limited' ? 'rate-limited' : name === 'policy-refused' ? 'not-ready' : 'document-changed'
      expect([name, viewerErrorOf(new StreamSessionError(name)).error]).toEqual([name, want])
    }
  })

  it('M6: where().presenting resets when the session ends during a show', async () => {
    vi.spyOn(remoteShowLoader, 'load').mockResolvedValue({
      runRemoteShow: async (s: RemoteShowStart) => { const session = { slideIndex: 0, state: { order: [0, 1, 2] } } as unknown as RunningShow; s.token.release(); s.callbacks.onStart?.(session); return session },
    } as unknown as typeof import('../../src/stream/remote/show'))
    const doc = fakeDoc({ kind: 'pptx', present: true })
    const { ref, c } = await mount(doc)
    await act(async () => { await ref.current!.present() })
    expect(c.where().presenting).toBe(true)
    await doc.end(new StreamSessionError('revoked'))
    expect(c.where().presenting).toBe(false)
  })

  it('M7: text on a copy-off document checks the page first', async () => {
    const doc = fakeDoc({ copy: false })
    const { c } = await mount(doc)
    expect(await c.text({ page: 9 })).toMatchObject({ error: 'no-such-page' })
    expect(await c.text({ page: 0 })).toMatchObject({ error: 'text-unavailable' })
  })

  it('M9: where() before a bridge publishes, and after the session ended (pinned as is)', async () => {
    const ref: { current: RemoteBridge | SheetBridge | null } = { current: null }
    const c = createRemoteController(ref, { n: 0, up: true })
    expect(c.where()).toEqual({ kind: 'document', page: 0, count: 0, presenting: false })
    const doc = fakeDoc({ kind: 'pptx' })
    const m = await mount(doc)
    await doc.end(new StreamSessionError('revoked'))
    expect(m.c.where()).toEqual({ kind: 'slides', page: 0, count: 3, presenting: false })
  })
})

describe('Task 2 review follow-ups', () => {
  it('m1: clearSearch closes a find bar the person opened and left empty', async () => {
    const { v, c } = await mount(fakeDoc())
    fireEvent.keyDown(scroller(v), { key: 'f', ctrlKey: true })
    await waitFor(() => expect(input(v)).not.toBeNull())
    expect(input(v)!.value).toBe('')
    act(() => c.clearSearch())
    await waitFor(() => expect(input(v)).toBeNull())
  })

  it('m2: an edit before the next commit cancels the previous query\'s pending debounce: no search for the old query', async () => {
    const doc = fakeDoc()
    answers(doc, { alpha: [hit(0, 50)] })
    const { v, c } = await mount(doc)
    fireEvent.keyDown(scroller(v), { key: 'f', ctrlKey: true })
    await waitFor(() => expect(input(v)).not.toBeNull())
    fireEvent.change(input(v)!, { target: { value: 'alpha' } })
    // The clear's edit has not committed when alpha's debounce would fire.
    await act(async () => { c.clearSearch(); await new Promise((r) => setTimeout(r, SEARCH_DEBOUNCE_MS + 50)) })
    await act(async () => { await new Promise((r) => setTimeout(r, SEARCH_DEBOUNCE_MS + 50)) })
    expect(doc.search).not.toHaveBeenCalled()
    expect(input(v)).toBeNull()
  })

  it('m6: showMatch scrolls a hit off screen sideways into the view, centred; one it cannot reach is not-moved', async () => {
    const doc = fakeDoc()
    answers(doc, { alpha: [hit(0, 50), { unit: 0, rects: [{ x: 150, y: 60, width: 20, height: 10 }] }] })
    const { v, c } = await mount(doc)
    viewW = 100
    await c.search('alpha')
    expect(await c.showMatch(1)).toEqual({ page: 0 })
    // Hit 1's box (x 150..170) is centred in the 100 px wide view.
    expect(scroller(v).scrollLeft).toBe(160 - 50)
    expect(await c.showMatch(0)).toEqual({ page: 0 })
    expect(scroller(v).scrollLeft).toBe(0)
    Object.defineProperty(scroller(v), 'scrollLeft', { configurable: true, get: () => 0, set: () => {} })
    expect(await c.showMatch(1)).toMatchObject({ error: 'not-moved' })
  })

  it('m7: a resume restarting the search during the search wait: the re-delivered result, not an empty one', async () => {
    const doc = fakeDoc()
    const gate = deferred<void>()
    doc.search.mockImplementation(async (_q: string, o?: SearchOpts) => {
      o?.onHits?.([hit(0, 50)])
      await gate.promise
      // The session resumed: the server restarts the search and delivers its hits again.
      o?.onHits?.([])
      o?.onHits?.([hit(0, 50), hit(1, 50)])
      return { total: 2, truncated: false }
    })
    const { c } = await mount(doc)
    const pending = c.search('alpha')
    await waitFor(() => expect(doc.search).toHaveBeenCalled())
    await act(async () => { await new Promise((r) => setTimeout(r, 20)) })
    gate.resolve()
    expect(await pending).toEqual({ query: 'alpha', total: 2, matches: [{ index: 0, page: 0 }, { index: 1, page: 1 }] })
  })
})

describe('final review fix wave: units shorter than half the view (I1)', () => {
  // 100 px units in a 300 px view: two units and part of a third show at once.
  beforeEach(() => { unitH = 100 })

  it('goTo a middle unit succeeds and where().page is the target', async () => {
    const { v, c, events } = await mount(fakeDoc({ count: 6 }))
    expect(await c.goTo({ page: 2 })).toEqual({ kind: 'document', page: 2, count: 6, presenting: false })
    expect(scroller(v).scrollTop).toBe(topOf(2))
    expect(c.where().page).toBe(2)
    expect(events).toEqual([{ type: 'navigate', page: 2, source: 'controller' }])
  })

  it('the last unit, which cannot reach the top: the scroll stops at the bottom, units 4 and 5 tie, and goTo is not-moved at the end (accepted limit)', async () => {
    const { v, c } = await mount(fakeDoc({ count: 6 }))
    const got = await c.goTo({ page: 5 })
    // 16 + 6 × 116 − 300: the browser's maximum scrollTop.
    expect(scroller(v).scrollTop).toBe(412)
    expect(got).toMatchObject({ error: 'not-moved' })
    expect((got as { message: string }).message).toContain('as close as the view can scroll')
    expect(c.where().page).toBe(4)
  })

  it('goTo a slide of a short deck succeeds', async () => {
    const { c } = await mount(fakeDoc({ kind: 'pptx', count: 6 }))
    expect(await c.goTo({ slide: 3 })).toMatchObject({ kind: 'slides', page: 3 })
  })

  it('text({ reveal: true }) of a middle unit returns its text, one copy op', async () => {
    const doc = fakeDoc({ count: 6 })
    const { c } = await mount(doc)
    expect(await c.text({ page: 3 }, { reveal: true })).toEqual({ text: 'text of unit 3' })
    expect(c.where().page).toBe(3)
    expect(doc.copy).toHaveBeenCalledTimes(1)
  })

  it('the most visible unit is current, ties to the first: a person scroll between units', async () => {
    const { v, c } = await mount(fakeDoc({ count: 6 }))
    const s = scroller(v)
    // Unit 1 shows 30 px, unit 2 its whole 100 px, unit 3 100 px, unit 4 34 px.
    s.scrollTop = topOf(1) + 86
    fireEvent.scroll(s)
    expect(c.where().page).toBe(2)
  })

  it('a target the scroller cannot reach: goTo and a text reveal are not-moved, and the reveal spends no copy op', async () => {
    const doc = fakeDoc({ count: 6 })
    const { v, c, events } = await mount(doc)
    Object.defineProperty(scroller(v), 'scrollTop', { configurable: true, get: () => 0, set: () => {} })
    expect(await c.goTo({ page: 4 })).toMatchObject({ error: 'not-moved' })
    expect(await c.text({ page: 4 }, { reveal: true })).toMatchObject({ error: 'not-moved' })
    expect(doc.copy).not.toHaveBeenCalled()
    expect(events).toEqual([])
  })
})

describe('final review fix wave: a session that ended (Minor 1)', () => {
  it('calls after the end say the session ended and the host must reopen, not that another document opened', async () => {
    const doc = fakeDoc()
    const { c } = await mount(doc)
    await doc.end(new StreamSessionError('revoked'))
    for (const got of [await c.outline(), await c.text({ page: 0 }), await c.goTo({ page: 1 }), await c.search('alpha')]) {
      expect(got).toEqual({ error: 'document-changed', message: 'the stream session ended; the host must reopen the document' })
    }
    expect(doc.copy).not.toHaveBeenCalled()
  })

  it('a call in flight when the session ends says the session ended', async () => {
    const doc = fakeDoc()
    const { c } = await mount(doc)
    doc.copy.mockReturnValueOnce(new Promise(() => {}))
    const pending = c.text({ page: 0 })
    await waitFor(() => expect(doc.copy).toHaveBeenCalledTimes(1))
    await doc.end(new StreamSessionError('revoked'))
    expect(await pending).toEqual({ error: 'document-changed', message: 'the stream session ended; the host must reopen the document' })
  })

  it('a swap to another document still says another document opened', async () => {
    const first = fakeDoc(), second = fakeDoc()
    const { v, c } = await mount(first)
    first.copy.mockReturnValueOnce(new Promise(() => {}))
    const pending = c.text({ page: 0 })
    await waitFor(() => expect(first.copy).toHaveBeenCalledTimes(1))
    v.rerender(<OfficeDoc document={asRemote(second)} __presentPlatform={platform()} />)
    expect(await pending).toEqual({ error: 'document-changed', message: 'the viewer opened another document during the call' })
  })
})

describe('final review fix wave: tiles search and clearSearch in one sequence (I2)', () => {
  /** A tiles sheet bridge with a find query: setQuery as the viewer's (the same text is no edit; the edit notifies after the call). */
  function finding(ref: { current: RemoteBridge | SheetBridge | null }, epoch: number) {
    const s = { q: '', rev: 0 }
    const b: SheetBridge = {
      ...sheetBridge(ref, epoch),
      query: () => s.q, queryRev: () => s.rev,
      setQuery: vi.fn((q: string) => { if (q === s.q) return; s.q = q; s.rev++; queueMicrotask(() => hubOf(ref).notify()) }),
    }
    return { b, s }
  }
  function rig() {
    const ref: { current: RemoteBridge | SheetBridge | null } = { current: null }
    const c = createRemoteController(ref, { n: 0, up: true })
    const publish = (b: RemoteBridge | SheetBridge | null) => act(() => { ref.current = b; hubOf(ref).notify() })
    return { ref, c, publish }
  }

  it('published: search then clearSearch in the same tick: the search is search-changed, the bar stays empty', async () => {
    const { ref, c, publish } = rig()
    const f = finding(ref, 1)
    publish(f.b)
    const p = c.search('x')
    c.clearSearch()
    expect(await p).toMatchObject({ error: 'search-changed' })
    await act(async () => {})
    expect(f.s.q).toBe('')
    expect(f.b.setQuery).not.toHaveBeenCalledWith('x')
  })

  it('not yet published: search then clearSearch in the same tick, then the bridge publishes: search-changed, the bar stays empty', async () => {
    const { ref, c, publish } = rig()
    const p = c.search('x')
    c.clearSearch()
    const f = finding(ref, 1)
    publish(f.b)
    expect(await p).toMatchObject({ error: 'search-changed' })
    await act(async () => {})
    expect(f.s.q).toBe('')
    expect(f.b.setQuery).not.toHaveBeenCalledWith('x')
  })

  it('two overlapping searches, published and not yet published: the later wins, the earlier is search-changed', async () => {
    for (const early of [false, true]) {
      const { ref, c, publish } = rig()
      const f = finding(ref, 1)
      if (!early) publish(f.b)
      const a = c.search('x'), b = c.search('y')
      if (early) publish(f.b)
      expect(await a).toMatchObject({ error: 'search-changed' })
      expect(await b).toEqual({ query: 'y', total: 0, matches: [] })
      expect(f.s.q).toBe('y')
      expect(f.b.setQuery).not.toHaveBeenCalledWith('x')
    }
  })

  it('a search waiting for the bridge, then one made once it published: the later wins', async () => {
    const { ref, c, publish } = rig()
    const f = finding(ref, 1)
    const a = c.search('x')
    publish(f.b)
    const b = c.search('y')
    expect(await a).toMatchObject({ error: 'search-changed' })
    expect(await b).toEqual({ query: 'y', total: 0, matches: [] })
    expect(f.s.q).toBe('y')
  })
})

describe('final review fix wave: wording (Minor 5)', () => {
  it('a units search the server refuses as text-unavailable says search is not allowed, not copying', async () => {
    const ref: { current: RemoteBridge | SheetBridge | null } = { current: null }
    const c = createRemoteController(ref, { n: 0, up: true })
    const f = finder(ref)
    const b = unitsBridge(ref, 1, f.members)
    act(() => { ref.current = b; hubOf(ref).notify() })
    const pending = c.search('alpha')
    await waitFor(() => expect(b.setQuery).toHaveBeenCalled())
    f.s.error = 'text-unavailable'
    f.s.settled = f.s.rev
    f.notify()
    const got = await pending
    expect(got).toMatchObject({ error: 'text-unavailable' })
    expect((got as { message: string }).message).toBe('search is not allowed for this document')
  })

  it('a stream sheet still loading after the wait says the sheet is loading, not its table and pivot styles', async () => {
    vi.useFakeTimers()
    try {
      const ref: { current: RemoteBridge | SheetBridge | null } = { current: null }
      const c = createRemoteController(ref, { n: 0, up: true })
      ref.current = { ...sheetBridge(ref, 1), sheetText: () => true, stylesReady: () => false }
      const pending = c.cells('Tiles', 'A1')
      await vi.advanceTimersByTimeAsync(60_000)
      const got = await pending
      expect(got).toMatchObject({ error: 'not-ready' })
      expect((got as { message: string }).message).toBe('the sheet is still loading; try again')
    } finally {
      vi.useRealTimers()
    }
  })
})

describe('final review fix wave: A to B to A (Minor 3)', () => {
  it('back on the same document before the other\'s search settles: a search of the same text waits for the re-search', async () => {
    const a = fakeDoc(), b = fakeDoc()
    answers(a, { alpha: [hit(1, 50), hit(2, 50)] })
    b.search.mockImplementation(() => new Promise(() => {}))
    const { v, c } = await mount(a)
    expect(await c.search('alpha')).toMatchObject({ total: 2 })
    // The person retypes the query: it is theirs now, so it is searched on the next document too (Codex round 1, F4).
    fireEvent.change(input(v)!, { target: { value: 'alph' } })
    fireEvent.change(input(v)!, { target: { value: 'alpha' } })
    await waitFor(() => expect(a.search).toHaveBeenCalledTimes(2))
    v.rerender(<OfficeDoc document={asRemote(b)} __presentPlatform={platform()} />)
    await waitFor(() => expect(b.search).toHaveBeenCalledTimes(1))
    v.rerender(<OfficeDoc document={asRemote(a)} __presentPlatform={platform()} />)
    expect(await c.search('alpha')).toEqual({ query: 'alpha', total: 2, matches: [{ index: 0, page: 1 }, { index: 1, page: 2 }] })
    expect(a.search).toHaveBeenCalledTimes(3)
  })

  it('Codex round 1 F4: a controller query, A to B to A: B is never searched, and back on A a search answers in full', async () => {
    const a = fakeDoc(), b = fakeDoc()
    answers(a, { alpha: [hit(1, 50), hit(2, 50)] })
    const { v, c } = await mount(a)
    expect(await c.search('alpha')).toMatchObject({ total: 2 })
    v.rerender(<OfficeDoc document={asRemote(b)} __presentPlatform={platform()} />)
    await act(async () => { await new Promise((r) => setTimeout(r, SEARCH_DEBOUNCE_MS + 50)) })
    expect(b.search).not.toHaveBeenCalled()
    v.rerender(<OfficeDoc document={asRemote(a)} __presentPlatform={platform()} />)
    await act(async () => { await new Promise((r) => setTimeout(r, SEARCH_DEBOUNCE_MS + 50)) })
    expect(a.search).toHaveBeenCalledTimes(1)
    expect(await c.search('alpha')).toEqual({ query: 'alpha', total: 2, matches: [{ index: 0, page: 1 }, { index: 1, page: 2 }] })
    expect(a.search).toHaveBeenCalledTimes(2)
    expect(b.search).not.toHaveBeenCalled()
  })
})

describe('browser-run fix: an auto-height host (the scroller is as tall as its content; the window scrolls)', () => {
  beforeEach(() => {
    Object.defineProperty(window, 'innerHeight', { configurable: true, value: WINDOW_H })
  })
  afterEach(() => {
    Object.defineProperty(window, 'innerHeight', { configurable: true, value: 768 })
  })
  async function auto(doc: Fake) {
    const m = await mount(doc)
    windowY = 0
    Object.defineProperty(scroller(m.v), 'scrollTop', { configurable: true, get: () => 0, set: () => {} })
    return m
  }

  it('showMatch of a hit below the window is not-moved and says the host must give the viewer a height; one inside the window succeeds', async () => {
    const doc = fakeDoc()
    answers(doc, { alpha: [hit(0, 50), hit(2, 100)] })
    const { c } = await auto(doc)
    expect(await c.search('alpha')).toMatchObject({ total: 2 })
    const got = await c.showMatch(1)
    expect(got).toMatchObject({ error: 'not-moved' })
    expect((got as { message: string }).message).toContain('the host must give the viewer a height')
    expect(await c.showMatch(0)).toEqual({ page: 0 })
  })

  it('goTo a page below the window is not-moved, and the message does not claim the page is in view', async () => {
    const { c, events } = await auto(fakeDoc())
    const got = await c.goTo({ page: 2 })
    expect(got).toMatchObject({ error: 'not-moved' })
    expect((got as { message: string }).message).not.toContain('is in view')
    expect((got as { message: string }).message).toContain('the host must give the viewer a height')
    expect(events).toEqual([])
  })

  it('where().page is the unit most visible in the window, and follows the window\'s scroll', async () => {
    const { c, events } = await auto(fakeDoc())
    expect(c.where().page).toBe(0)
    // Unit 1 shows 132 px, unit 2 its whole 400 px.
    windowY = 700
    fireEvent.scroll(window)
    expect(c.where().page).toBe(2)
    expect(events).toEqual([{ type: 'navigate', page: 2, source: 'user' }])
  })

  it('a page already in the window: goTo succeeds without scrolling anything', async () => {
    const { c } = await auto(fakeDoc())
    windowY = 700
    expect(await c.goTo({ page: 2 })).toMatchObject({ page: 2 })
    expect(window.scrollY).toBe(0)
  })
})

describe('Codex round 1 (units)', () => {
  it('F1: a copy-enabled stream under allowCopy={false}: outline says no copy, text is text-unavailable, no copy op', async () => {
    const doc = fakeDoc()
    const { c } = await mount(doc, { allowCopy: false })
    expect(await c.outline()).toEqual({ kind: 'document', count: 3, copyAllowed: false })
    expect(await c.text({ page: 0 })).toMatchObject({ error: 'text-unavailable' })
    expect(await c.text({ page: 1 }, { reveal: true })).toMatchObject({ error: 'text-unavailable' })
    expect(doc.copy).not.toHaveBeenCalled()
  })

  it('F1: the host turning allowCopy off while a copy is pending: text-unavailable, the text is not returned', async () => {
    const doc = fakeDoc()
    const gate = deferred<string>()
    doc.copy.mockImplementation(() => gate.promise)
    const { v, c, ref } = await mount(doc)
    const pending = c.text({ page: 0 })
    await waitFor(() => expect(doc.copy).toHaveBeenCalled())
    v.rerender(<OfficeDoc ref={ref} document={asRemote(doc)} __presentPlatform={platform()} allowCopy={false} />)
    gate.resolve('secret')
    const got = await pending
    expect(got).toMatchObject({ error: 'text-unavailable' })
    expect(JSON.stringify(got)).not.toContain('secret')
  })

  function rig() {
    const ref: { current: RemoteBridge | SheetBridge | null } = { current: null }
    const host: SheetHost = { n: 0, up: true }
    const c: ViewerController = createRemoteController(ref, host)
    const publish = (b: RemoteBridge | SheetBridge | null) => act(() => { ref.current = b; hubOf(ref).notify() })
    return { ref, host, c, publish }
  }
  /**
   * A units bridge whose view reaches unit 1 once scrolled; `gap` runs in a microtask queued by reach's last read of the
   * view, so it lands after reach() resolves and before its caller resumes.
   */
  function reaching(ref: { current: RemoteBridge | SheetBridge | null }, gap: () => void) {
    const state = { scrolled: false, reads: 0 }
    const b = unitsBridge(ref, 1, {
      scrollToUnit: () => { state.scrolled = true },
      currentUnit: () => {
        if (!state.scrolled) return 0
        // The wait's predicate reads first; reach's own check after the wait reads second.
        if (++state.reads === 2) queueMicrotask(gap)
        return 1
      },
      unitInView: (u) => (state.scrolled ? u === 1 : u === 0),
      copy: vi.fn(async (r: RemoteRange) => ('anchor' in r ? `unit ${r.anchor.unit}` : '')),
    })
    return b
  }

  it('F2: a swap after a units reveal reached its page, before text resumes: document-changed, no copy op on either', async () => {
    const { ref, c, publish } = rig()
    const next = unitsBridge(ref, 2, { copy: vi.fn(async () => 'B text') })
    const a = reaching(ref, () => { ref.current = next })
    publish(a)
    const got = await c.text({ page: 1 }, { reveal: true })
    expect(got).toMatchObject({ error: 'document-changed' })
    expect(a.copy).not.toHaveBeenCalled()
    expect(next.copy).not.toHaveBeenCalled()
  })

  it('F2: a swap after goTo reached its page, before goTo resumes: document-changed, never the other document\'s position', async () => {
    const { ref, c, publish } = rig()
    const next = unitsBridge(ref, 2, { units: () => [{ w: W, h: H }], currentUnit: () => 0 })
    publish(reaching(ref, () => { ref.current = next }))
    expect(await c.goTo({ page: 1 })).toMatchObject({ error: 'document-changed' })
  })

  it('F2: the session ending after a units reveal reached its page: the ended message, no copy op', async () => {
    const { ref, c, publish } = rig()
    const state = { ended: false }
    const a = reaching(ref, () => { state.ended = true })
    const b = { ...a, ended: () => state.ended }
    publish(b)
    expect(await c.text({ page: 1 }, { reveal: true })).toEqual({ error: 'document-changed', message: 'the stream session ended; the host must reopen the document' })
    expect(a.copy).not.toHaveBeenCalled()
  })

  /** A tiles bridge whose epoch is read live (as the viewer's getter) and whose session can end without a notify. */
  function endable(ref: { current: RemoteBridge | SheetBridge | null }) {
    const state = { epoch: 1, ended: false, armed: false }
    const end = () => { state.ended = true; state.epoch++ }
    const b: SheetBridge = {
      ...sheetBridge(ref, 1),
      get epoch() { return state.epoch },
      sheetText: () => true,
      ended: () => {
        // The remote half's dispatch check reads this: the session then ends before the sheet half resumes.
        if (state.armed) { state.armed = false; queueMicrotask(end) }
        return state.ended
      },
    }
    return { b, state, end }
  }

  it('F3: the session ending after dispatch, before the sheet half resumes: outline is the ended message, not success', async () => {
    const { ref, c, publish } = rig()
    const t = endable(ref)
    publish(t.b)
    expect(await c.outline()).toMatchObject({ kind: 'sheets' })
    t.state.armed = true
    expect(await c.outline()).toEqual({ error: 'document-changed', message: 'the stream session ended; the host must reopen the document' })
  })

  it('F3: the session ending during a tiles read (no notify): the ended message, the cells are not returned', async () => {
    const { ref, c, publish } = rig()
    const t = endable(ref)
    const b: SheetBridge = { ...t.b, get epoch() { return t.state.epoch }, ended: () => t.state.ended, readCells: async () => { t.end(); return { cells: [{ row: 0, col: 0, text: 'secret' }], truncated: false } } }
    publish(b)
    const got = await c.cells('Tiles', 'A1')
    expect(got).toEqual({ error: 'document-changed', message: 'the stream session ended; the host must reopen the document' })
  })
})

describe('Codex round 1 (units): an auto-height viewer entirely below the window (F5)', () => {
  beforeEach(() => {
    Object.defineProperty(window, 'innerHeight', { configurable: true, value: WINDOW_H })
  })
  afterEach(() => {
    Object.defineProperty(window, 'innerHeight', { configurable: true, value: 768 })
  })

  it('goTo({ page: 0 }) and a text reveal of page 0 are not-moved; no copy op is spent', async () => {
    const doc = fakeDoc()
    const m = await mount(doc)
    // The viewer's top is 1000 px below the window's top: nothing of it is visible.
    windowY = -1000
    Object.defineProperty(scroller(m.v), 'scrollTop', { configurable: true, get: () => 0, set: () => {} })
    expect(m.c.where().page).toBe(0)
    expect(await m.c.goTo({ page: 0 })).toMatchObject({ error: 'not-moved' })
    expect(await m.c.text({ page: 0 }, { reveal: true })).toMatchObject({ error: 'not-moved' })
    expect(doc.copy).not.toHaveBeenCalled()
  })
})

describe('Codex round 1 (units): a controller query does not follow the document (F4)', () => {
  const wait = () => act(async () => { await new Promise((r) => setTimeout(r, SEARCH_DEBOUNCE_MS + 50)) })

  it('a search in flight on A when the host swaps to B: document-changed, the bar closes, B is never searched', async () => {
    const a = fakeDoc(), b = fakeDoc()
    a.search.mockImplementation(() => new Promise(() => {}))
    const { v, c } = await mount(a)
    const pending = c.search('alpha')
    await waitFor(() => expect(a.search).toHaveBeenCalledTimes(1))
    v.rerender(<OfficeDoc document={asRemote(b)} __presentPlatform={platform()} />)
    expect(await pending).toMatchObject({ error: 'document-changed' })
    await wait()
    expect(b.search).not.toHaveBeenCalled()
    expect(input(v)).toBeNull()
    expect(c.where()).toMatchObject({ page: 0 })
  })

  it('under StrictMode: the same, and a later controller search on B is searched once', async () => {
    const a = fakeDoc(), b = fakeDoc()
    answers(a, { alpha: [hit(0, 50)] })
    answers(b, { beta: [hit(1, 50)] })
    const ref = createRef<OfficeViewerHandle>()
    const v = render(<StrictMode><OfficeDoc ref={ref} document={asRemote(a)} __presentPlatform={platform()} /></StrictMode>)
    const c = await ref.current!.controller()
    expect(await c.search('alpha')).toMatchObject({ total: 1 })
    v.rerender(<StrictMode><OfficeDoc ref={ref} document={asRemote(b)} __presentPlatform={platform()} /></StrictMode>)
    await wait()
    expect(b.search).not.toHaveBeenCalled()
    expect(input(v)).toBeNull()
    expect(await c.search('beta')).toEqual({ query: 'beta', total: 1, matches: [{ index: 0, page: 1 }] })
    expect(b.search).toHaveBeenCalledTimes(1)
  })

  it('a query the person typed on A is searched on B (unchanged)', async () => {
    const a = fakeDoc(), b = fakeDoc()
    const { v } = await mount(a)
    fireEvent.keyDown(scroller(v), { key: 'f', ctrlKey: true })
    await waitFor(() => expect(input(v)).not.toBeNull())
    fireEvent.change(input(v)!, { target: { value: 'mine' } })
    await waitFor(() => expect(a.search).toHaveBeenCalledTimes(1))
    v.rerender(<OfficeDoc document={asRemote(b)} __presentPlatform={platform()} />)
    await waitFor(() => expect(b.search).toHaveBeenCalledTimes(1))
    expect(b.search.mock.calls[0]![0]).toBe('mine')
    expect(input(v)!.value).toBe('mine')
  })
})

describe('Codex round 2 (units)', () => {
  function rig() {
    const ref: { current: RemoteBridge | SheetBridge | null } = { current: null }
    const c: ViewerController = createRemoteController(ref, { n: 0, up: true })
    const publish = (b: RemoteBridge | SheetBridge | null) => act(() => { ref.current = b; hubOf(ref).notify() })
    return { ref, c, publish }
  }
  /** Reaches unit 1 once scrolled; reach's own last read queues `gap`, which runs before the caller resumes. */
  function reaching(ref: { current: RemoteBridge | SheetBridge | null }, gap: (s: { away: boolean }) => void) {
    const state = { scrolled: false, reads: 0, away: false }
    const b = unitsBridge(ref, 1, {
      scrollToUnit: () => { state.scrolled = true },
      currentUnit: () => {
        if (!state.scrolled || state.away) return 0
        if (++state.reads === 2) queueMicrotask(() => gap(state))
        return 1
      },
      unitInView: (u) => (state.scrolled && !state.away ? u === 1 : u === 0),
      copy: vi.fn(async (r: RemoteRange) => ('anchor' in r ? `unit ${r.anchor.unit}` : '')),
    })
    return b
  }

  it('Minor 1: the person scrolling away after goTo reached its page, before goTo resumes: not-moved, not their page', async () => {
    const { ref, c, publish } = rig()
    publish(reaching(ref, (s) => { s.away = true }))
    const got = await c.goTo({ page: 1 })
    expect(got).toMatchObject({ error: 'not-moved' })
    expect((got as { message: string }).message).toContain('moved away from page 1')
  })

  it('Minor 1: the same before a text reveal resumes: not-moved, no copy op', async () => {
    const { ref, c, publish } = rig()
    const b = reaching(ref, (s) => { s.away = true })
    publish(b)
    expect(await c.text({ page: 1 }, { reveal: true })).toMatchObject({ error: 'not-moved' })
    expect(b.copy).not.toHaveBeenCalled()
  })

  it('Important 1: copy turned off after the sheet half\'s last check, before the result is handed back: text-unavailable', async () => {
    const { ref, c, publish } = rig()
    const state = { allowed: true, read: false, queued: false }
    const b: SheetBridge = {
      ...sheetBridge(ref, 1),
      copyAllowed: () => {
        if (state.read && !state.queued) { state.queued = true; queueMicrotask(() => { state.allowed = false }) }
        return state.allowed
      },
      readCells: async () => { state.read = true; return { cells: [{ row: 0, col: 0, text: 'secret' }], truncated: false } },
    }
    publish(b)
    const got = await c.cells('Tiles', 'A1')
    expect(got).toMatchObject({ error: 'text-unavailable' })
    expect(JSON.stringify(got)).not.toContain('secret')
  })

  it('Minor 2: a scroller entirely left of the window: a wide canvas straddling the window edge is not in view, goTo is not-moved', async () => {
    const { c, v } = await mount(fakeDoc())
    const base = vi.mocked(Element.prototype.getBoundingClientRect).getMockImplementation()!
    vi.mocked(Element.prototype.getBoundingClientRect).mockImplementation(function (this: Element) {
      const r = base.call(this)
      const el = this as HTMLElement
      if (el === scroller(v)) return rect(r.top, r.bottom, -500, 200)
      if (el.dataset?.unit !== undefined) return rect(r.top, r.bottom, -100, 400)
      return r
    })
    expect(await c.goTo({ page: 0 })).toMatchObject({ error: 'not-moved' })
  })

  it('Important 2: a controller query on A not yet committed when B commits first: B is never searched', async () => {
    const a = fakeDoc(), b = fakeDoc()
    const link: { current: RemoteBridge | SheetBridge | null } = { current: null }
    const host = document.createElement('div')
    document.body.appendChild(host)
    const root = createRoot(host)
    try {
      await act(async () => { root.render(<RemoteDocView document={asRemote(a)} controllerRef={link} />) })
      const bridge = link.current as RemoteBridge
      expect(bridge.type).toBe('units')
      // The controller's edit is queued at a lower priority (a transition); the host commits B synchronously first.
      startTransition(() => bridge.setQuery('alpha', false))
      flushSync(() => { root.render(<RemoteDocView document={asRemote(b)} controllerRef={link} />) })
      await act(async () => {})
      await act(async () => { await new Promise((r) => setTimeout(r, SEARCH_DEBOUNCE_MS + 100)) })
      expect(b.search).not.toHaveBeenCalled()
      expect(a.search).not.toHaveBeenCalled()
      expect(host.querySelector('input[aria-label="Search document"]')).toBeNull()
    } finally {
      act(() => root.unmount())
      host.remove()
    }
  })
})

describe('Codex round 3 (units): a controller find edit made on A, then the host commits another document', () => {
  const box = (host: HTMLElement) => host.querySelector('input[aria-label="Search document"]') as HTMLInputElement | null
  /** A units view on its own root, so the host can commit synchronously (flushSync) while a controller edit waits. */
  async function rooted(first: Fake) {
    const link: { current: RemoteBridge | SheetBridge | null } = { current: null }
    const host = document.createElement('div')
    document.body.appendChild(host)
    const root = createRoot(host)
    const show = (d: Fake) => <RemoteDocView document={asRemote(d)} controllerRef={link} />
    await act(async () => { root.render(show(first)) })
    const settle = () => act(async () => { await new Promise((r) => setTimeout(r, SEARCH_DEBOUNCE_MS + 100)) })
    /** The person opens the bar and types `q`, and its search answers. */
    const type = async (q: string) => {
      fireEvent.keyDown(host.querySelector('[data-officeview-root]')!, { key: 'f', ctrlKey: true })
      await waitFor(() => expect(box(host)).not.toBeNull())
      fireEvent.change(box(host)!, { target: { value: q } })
      await settle()
    }
    return {
      host, link, type, settle,
      bridge: () => link.current as RemoteBridge,
      swap: (d: Fake) => flushSync(() => { root.render(show(d)) }),
      done: () => { act(() => root.unmount()); host.remove() },
    }
  }

  it('(1) A to B to A, the same document object: the query made on the first visit is dropped; A is not searched', async () => {
    const a = fakeDoc(), b = fakeDoc()
    const r = await rooted(a)
    try {
      const bridge = r.bridge()
      startTransition(() => bridge.setQuery('alpha', false))
      r.swap(b)
      r.swap(a)
      await act(async () => {})
      await r.settle()
      expect(a.search).not.toHaveBeenCalled()
      expect(b.search).not.toHaveBeenCalled()
      expect(box(r.host)).toBeNull()
      expect(r.bridge().query()).toBe('')
    } finally { r.done() }
  })

  // Round 4: the find state is a store, so an edit made under startTransition lands on A at once (it replaces the
  // person's query there, as a committed controller search always did); B then drops it by the carry rule (F4).
  it('(2a) the person\'s query on A, a controller search made in a transition, then B: the search took A\'s bar; B closes it and is sent nothing', async () => {
    const a = fakeDoc(), b = fakeDoc()
    answers(a, { mine: [hit(0, 50)] })
    answers(b, { mine: [hit(1, 50)] })
    const r = await rooted(a)
    try {
      await r.type('mine')
      expect(a.search).toHaveBeenCalledTimes(1)
      const bridge = r.bridge()
      startTransition(() => bridge.setQuery('alpha', false))
      expect(bridge.query()).toBe('alpha')
      r.swap(b)
      await act(async () => {})
      await r.settle()
      expect(box(r.host)).toBeNull()
      expect(r.bridge().query()).toBe('')
      expect(b.search).not.toHaveBeenCalled()
      expect(a.search.mock.calls.map((c) => c[0])).toEqual(['mine'])
    } finally { r.done() }
  })

  it('(2b) the same with a clearSearch made in a transition: the bar closed on A; B shows and searches nothing', async () => {
    const a = fakeDoc(), b = fakeDoc()
    answers(a, { mine: [hit(0, 50)] })
    answers(b, { mine: [hit(1, 50)] })
    const r = await rooted(a)
    try {
      await r.type('mine')
      const bridge = r.bridge()
      startTransition(() => bridge.setQuery('', false))
      expect(bridge.query()).toBe('')
      r.swap(b)
      await act(async () => {})
      await r.settle()
      expect(box(r.host)).toBeNull()
      expect(r.bridge().query()).toBe('')
      expect(b.search).not.toHaveBeenCalled()
    } finally { r.done() }
  })

  it('(3) a setActive made on A in a transition does not change B: B\'s first hit is the active one once its search answers', async () => {
    const a = fakeDoc(), b = fakeDoc()
    answers(a, { mine: [hit(0, 50), hit(1, 50), hit(2, 50)] })
    answers(b, { mine: [hit(0, 60), hit(1, 60), hit(2, 60)] })
    const r = await rooted(a)
    try {
      await r.type('mine')
      expect(r.bridge().activeHit()).toBe(0)
      const bridge = r.bridge()
      startTransition(() => bridge.setActiveHit(2))
      r.swap(b)
      await act(async () => {})
      await r.settle()
      expect(r.bridge().hits()).toHaveLength(3)
      expect(r.bridge().activeHit()).toBe(0)
    } finally { r.done() }
  })
})

describe('Round 4 (units): the find state is a synchronous store; no controller edit waits in React\'s queue', () => {
  const box = (host: HTMLElement) => host.querySelector('input[aria-label="Search document"]') as HTMLInputElement | null
  /** A units view on its own root. Every publish of its bridge is logged with what the bar shows at that commit. */
  async function rooted(first: Fake) {
    const link: { current: RemoteBridge | SheetBridge | null } = { current: null }
    const host = document.createElement('div')
    document.body.appendChild(host)
    const root = createRoot(host)
    const show = (d: Fake) => <RemoteDocView document={asRemote(d)} controllerRef={link} />
    await act(async () => { root.render(show(first)) })
    const bridge = () => link.current as RemoteBridge
    const log: Array<{ epoch: number; bridge: string; bar: string | null }> = []
    const stop = hubOf(link).subscribe(() => { if (link.current) log.push({ epoch: bridge().epoch, bridge: bridge().query(), bar: box(host)?.value ?? null }) })
    const settle = () => act(async () => { await new Promise((r) => setTimeout(r, SEARCH_DEBOUNCE_MS + 100)) })
    /** The person opens the bar and types `q`, and its search answers. */
    const type = async (q: string) => {
      fireEvent.keyDown(host.querySelector('[data-officeview-root]')!, { key: 'f', ctrlKey: true })
      await waitFor(() => expect(box(host)).not.toBeNull())
      fireEvent.change(box(host)!, { target: { value: q } })
      await settle()
    }
    return {
      host, link, type, settle, bridge, log, root, show,
      /** Every commit so far showed in the bar what its bridge reported. */
      agreed: () => log.every((l) => (l.bar ?? '') === l.bridge),
      done: () => { stop(); act(() => root.unmount()); host.remove() },
    }
  }

  it('a controller write inside a host startTransition is visible through the bridge at once', async () => {
    const a = fakeDoc()
    answers(a, { mine: [hit(0, 50), hit(1, 50), hit(2, 50)] })
    const r = await rooted(a)
    try {
      await r.type('mine')
      const bridge = r.bridge()
      expect(bridge.hits()).toHaveLength(3)
      startTransition(() => bridge.setActiveHit(2))
      expect(bridge.activeHit()).toBe(2)
      const rev = bridge.queryRev()
      startTransition(() => bridge.setQuery('alpha', true))
      expect(bridge.query()).toBe('alpha')
      expect(bridge.caseSensitive()).toBe(true)
      expect(bridge.queryRev()).toBe(rev + 1)
      expect(bridge.hits()).toEqual([])
      expect(bridge.activeHit()).toBe(-1)
      expect(bridge.searchSettled()).toBe(false)
      await act(async () => {})
      expect(box(r.host)?.value).toBe('alpha')
    } finally { r.done() }
  })

  it('a controller search and the swap to B in one transition, the person\'s query on A: the search commits on A first; B is sent nothing of it', async () => {
    const a = fakeDoc(), b = fakeDoc()
    answers(a, { mine: [hit(0, 50)] })
    answers(b, { mine: [hit(1, 50)], alpha: [hit(2, 50)] })
    const r = await rooted(a)
    try {
      await r.type('mine')
      const bridge = r.bridge(), epochA = bridge.epoch
      r.log.length = 0
      startTransition(() => { bridge.setQuery('alpha', false); r.root.render(r.show(b)) })
      await act(async () => {})
      await r.settle()
      // The edit was made on A and is seen there, in the bar and through the bridge alike, before B exists.
      expect(r.log.some((l) => l.epoch === epochA && l.bridge === 'alpha' && l.bar === 'alpha')).toBe(true)
      expect(r.agreed()).toBe(true)
      expect(r.bridge().epoch).not.toBe(epochA)
      // On B the controller's query is dropped by the carry rule (round 1, F4): nothing is searched there.
      expect(b.search).not.toHaveBeenCalled()
      expect(a.search.mock.calls.map((c) => c[0])).toEqual(['mine'])
      expect(box(r.host)).toBeNull()
      expect(r.bridge().query()).toBe('')
      expect(r.bridge().hits()).toEqual([])
    } finally { r.done() }
  })

  it('the same with a controller clear: the bar closes on A first; B shows and searches nothing, and bar and bridge agree', async () => {
    const a = fakeDoc(), b = fakeDoc()
    answers(a, { mine: [hit(0, 50)] })
    answers(b, { mine: [hit(1, 50)] })
    const r = await rooted(a)
    try {
      await r.type('mine')
      const bridge = r.bridge(), epochA = bridge.epoch
      r.log.length = 0
      startTransition(() => { bridge.setQuery('', false); r.root.render(r.show(b)) })
      await act(async () => {})
      await r.settle()
      expect(r.log.some((l) => l.epoch === epochA && l.bridge === '' && l.bar === null)).toBe(true)
      expect(r.agreed()).toBe(true)
      expect(r.bridge().epoch).not.toBe(epochA)
      expect(b.search).not.toHaveBeenCalled()
      expect(box(r.host)).toBeNull()
      expect(r.bridge().query()).toBe('')
    } finally { r.done() }
  })

  it('a transition search, then the person closing the bar on A, then B: nothing of A reappears on B, and bar and bridge agree', async () => {
    const a = fakeDoc(), b = fakeDoc()
    answers(a, { mine: [hit(0, 50)] })
    answers(b, { mine: [hit(1, 50)], alpha: [hit(2, 50)] })
    const r = await rooted(a)
    try {
      await r.type('mine')
      const bridge = r.bridge()
      startTransition(() => bridge.setQuery('alpha', false))
      // The person's Escape is a discrete event: React commits it on A ahead of the transition, which stays pending.
      r.host.querySelector('[data-officeview-root]')!.dispatchEvent(new KeyboardEvent('keydown', { key: 'Escape', bubbles: true, cancelable: true }))
      expect(bridge.query()).toBe('')
      await Promise.resolve()
      expect(box(r.host)).toBeNull()
      r.root.render(r.show(b))
      await act(async () => {})
      await r.settle()
      expect(box(r.host)).toBeNull()
      expect(r.bridge().query()).toBe('')
      expect(r.agreed()).toBe(true)
      expect(b.search).not.toHaveBeenCalled()
      expect(a.search.mock.calls.map((c) => c[0])).toEqual(['mine'])
    } finally { r.done() }
  })

  it('the same with a controller clear committed on A while the transition search is pending', async () => {
    const a = fakeDoc(), b = fakeDoc()
    answers(a, { mine: [hit(0, 50)] })
    answers(b, { mine: [hit(1, 50)], alpha: [hit(2, 50)] })
    const r = await rooted(a)
    try {
      await r.type('mine')
      const bridge = r.bridge()
      startTransition(() => bridge.setQuery('alpha', false))
      flushSync(() => bridge.setQuery('', false))
      expect(box(r.host)).toBeNull()
      r.root.render(r.show(b))
      await act(async () => {})
      await r.settle()
      expect(box(r.host)).toBeNull()
      expect(r.bridge().query()).toBe('')
      expect(r.agreed()).toBe(true)
      expect(b.search).not.toHaveBeenCalled()
    } finally { r.done() }
  })

  it('Codex round 4, 1: a bridge held from the first visit to A writes nothing into the returning visit', async () => {
    const a = fakeDoc(), b = fakeDoc()
    answers(a, { mine: [hit(0, 50), hit(1, 50), hit(2, 50)] })
    const r = await rooted(a)
    try {
      const held = r.bridge()
      await act(async () => { r.root.render(r.show(b)) })
      await act(async () => { r.root.render(r.show(a)) })
      expect(r.bridge()).not.toBe(held)
      held.setQuery('alpha', false)
      await r.settle()
      expect(a.search).not.toHaveBeenCalled()
      expect(box(r.host)).toBeNull()
      expect(r.bridge().query()).toBe('')
      await r.type('mine')
      expect(r.bridge().activeHit()).toBe(0)
      const top = (r.host.querySelector('[data-officeview-root]') as HTMLElement).scrollTop
      held.setActiveHit(2)
      held.scrollToUnit(2)
      held.setQuery('', false)
      await r.settle()
      expect(r.bridge().activeHit()).toBe(0)
      expect((r.host.querySelector('[data-officeview-root]') as HTMLElement).scrollTop).toBe(top)
      expect(box(r.host)?.value).toBe('mine')
      expect(r.bridge().query()).toBe('mine')
      expect(a.search.mock.calls.map((c) => c[0])).toEqual(['mine'])
    } finally { r.done() }
  })

  it('Codex round 4, 2: a clear with focus in A\'s bar, the host committing B from its focus handler: the clear is A\'s, and B never shows what it cleared', async () => {
    const a = fakeDoc(), b = fakeDoc()
    answers(a, { mine: [hit(0, 50)] })
    answers(b, { mine: [hit(1, 50)] })
    const r = await rooted(a)
    try {
      await r.type('mine')
      expect(r.host.ownerDocument.activeElement).toBe(box(r.host))
      const bridge = r.bridge(), epochA = bridge.epoch
      r.log.length = 0
      const onFocus = () => flushSync(() => { r.root.render(r.show(b)) })
      r.host.addEventListener('focusin', onFocus, { once: true })
      bridge.setQuery('', false)
      expect(r.bridge().epoch).not.toBe(epochA)
      await r.settle()
      // The clear landed on A before the host's handler ran, so B was never published with the cleared query.
      expect(r.log.filter((l) => l.epoch !== epochA && (l.bridge !== '' || l.bar !== null))).toEqual([])
      expect(r.agreed()).toBe(true)
      expect(box(r.host)).toBeNull()
      expect(r.bridge().query()).toBe('')
      expect(b.search).not.toHaveBeenCalled()
    } finally { r.done() }
  })
})

/**
 * slideshow() on a streamed deck. The show stands in for show.ts: each start makes a new session that counts the shown
 * slides only (hidden units left out), refuses an index outside them, and at exit scrolls the view to the unit it
 * ended on, then calls onEnd before `ended` resolves.
 */
describe('slideshow() on a streamed deck', () => {
  function fakeShow(doc: Fake) {
    const unitOf = doc.manifest.units.list.flatMap((u: { hidden?: true }, i) => (u.hidden ? [] : [i]))
    vi.spyOn(remoteShowLoader, 'load').mockResolvedValue({
      runRemoteShow: async (start: RemoteShowStart) => {
        let i = 0, done = false
        const ended = deferred<void>()
        const end = () => {
          if (done) return
          done = true
          start.callbacks.scrollToSlide(unitOf[i])
          try { start.callbacks.onEnd?.() } finally { ended.resolve() }
        }
        const session = {
          get slideIndex() { return i }, buildIndex: 0, surface: 'in-window', presenter: 'none',
          next() { if (!done && i + 1 < unitOf.length) i++ },
          previous() { if (!done && i > 0) i-- },
          goTo(n: number) { if (!done && Number.isInteger(n) && n >= 0 && n < unitOf.length) i = n },
          exit: end,
          ended: ended.promise,
          state: { order: unitOf.map((_, k) => k) },
        } as unknown as RunningShow
        start.token.release()
        start.signal.addEventListener('abort', end)
        start.callbacks.onStart?.(session)
        return session
      },
    } as unknown as typeof import('../../src/stream/remote/show'))
  }
  async function presenting(hidden: number[] = []) {
    const doc = fakeDoc({ kind: 'pptx', present: true, hidden })
    fakeShow(doc)
    const m = await mount(doc)
    expect(m.c.slideshow()).toBeNull()
    await act(async () => { await m.ref.current!.present() })
    return { ...m, doc }
  }

  it('null before a show; during it page and where().page follow next(); after exit() and ended, null and where() is the view again', async () => {
    const { c } = await presenting()
    const show = c.slideshow()!
    expect(show).not.toBeNull()
    expect(c.slideshow()).toBe(show)
    expect(show.page).toBe(0)
    expect(c.where()).toMatchObject({ kind: 'slides', page: 0, presenting: true })
    act(() => show.next())
    expect(show.page).toBe(1)
    expect(c.where()).toMatchObject({ page: 1, presenting: true })
    act(() => show.exit())
    await show.ended
    expect(c.slideshow()).toBeNull()
    expect(c.where()).toMatchObject({ page: 1, presenting: false })
  })

  it('a hidden second slide: next() from the first lands on page 2; goTo refuses the hidden page and out-of-range pages', async () => {
    const { c } = await presenting([1])
    const show = c.slideshow()!
    expect(show.page).toBe(0)
    act(() => show.next())
    expect(show.page).toBe(2)
    expect(c.where().page).toBe(2)
    act(() => show.previous())
    expect(show.page).toBe(0)
    expect(show.goTo(1)).toMatchObject({ error: 'no-such-page' })
    expect(show.page).toBe(0)
    expect(show.goTo(2)).toBeUndefined()
    expect(show.page).toBe(2)
    for (const bad of [99, 3, -1, 1.5]) expect(show.goTo(bad)).toMatchObject({ error: 'no-such-page' })
    expect(show.page).toBe(2)
    act(() => show.exit())
  })

  it('a show that ended: the held ViewerShow does nothing, goTo answers not-ready, page keeps its last value', async () => {
    const { c } = await presenting()
    const show = c.slideshow()!
    act(() => show.next())
    act(() => show.exit())
    await show.ended
    act(() => { show.next(); show.previous(); show.exit() })
    expect(show.goTo(0)).toEqual({ error: 'not-ready', message: 'the slideshow has ended' })
    expect(show.page).toBe(1)
  })

  it('after a document swap the held controller answers null and a held ViewerShow does nothing (goTo: document-changed)', async () => {
    const { c, v, ref } = await presenting()
    const show = c.slideshow()!
    act(() => show.next())
    v.rerender(<OfficeDoc ref={ref} document={asRemote(fakeDoc({ kind: 'pptx', present: true }))} __presentPlatform={platform()} />)
    await waitFor(() => expect(c.where().presenting).toBe(false))
    expect(c.slideshow()).toBeNull()
    act(() => { show.next(); show.previous(); show.exit() })
    expect(show.goTo(0)).toMatchObject({ error: 'document-changed' })
    expect(show.page).toBe(1)
  })

  it('a docx stream answers null', async () => {
    const { c } = await mount(fakeDoc())
    expect(c.slideshow()).toBeNull()
  })

  it('slideshow() and where().presenting agree at once: right after present() resolves, and right after exit(), with no commit between', async () => {
    const doc = fakeDoc({ kind: 'pptx', present: true })
    fakeShow(doc)
    const { c, ref } = await mount(doc)
    const session = await ref.current!.present()
    const show = c.slideshow()
    expect(show).not.toBeNull()
    expect(c.where().presenting).toBe(true)
    session.exit()
    expect(c.slideshow()).toBeNull()
    expect(c.where().presenting).toBe(false)
    await show!.ended
    expect(c.slideshow()).toBeNull()
    expect(c.where().presenting).toBe(false)
    expect(show!.goTo(0)).toEqual({ error: 'not-ready', message: 'the slideshow has ended' })
    await act(async () => {})
  })

  it('a show that fails to start leaves slideshow() null', async () => {
    const doc = fakeDoc({ kind: 'pptx', present: true })
    vi.spyOn(remoteShowLoader, 'load').mockRejectedValue(new Error('chunk failed'))
    const { c, ref } = await mount(doc)
    await act(async () => { await ref.current!.present().catch(() => {}) })
    expect(c.slideshow()).toBeNull()
    expect(c.where().presenting).toBe(false)
  })

  it('a second show on the same viewer: a ViewerShow held from the first one is ended', async () => {
    const { c, ref } = await presenting()
    const first = c.slideshow()!
    act(() => first.next())
    act(() => first.exit())
    await first.ended
    await act(async () => { await ref.current!.present() })
    const second = c.slideshow()!
    expect(second).not.toBeNull()
    expect(second).not.toBe(first)
    expect(second.page).toBe(0)
    act(() => { first.next(); first.exit() })
    expect(first.goTo(2)).toEqual({ error: 'not-ready', message: 'the slideshow has ended' })
    expect(second.page).toBe(0)
    expect(c.slideshow()).toBe(second)
    act(() => second.exit())
  })
})

describe('presentFrom() on a streamed document', () => {
  it('a deck with unit 1 hidden: the index among the shown slides', async () => {
    const { c } = await mount(fakeDoc({ kind: 'pptx', present: true, hidden: [1] }))
    expect(c.presentFrom!(0)).toBe(0)
    expect(c.presentFrom!(2)).toBe(1)
  })

  it('a deck without hidden units: the page itself', async () => {
    const { c } = await mount(fakeDoc({ kind: 'pptx', present: true }))
    for (const page of [0, 1, 2]) expect(c.presentFrom!(page)).toBe(page)
  })

  it('a hidden or out-of-range page is no-such-page', async () => {
    const { c } = await mount(fakeDoc({ kind: 'pptx', present: true, hidden: [1] }))
    for (const bad of [1, 3, 9, -1, 1.5, Number.NaN]) expect(c.presentFrom!(bad)).toMatchObject({ error: 'no-such-page' })
  })

  it('a docx stream is not-supported', async () => {
    const { c } = await mount(fakeDoc())
    expect(c.presentFrom!(0)).toMatchObject({ error: 'not-supported' })
  })

  it('the session ending: document-changed, saying the session ended', async () => {
    const doc = fakeDoc({ kind: 'pptx', present: true })
    const { c } = await mount(doc)
    expect(c.presentFrom!(0)).toBe(0)
    await doc.end(new StreamSessionError('revoked'))
    expect(c.presentFrom!(0)).toEqual({ error: 'document-changed', message: 'the stream session ended; the host must reopen the document' })
  })

  it('unmounted: document-changed', async () => {
    const { c, v } = await mount(fakeDoc({ kind: 'pptx', present: true }))
    v.unmount()
    expect(c.presentFrom!(0)).toMatchObject({ error: 'document-changed' })
  })
})
