import { describe, test, expect, vi, beforeEach, afterEach } from 'vitest'
import { render, waitFor, fireEvent, act } from '@testing-library/react'
import { createRef, useEffect } from 'react'
import { OfficeFile } from '../src/components/OfficeFile'
import { defaultPlatform, SlideShowError, type OfficeViewerHandle } from '../src/components/present'
import type { ViewerEvent } from '../src/components/controller/types'
import { pageOffsets } from '../src/components/scrollPan'
import { buildDocx, buildPptx } from '../src/testdata/ooxml-builders'
import { mockViewerLayout, type FakePage } from './helpers/paged-viewer'

const h = vi.hoisted(() => ({ pages: null as FakePage[] | null }))
vi.mock('../src/render/paint', async (importOriginal) => {
  const m = await importOriginal<typeof import('../src/render/paint')>()
  const { fakePaintables: fake } = await import('./helpers/paged-viewer')
  return { ...m, getPaintables: (doc: never, opts: never) => (h.pages ? Promise.resolve(fake(h.pages)) : m.getPaintables(doc, opts)) }
})

const PAD = 16
const PAGES: FakePage[] = [{ w: 600, h: 800, text: 'alpha' }, { w: 600, h: 800, text: 'gamma' }, { w: 600, h: 800, text: 'omega' }]
const offsets = pageOffsets(PAGES.map((p) => ({ widthPx: p.w, heightPx: p.h })), 600, 16)
let restoreLayout: () => void
beforeEach(() => { h.pages = PAGES; restoreLayout = mockViewerLayout({ width: 1000, height: 800 }) })
afterEach(() => { restoreLayout() })

function deferred<T>() {
  let resolve!: (v: T) => void, reject!: (e: unknown) => void
  const promise = new Promise<T>((a, b) => { resolve = a; reject = b })
  return { promise, resolve, reject }
}
const frame = () => act(() => new Promise<void>((resolve) => requestAnimationFrame(() => resolve())))

describe('OfficeFile handle', () => {
  test('the handle exists while loading and keeps its identity after the load', async () => {
    const d = deferred<Uint8Array>()
    const ref = createRef<OfficeViewerHandle>()
    const ui = render(<OfficeFile ref={ref} data={d.promise} />)
    const first = ref.current
    expect(first).toBeTruthy()
    d.resolve(await buildDocx([{ runs: [{ text: 'alpha' }] }]))
    await waitFor(() => expect(ui.container.querySelectorAll('canvas').length).toBe(3))
    expect(ref.current).toBe(first)
    ui.unmount()
  })

  test('controller() during loading resolves once loaded; a subscription made on data change hears events', async () => {
    const d = deferred<Uint8Array>()
    const ref = createRef<OfficeViewerHandle>()
    const events: ViewerEvent[] = []
    // The demo's pattern: subscribe in an effect keyed on the data, before the document has loaded.
    function Panel({ data }: { data: unknown }) {
      useEffect(() => {
        let off: (() => void) | undefined
        void ref.current!.controller().then((c) => { off = c.on((e) => events.push(e)) })
        return () => off?.()
      }, [data])
      return null
    }
    const ui = render(<><OfficeFile ref={ref} data={d.promise} /><Panel data={d.promise} /></>)
    const pending = ref.current!.controller()
    d.resolve(await buildDocx([{ runs: [{ text: 'alpha' }] }]))
    const c = await pending
    await waitFor(() => expect(ui.container.querySelectorAll('canvas').length).toBe(3))
    expect(await ref.current!.controller()).toBe(c)
    const region = ui.getByRole('region', { name: 'Document viewer' })
    await c.goTo({ page: 1 })
    fireEvent.scroll(region)
    await frame()
    await waitFor(() => expect(events).toContainEqual({ type: 'navigate', page: 1, source: 'controller' }))
    region.scrollTop = PAD + offsets.top[2]
    fireEvent.scroll(region)
    await frame()
    await waitFor(() => expect(events).toContainEqual({ type: 'navigate', page: 2, source: 'user' }))
    await c.search('gamma')
    await waitFor(() => expect(events).toContainEqual({ type: 'search', query: 'gamma', total: 1, source: 'controller' }))
    ui.unmount()
  })

  test('controller() rejects not-ready when the load fails, before and after the failure', async () => {
    const d = deferred<Uint8Array>()
    const ref = createRef<OfficeViewerHandle>()
    const ui = render(<OfficeFile ref={ref} data={d.promise} />)
    const outcome = (p: Promise<unknown>) => p.then(() => null, (x: unknown) => x)
    const waiting = outcome(ref.current!.controller())
    d.resolve(new Uint8Array([1, 2, 3, 4]))
    await waitFor(() => expect(ui.getByRole('alert')).toBeTruthy())
    for (const p of [waiting, outcome(ref.current!.controller())]) {
      const e = await p
      expect(e).toBeInstanceOf(Error)
      expect((e as Error).message.startsWith('not-ready:')).toBe(true)
    }
    ui.unmount()
  })

  test('controller() rejects not-ready when OfficeFile unmounts while it waits', async () => {
    const ref = createRef<OfficeViewerHandle>()
    const ui = render(<OfficeFile ref={ref} data={new Promise<Uint8Array>(() => {})} />)
    const handle = ref.current!
    const waiting = handle.controller()
    ui.unmount()
    const e = await waiting.then(() => null, (x: unknown) => x)
    expect((e as Error).message.startsWith('not-ready:')).toBe(true)
  })

  test('controller() waiting across a data change resolves for the new document', async () => {
    const a = deferred<Uint8Array>(), b = deferred<Uint8Array>()
    const ref = createRef<OfficeViewerHandle>()
    const ui = render(<OfficeFile ref={ref} data={a.promise} />)
    const waiting = ref.current!.controller()
    ui.rerender(<OfficeFile ref={ref} data={b.promise} />)
    b.resolve(await buildDocx([{ runs: [{ text: 'beta' }] }]))
    const c = await waiting
    expect(await c.outline()).toMatchObject({ kind: 'document', count: 3 })
    ui.unmount()
  })

  test('swapping data: a controller() asked for in an effect keyed on the new data is the new document\'s', async () => {
    const ref = createRef<OfficeViewerHandle>()
    const got: Array<{ data: unknown; c: import('../src/components/controller/types').ViewerController }> = []
    const events: ViewerEvent[] = []
    function Panel({ data }: { data: unknown }) {
      useEffect(() => {
        let off: (() => void) | undefined
        void ref.current!.controller().then((c) => { got.push({ data, c }); off = c.on((e) => events.push(e)) })
        return () => off?.()
      }, [data])
      return null
    }
    const a = await buildDocx([{ runs: [{ text: 'alpha' }] }])
    const ui = render(<><OfficeFile ref={ref} data={a} /><Panel data={a} /></>)
    await waitFor(() => expect(got).toHaveLength(1))
    await waitFor(() => expect(ui.container.querySelectorAll('canvas').length).toBe(3))
    const b = await buildDocx([{ runs: [{ text: 'beta' }] }])
    ui.rerender(<><OfficeFile ref={ref} data={b} /><Panel data={b} /></>)
    // present() in the swap's first commit is not the old document's either.
    await waitFor(() => expect(got).toHaveLength(2))
    await waitFor(() => expect(ui.container.querySelectorAll('canvas').length).toBe(3))
    const c = got[1].c
    expect(c).not.toBe(got[0].c)
    expect(await c.outline()).toMatchObject({ kind: 'document', count: 3 })
    await c.search('gamma')
    await waitFor(() => expect(events).toContainEqual({ type: 'search', query: 'gamma', total: 1, source: 'controller' }))
    ui.unmount()
  })

  test('present() in the first commit after a data swap does not reach the old deck', async () => {
    h.pages = [{ w: 960, h: 540 }]
    const ref = createRef<OfficeViewerHandle>()
    const codes: string[] = []
    // No activation: a deck's own viewer answers gesture-required, a not-yet-shown one not-presentable.
    const platform = { ...defaultPlatform, hasActivation: () => false }
    const code = () => ref.current!.present().then(() => 'started', (e: SlideShowError) => e.code)
    function Panel({ data }: { data: unknown }) {
      useEffect(() => { void code().then((c) => codes.push(c)) }, [data])
      return null
    }
    const a = await buildPptx([])
    const ui = render(<><OfficeFile ref={ref} data={a} __presentPlatform={platform} /><Panel data={a} /></>)
    await ui.findByRole('region', { name: 'Document viewer' })
    expect(await code()).toBe('gesture-required')
    const b = await buildPptx([])
    ui.rerender(<><OfficeFile ref={ref} data={b} __presentPlatform={platform} /><Panel data={b} /></>)
    await waitFor(() => expect(codes).toHaveLength(2))
    expect(codes).toEqual(['not-presentable', 'not-presentable'])
    await ui.findByRole('region', { name: 'Document viewer' })
    expect(await code()).toBe('gesture-required')
    ui.unmount()
  })

  test('present() before the document loads rejects not-presentable', async () => {
    const ref = createRef<OfficeViewerHandle>()
    const ui = render(<OfficeFile ref={ref} data={new Promise<Uint8Array>(() => {})} />)
    const e = await ref.current!.present().then(() => null, (x: unknown) => x)
    expect(e).toBeInstanceOf(SlideShowError)
    expect((e as SlideShowError).code).toBe('not-presentable')
    ui.unmount()
  })
})
