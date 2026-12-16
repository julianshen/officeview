import { afterEach, describe, expect, it, vi } from 'vitest'
import type { ViewerController, ViewerOutline, ViewerShow } from 'officeview'
import { createDefinitions } from '../src/definitions'
import { createDocumentTools } from '../src/index'
import { DEFAULT_LIMITS } from '../src/limits'
import { createRun } from '../src/run'
import { createWatch } from '../src/watch'
import { fakeViewer } from './fake'

const DECK: ViewerOutline = { kind: 'slides', count: 5, copyAllowed: true }

function deferred<T>() {
  let resolve!: (value: T) => void
  const promise = new Promise<T>((res) => {
    resolve = res
  })
  return { promise, resolve }
}

async function settle(): Promise<void> {
  for (let i = 0; i < 20; i += 1) await Promise.resolve()
}

afterEach(() => {
  vi.useRealTimers()
})

describe('a late acquisition does not move the listener back', () => {
  it('a slideshow start on B sees the B→C swap although an older acquisition of A resolves after B was watched', async () => {
    const a = fakeViewer()
    const b = fakeViewer({ outline: async () => DECK, slideshow: () => null })
    const c = fakeViewer()
    const slowA = deferred<ViewerController>()
    let call = 0
    const handle = {
      controller: () => {
        call += 1
        return call === 1 ? slowA.promise : Promise.resolve(b.controller)
      },
    }
    let signal: AbortSignal | undefined
    const tools = createDocumentTools({ current: handle as never }, {
      requestSlideshow: (opts) => {
        signal = opts.signal
        return new Promise(() => undefined)
      },
    })
    const reading = tools.run('get_outline', {})
    const starting = tools.run('slideshow', { action: 'start' })
    await settle()
    expect(signal).toBeDefined()
    slowA.resolve(a.controller)
    await reading
    await settle()
    expect(a.listening()).toBe(0)
    expect(b.listening()).toBe(1)
    b.swapTo(c)
    expect(await starting).toMatchObject({ error: 'document-changed' })
    expect(signal?.aborted).toBe(true)
  })
})

describe('plain calls register nothing on the watch', () => {
  it('after 1000 reads on one document no change callbacks are registered', async () => {
    const v = fakeViewer()
    const watch = createWatch()
    const run = createRun({ viewerRef: v.asRef(), limits: DEFAULT_LIMITS, options: {} }, createDefinitions(DEFAULT_LIMITS), undefined, { watch })
    for (let i = 0; i < 1000; i += 1) await run('get_outline', {})
    expect(watch.waiting()).toBe(0)
  })

  it('a slideshow start removes its change callback when it settles', async () => {
    const v = fakeViewer({ outline: async () => DECK, slideshow: () => null })
    const watch = createWatch()
    const hook = deferred<'started' | 'dismissed'>()
    const run = createRun(
      { viewerRef: v.asRef(), limits: DEFAULT_LIMITS, options: { requestSlideshow: () => hook.promise } },
      createDefinitions(DEFAULT_LIMITS),
      undefined,
      { watch },
    )
    await run('get_outline', {})
    const starting = run('slideshow', { action: 'start' })
    await settle()
    expect(watch.waiting()).toBe(1)
    hook.resolve('dismissed')
    expect(await starting).toMatchObject({ error: 'needs-user' })
    expect(watch.waiting()).toBe(0)
  })
})

describe('dispose', () => {
  it('removes the listener and makes later calls answer disposed without retry', async () => {
    const v = fakeViewer()
    const tools = createDocumentTools(v.asRef())
    await tools.run('get_outline', {})
    expect(v.listening()).toBe(1)
    tools.dispose()
    await settle()
    expect(v.listening()).toBe(0)
    const answer = (await tools.run('get_outline', {})) as Record<string, unknown>
    expect(answer).toMatchObject({ error: 'disposed' })
    expect(answer).not.toHaveProperty('retry')
    expect(await tools.run('nope', {})).toMatchObject({ error: 'disposed' })
    expect(v.acquired()).toBe(1)
  })

  it('ends a pending slideshow start with needs-user, aborts its hook signal and leaves no timer', async () => {
    vi.useFakeTimers()
    const v = fakeViewer({ outline: async () => DECK, slideshow: () => null })
    let signal: AbortSignal | undefined
    const tools = createDocumentTools(v.asRef(), {
      requestSlideshow: (opts) => {
        signal = opts.signal
        return new Promise(() => undefined)
      },
    })
    const starting = tools.run('slideshow', { action: 'start' })
    const queued = tools.run('go_to', { slide: 2 })
    await vi.advanceTimersByTimeAsync(500)
    tools.dispose()
    expect(await starting).toMatchObject({ error: 'needs-user' })
    expect(signal?.aborted).toBe(true)
    expect(await queued).toMatchObject({ error: 'disposed' })
    expect(v.calls.goTo).toEqual([])
    expect(vi.getTimerCount()).toBe(0)
  })

  it('can be called twice', () => {
    const tools = createDocumentTools(fakeViewer().asRef())
    tools.dispose()
    expect(() => tools.dispose()).not.toThrow()
  })

  it('a show running before dispose is not touched', async () => {
    const exit = vi.fn()
    const show = { page: 0, next() {}, previous() {}, goTo: () => undefined, exit, ended: new Promise<void>(() => undefined) } as ViewerShow
    const v = fakeViewer({ outline: async () => DECK, slideshow: () => show })
    const tools = createDocumentTools(v.asRef())
    await tools.run('get_outline', {})
    tools.dispose()
    expect(exit).not.toHaveBeenCalled()
  })
})

describe('handing off to another viewer', () => {
  it('a navigation queued on A answers document-changed once a call acquires B, and A never sees it', async () => {
    const gate = deferred<void>()
    const a = fakeViewer({
      goTo: async () => {
        await gate.promise
        return { kind: 'document', page: 0, count: 3, presenting: false }
      },
    })
    const b = fakeViewer({ outline: async () => ({ kind: 'document', count: 7, copyAllowed: true }) })
    const ref = { current: a.ref.current }
    const tools = createDocumentTools(ref)
    await tools.run('get_outline', {})
    const first = tools.run('go_to', { page: 1 })
    const queued = tools.run('go_to', { page: 2 })
    await settle()
    ref.current = b.ref.current
    expect(await tools.run('get_outline', {})).toMatchObject({ kind: 'document', count: 7 })
    gate.resolve()
    expect(await first).toMatchObject({ error: 'document-changed' })
    expect(await queued).toMatchObject({ error: 'document-changed' })
    expect(a.calls.goTo).toHaveLength(1)
    expect(b.calls.goTo).toEqual([])
  })
})

describe('dispose wakes calls waiting on an acquisition that never settles', () => {
  it('the queue head and every call behind it answer disposed', async () => {
    const tools = createDocumentTools({ current: { controller: () => new Promise(() => undefined) } as never })
    const calls = [tools.run('go_to', { page: 1 }), tools.run('go_to', { page: 2 }), tools.run('get_text', { page: 1 }), tools.run('slideshow', { action: 'next' })]
    await settle()
    tools.dispose()
    for (const answer of await Promise.all(calls)) expect(answer).toMatchObject({ error: 'disposed' })
  })
})

describe('slideshow start after dispose', () => {
  it('a start suspended in outline() never calls the hook once the tools are disposed', async () => {
    const outline = deferred<ViewerOutline>()
    const v = fakeViewer({ outline: () => outline.promise, slideshow: () => null })
    const hook = vi.fn(async () => 'started' as const)
    const tools = createDocumentTools(v.asRef(), { requestSlideshow: hook })
    const starting = tools.run('slideshow', { action: 'start' })
    await settle()
    tools.dispose()
    outline.resolve(DECK)
    expect(await starting).toMatchObject({ error: 'disposed' })
    expect(hook).not.toHaveBeenCalled()
  })
})

describe('dispose called from inside on()', () => {
  it('still removes the listener that on() returns', async () => {
    const unsubscribe = vi.fn()
    const holder: { tools?: ReturnType<typeof createDocumentTools> } = {}
    const v = fakeViewer({
      on: () => {
        holder.tools!.dispose()
        return unsubscribe
      },
    })
    holder.tools = createDocumentTools(v.asRef())
    await holder.tools.run('get_outline', {})
    expect(unsubscribe).toHaveBeenCalledTimes(1)
  })
})

describe('dispose wakes calls waiting for their turn', () => {
  it('a go_to queued behind a start stalled in outline() answers disposed at once, and the start does nothing after', async () => {
    const outline = deferred<ViewerOutline>()
    const v = fakeViewer({ outline: () => outline.promise, slideshow: () => null })
    const hook = vi.fn(async () => 'started' as const)
    const tools = createDocumentTools(v.asRef(), { requestSlideshow: hook })
    const starting = tools.run('slideshow', { action: 'start' })
    const queued = tools.run('go_to', { page: 2 })
    await settle()
    tools.dispose()
    expect(await queued).toMatchObject({ error: 'disposed' })
    expect(v.calls.goTo).toEqual([])
    outline.resolve(DECK)
    expect(await starting).toMatchObject({ error: 'disposed' })
    expect(hook).not.toHaveBeenCalled()
  })

  it('a call that leaves the queue while waiting does not hand on a turn it never had', async () => {
    const gate = deferred<void>()
    const order: number[] = []
    const v = fakeViewer({
      goTo: async (target) => {
        const page = (target as { page: number }).page
        order.push(page)
        if (page === 0) await gate.promise
        return { kind: 'document', page, count: 9, presenting: false }
      },
    })
    const closer = new AbortController()
    const run = createRun({ viewerRef: v.asRef(), limits: DEFAULT_LIMITS, options: {} }, createDefinitions(DEFAULT_LIMITS), undefined, { watch: createWatch(), closed: closer.signal })
    const first = run('go_to', { page: 1 })
    const second = run('go_to', { page: 2 })
    await settle()
    closer.abort()
    expect(await second).toMatchObject({ error: 'disposed' })
    gate.resolve()
    await first
    expect(order).toEqual([0])
  })
})

describe('the close signal keeps no listener for settled calls', () => {
  it('after 1000 reads no abort listener remains on the close signal', async () => {
    const v = fakeViewer()
    const closer = new AbortController()
    let listeners = 0
    const add = closer.signal.addEventListener.bind(closer.signal)
    const remove = closer.signal.removeEventListener.bind(closer.signal)
    closer.signal.addEventListener = ((type: string, listener: EventListenerOrEventListenerObject, options?: AddEventListenerOptions | boolean) => {
      if (type === 'abort') listeners += 1
      add(type, listener, options)
    }) as typeof closer.signal.addEventListener
    closer.signal.removeEventListener = ((type: string, listener: EventListenerOrEventListenerObject, options?: EventListenerOptions | boolean) => {
      if (type === 'abort') listeners -= 1
      remove(type, listener, options)
    }) as typeof closer.signal.removeEventListener
    const run = createRun({ viewerRef: v.asRef(), limits: DEFAULT_LIMITS, options: {} }, createDefinitions(DEFAULT_LIMITS), undefined, { watch: createWatch(), closed: closer.signal })
    for (let i = 0; i < 1000; i += 1) await run('get_outline', {})
    for (let i = 0; i < 20; i += 1) await run('go_to', { page: 1 })
    expect(listeners).toBe(0)
  })
})
