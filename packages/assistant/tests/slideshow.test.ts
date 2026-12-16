import { afterEach, describe, expect, it, vi } from 'vitest'
import type { ViewerError, ViewerOutline, ViewerShow } from 'officeview'
import { createDocumentTools } from '../src/index'
import type { DocumentToolsOptions } from '../src/types'
import { fakeViewer } from './fake'

interface Deferred<T> {
  promise: Promise<T>
  resolve(value: T): void
  reject(reason: unknown): void
}

function deferred<T>(): Deferred<T> {
  let resolve!: (value: T) => void
  let reject!: (reason: unknown) => void
  const promise = new Promise<T>((res, rej) => {
    resolve = res
    reject = rej
  })
  return { promise, resolve, reject }
}

async function settle(): Promise<void> {
  for (let i = 0; i < 20; i += 1) await Promise.resolve()
}

interface FakeShow {
  show: ViewerShow & { page: number }
  calls: { next: number; previous: number; goTo: number[]; exit: number }
  end(): void
}

function fakeShow(page = 0, hooks: { onNext?: (s: { page: number }) => void; goTo?: (page: number) => ViewerError | undefined } = {}): FakeShow {
  const calls = { next: 0, previous: 0, goTo: [] as number[], exit: 0 }
  const ended = deferred<void>()
  const state = { page }
  const show = {
    get page() {
      return state.page
    },
    set page(value: number) {
      state.page = value
    },
    next() {
      calls.next += 1
      hooks.onNext?.(state)
    },
    previous() {
      calls.previous += 1
      state.page = Math.max(0, state.page - 1)
    },
    goTo(target: number) {
      calls.goTo.push(target)
      const answer = hooks.goTo?.(target)
      if (!answer) state.page = target
      return answer
    },
    exit() {
      calls.exit += 1
    },
    ended: ended.promise,
  }
  return { show, calls, end: () => ended.resolve() }
}

const DECK: ViewerOutline = { kind: 'slides', count: 10, copyAllowed: true }

function deck(show: ViewerShow | null, extra: Parameters<typeof fakeViewer>[0] = {}) {
  return fakeViewer({ outline: async () => DECK, slideshow: () => show, ...extra })
}

function tools(v: ReturnType<typeof fakeViewer>, options: DocumentToolsOptions = {}) {
  return createDocumentTools(v.asRef(), options)
}

afterEach(() => {
  vi.useRealTimers()
})

describe('slideshow on something that is not a deck', () => {
  for (const action of ['start', 'next', 'previous', 'go_to', 'exit'] as const) {
    it(`answers not-a-presentation for ${action}`, async () => {
      const fake = fakeShow()
      const v = fakeViewer({ outline: async () => ({ kind: 'document', count: 3, copyAllowed: true }), slideshow: () => fake.show })
      const result = await tools(v, { requestSlideshow: async () => 'started' }).run('slideshow', action === 'go_to' ? { action, slide: 2 } : { action })
      expect(result).toMatchObject({ error: 'not-a-presentation' })
      expect(result).not.toHaveProperty('retry')
      expect(fake.calls).toEqual({ next: 0, previous: 0, goTo: [], exit: 0 })
    })
  }

  it('passes an outline error through', async () => {
    const v = fakeViewer({ outline: async () => ({ error: 'not-ready', message: 'the deck is loading' }) })
    expect(await tools(v).run('slideshow', { action: 'next' })).toEqual({ error: 'not-ready', message: 'the deck is loading', retry: true })
  })
})

describe('slideshow without a running show', () => {
  for (const action of ['next', 'previous', 'exit'] as const) {
    it(`answers not-presenting for ${action}`, async () => {
      const result = await tools(deck(null)).run('slideshow', { action })
      expect(result).toMatchObject({ error: 'not-presenting' })
      expect(result).not.toHaveProperty('retry')
    })
  }

  it('answers not-presenting for go_to', async () => {
    expect(await tools(deck(null)).run('slideshow', { action: 'go_to', slide: 2 })).toMatchObject({ error: 'not-presenting' })
  })

  it('treats a show that has already ended as not running', async () => {
    const fake = fakeShow(2)
    fake.end()
    const t = tools(deck(fake.show))
    for (const input of [{ action: 'next' }, { action: 'previous' }, { action: 'exit' }, { action: 'go_to', slide: 3 }]) {
      const result = await t.run('slideshow', input)
      expect(result).toMatchObject({ error: 'not-presenting' })
      expect(result).not.toHaveProperty('retry')
    }
    expect(fake.calls).toEqual({ next: 0, previous: 0, goTo: [], exit: 0 })
  })
})

describe('slideshow next, previous and go_to', () => {
  it('next calls the show once and answers the 1-based slide from show.page', async () => {
    const fake = fakeShow(2, { onNext: (s) => (s.page += 1) })
    expect(await tools(deck(fake.show)).run('slideshow', { action: 'next' })).toEqual({ slide: 4, presenting: true })
    expect(fake.calls.next).toBe(1)
  })

  it('previous calls the show once and answers the 1-based slide', async () => {
    const fake = fakeShow(5)
    expect(await tools(deck(fake.show)).run('slideshow', { action: 'previous' })).toEqual({ slide: 5, presenting: true })
    expect(fake.calls.previous).toBe(1)
  })

  it('reads a page that a streamed show updates one microtask later', async () => {
    const fake = fakeShow(1, { onNext: (s) => queueMicrotask(() => (s.page = 2)) })
    expect(await tools(deck(fake.show)).run('slideshow', { action: 'next' })).toEqual({ slide: 3, presenting: true })
  })

  it('answers presenting: false when the call ended the show', async () => {
    const fake = fakeShow(9, { onNext: () => fake.end() })
    expect(await tools(deck(fake.show)).run('slideshow', { action: 'next' })).toEqual({ presenting: false })
  })

  it('go_to { slide: 4 } calls show.goTo(3) and answers slide 4', async () => {
    const fake = fakeShow(0)
    expect(await tools(deck(fake.show)).run('slideshow', { action: 'go_to', slide: 4 })).toEqual({ slide: 4, presenting: true })
    expect(fake.calls.goTo).toEqual([3])
  })

  it('returns the no-such-page answer of a hidden or missing slide, without moving', async () => {
    const answer: ViewerError = {
      error: 'no-such-page',
      message: "page 3 is not in the slideshow: it is hidden, outside the show's range, or not a page of this deck",
    }
    const fake = fakeShow(1, { goTo: () => answer })
    const result = (await tools(deck(fake.show)).run('slideshow', { action: 'go_to', slide: 4 })) as { error: string; message: string }
    expect(result.error).toBe('no-such-page')
    expect(result).not.toHaveProperty('retry')
    expect(result.message).toContain('slide 4')
    expect(result.message).toContain('10 slides')
    expect(result.message).not.toContain('page 3')
  })

  it('answers not-presenting, not not-ready, when go_to finds the show ended', async () => {
    const fake = fakeShow(1, { goTo: () => ({ error: 'not-ready', message: 'the slideshow has ended' }) })
    const result = await tools(deck(fake.show)).run('slideshow', { action: 'go_to', slide: 2 })
    expect(result).toMatchObject({ error: 'not-presenting' })
    expect(result).not.toHaveProperty('retry')
  })

  it('passes document-changed through', async () => {
    const fake = fakeShow(1, { goTo: () => ({ error: 'document-changed', message: 'another document is open' }) })
    expect(await tools(deck(fake.show)).run('slideshow', { action: 'go_to', slide: 2 })).toEqual({
      error: 'document-changed',
      message: 'another document is open',
    })
  })
})

describe('slideshow exit', () => {
  it('calls exit once, waits for ended and answers presenting: false', async () => {
    const fake = fakeShow(2)
    const pending = tools(deck(fake.show)).run('slideshow', { action: 'exit' })
    let settled = false
    void pending.then(() => (settled = true))
    await settle()
    expect(fake.calls.exit).toBe(1)
    expect(settled).toBe(false)
    fake.end()
    expect(await pending).toEqual({ presenting: false })
  })

  it('answers not-ready with retry if the show has not ended after 2000 ms', async () => {
    vi.useFakeTimers()
    const fake = fakeShow(2)
    const pending = tools(deck(fake.show)).run('slideshow', { action: 'exit' })
    await vi.advanceTimersByTimeAsync(1999)
    let settled = false
    void pending.then(() => (settled = true))
    await settle()
    expect(settled).toBe(false)
    await vi.advanceTimersByTimeAsync(1)
    expect(await pending).toMatchObject({ error: 'not-ready', retry: true })
    expect(vi.getTimerCount()).toBe(0)
  })

  it('leaves no timer behind when the show ends in time', async () => {
    vi.useFakeTimers()
    const fake = fakeShow(2)
    const pending = tools(deck(fake.show)).run('slideshow', { action: 'exit' })
    await settle()
    fake.end()
    expect(await pending).toEqual({ presenting: false })
    expect(vi.getTimerCount()).toBe(0)
  })
})

describe('slideshow start', () => {
  it('answers already: true when a show runs, without asking for a start', async () => {
    const fake = fakeShow(4)
    const hook = vi.fn(async () => 'started' as const)
    const result = await tools(deck(fake.show), { requestSlideshow: hook }).run('slideshow', { action: 'start', slide: 2 })
    expect(result).toEqual({ slide: 5, presenting: true, already: true })
    expect(hook).not.toHaveBeenCalled()
  })

  it('answers needs-user without a requestSlideshow hook, naming the Present button', async () => {
    const result = (await tools(deck(null)).run('slideshow', { action: 'start' })) as { error: string; message: string }
    expect(result.error).toBe('needs-user')
    expect(result.message).toMatch(/Present/)
  })

  it('hands the hook a 0-based from and answers the slide of the show that appeared', async () => {
    const fake = fakeShow(3)
    let running: ViewerShow | null = null
    const hook = vi.fn(async (_opts: { from?: number }) => {
      running = fake.show
      return 'started' as const
    })
    const v = deck(null, { slideshow: () => running })
    expect(await tools(v, { requestSlideshow: hook }).run('slideshow', { action: 'start', slide: 4 })).toEqual({ slide: 4, presenting: true })
    expect(hook).toHaveBeenCalledWith({ from: 3, signal: expect.any(AbortSignal) })
    expect(v.acquired()).toBe(1)
  })

  it('hands the hook an empty options object without a slide', async () => {
    const fake = fakeShow(0)
    let running: ViewerShow | null = null
    const hook = vi.fn(async (_opts: { from?: number }) => {
      running = fake.show
      return 'started' as const
    })
    const v = deck(null, { slideshow: () => running })
    expect(await tools(v, { requestSlideshow: hook }).run('slideshow', { action: 'start' })).toEqual({ slide: 1, presenting: true })
    expect(hook).toHaveBeenCalledWith({ signal: expect.any(AbortSignal) })
  })

  it('answers no-such-page for a slide beyond the deck before calling the hook', async () => {
    const hook = vi.fn(async () => 'started' as const)
    const result = await tools(deck(null), { requestSlideshow: hook }).run('slideshow', { action: 'start', slide: 11 })
    expect(result).toMatchObject({ error: 'no-such-page' })
    expect(hook).not.toHaveBeenCalled()
  })

  it('accepts the last slide of the deck', async () => {
    const hook = vi.fn(async () => 'dismissed' as const)
    await tools(deck(null), { requestSlideshow: hook }).run('slideshow', { action: 'start', slide: 10 })
    expect(hook).toHaveBeenCalledWith({ from: 9, signal: expect.any(AbortSignal) })
  })

  it('answers needs-user when the person dismissed the request', async () => {
    const result = await tools(deck(null), { requestSlideshow: async () => 'dismissed' }).run('slideshow', { action: 'start' })
    expect(result).toMatchObject({ error: 'needs-user' })
  })

  it('waits for a show that appears shortly after started', async () => {
    vi.useFakeTimers()
    const fake = fakeShow(0)
    let polls = 0
    const v = deck(null, { slideshow: () => (++polls > 3 ? fake.show : null) })
    const pending = tools(v, { requestSlideshow: async () => 'started' }).run('slideshow', { action: 'start' })
    await vi.advanceTimersByTimeAsync(1000)
    expect(await pending).toEqual({ slide: 1, presenting: true })
  })

  it('answers needs-user when started but no show appears within 1000 ms', async () => {
    vi.useFakeTimers()
    const pending = tools(deck(null), { requestSlideshow: async () => 'started' }).run('slideshow', { action: 'start' })
    await vi.advanceTimersByTimeAsync(999)
    let settled = false
    void pending.then(() => (settled = true))
    await settle()
    expect(settled).toBe(false)
    await vi.advanceTimersByTimeAsync(1)
    expect(await pending).toMatchObject({ error: 'needs-user' })
    expect(vi.getTimerCount()).toBe(0)
  })

  it('does not count a show that has already ended as appeared', async () => {
    vi.useFakeTimers()
    const gone = fakeShow(0)
    gone.end()
    const pending = tools(deck(gone.show), { requestSlideshow: async () => 'started' }).run('slideshow', { action: 'start' })
    await vi.advanceTimersByTimeAsync(1000)
    expect(await pending).toMatchObject({ error: 'needs-user' })
  })

  it('answers document-changed when the host swaps the document before the hook resolves started', async () => {
    const old = deck(null)
    const fake = fakeShow(2)
    const fresh = deck(fake.show)
    let signal: AbortSignal | undefined
    const t = createDocumentTools(old.asRef(), {
      requestSlideshow: async (opts) => {
        signal = opts.signal
        old.swapTo(fresh)
        return 'started'
      },
    })
    expect(await t.run('slideshow', { action: 'start' })).toMatchObject({ error: 'document-changed' })
    expect(fresh.acquired()).toBe(0)
    expect(fresh.calls.slideshow).toEqual([])
    expect(signal?.aborted).toBe(true)
  })

  it('answers document-changed when the viewer went away while waiting', async () => {
    const v = deck(null)
    const ref = { current: v.ref.current }
    const t = createDocumentTools(ref, {
      requestSlideshow: async () => {
        ref.current = null
        v.emit({ type: 'document', source: 'user' })
        return 'started'
      },
    })
    expect(await t.run('slideshow', { action: 'start' })).toMatchObject({ error: 'document-changed' })
  })

  describe('a hook that rejects', () => {
    const start = (reject: () => unknown) =>
      tools(deck(null), {
        requestSlideshow: () => {
          throw reject()
        },
      }).run('slideshow', { action: 'start' })

    const failing = (failure: unknown) =>
      tools(deck(null), { requestSlideshow: () => Promise.reject(failure) }).run('slideshow', { action: 'start' })

    it('answers the code and message of a SlideShowError', async () => {
      for (const code of ['not-presentable', 'already-presenting', 'load-failed']) {
        expect(await failing({ code, message: `msg ${code}` })).toEqual({ error: code, message: `msg ${code}` })
      }
    })

    it('answers no-such-page with a 1-based message for invalid-slide', async () => {
      const t = tools(deck(null), { requestSlideshow: () => Promise.reject({ code: 'invalid-slide', message: 'slide 3 is hidden' }) })
      const result = (await t.run('slideshow', { action: 'start', slide: 4 })) as { error: string; message: string }
      expect(result.error).toBe('no-such-page')
      expect(result.message).toContain('slide 4')
      expect(result.message).not.toContain('slide 3')
      const bare = (await tools(deck(null), { requestSlideshow: () => Promise.reject({ code: 'invalid-slide', message: 'x' }) }).run('slideshow', { action: 'start' })) as { error: string }
      expect(bare.error).toBe('no-such-page')
    })

    it('answers needs-user for gesture-required and cancelled', async () => {
      for (const code of ['gesture-required', 'cancelled']) {
        expect(await failing({ code, message: `msg ${code}` })).toEqual({ error: 'needs-user', message: `msg ${code}` })
      }
    })

    it('answers needs-user with the message of any other rejection', async () => {
      expect(await failing(new Error('the button is gone'))).toEqual({ error: 'needs-user', message: 'the button is gone' })
    })

    it('answers needs-user for a rejection that cannot be described', async () => {
      expect(await failing(Object.create(null))).toMatchObject({ error: 'needs-user' })
    })

    it('answers needs-user when the hook throws synchronously', async () => {
      expect(await start(() => new Error('sync'))).toEqual({ error: 'needs-user', message: 'sync' })
    })

    it('answers needs-user when the hook resolves with something else', async () => {
      const t = tools(deck(null), { requestSlideshow: (async () => 'maybe') as never })
      expect(await t.run('slideshow', { action: 'start' })).toMatchObject({ error: 'needs-user' })
    })
  })

  describe('a hook that does not settle', () => {
    it('answers needs-user after slideshowStartMs and lets the next view-moving call run', async () => {
      vi.useFakeTimers()
      const hook = deferred<'started' | 'dismissed'>()
      const v = deck(null)
      const t = tools(v, { requestSlideshow: () => hook.promise })
      const started = t.run('slideshow', { action: 'start' })
      const moved = t.run('go_to', { slide: 2 })
      await vi.advanceTimersByTimeAsync(119999)
      expect(v.calls.goTo).toHaveLength(0)
      await vi.advanceTimersByTimeAsync(1)
      expect(await started).toMatchObject({ error: 'needs-user' })
      await moved
      expect(v.calls.goTo).toEqual([[{ slide: 1 }]])
    })

    it('honours a slideshowStartMs override', async () => {
      vi.useFakeTimers()
      const t = createDocumentTools(deck(null).asRef(), { limits: { slideshowStartMs: 5000 }, requestSlideshow: () => new Promise(() => undefined) })
      const pending = t.run('slideshow', { action: 'start' })
      await vi.advanceTimersByTimeAsync(5000)
      expect(await pending).toMatchObject({ error: 'needs-user' })
    })

    it('ignores a late started, and a late rejection raises nothing', async () => {
      vi.useFakeTimers()
      const late = deferred<'started' | 'dismissed'>()
      const fake = fakeShow(0)
      let running: ViewerShow | null = null
      const v = deck(null, { slideshow: () => running })
      const t = tools(v, { requestSlideshow: () => late.promise })
      const pending = t.run('slideshow', { action: 'start' })
      await vi.advanceTimersByTimeAsync(120000)
      expect(await pending).toMatchObject({ error: 'needs-user' })
      running = fake.show
      const acquired = v.acquired()
      late.resolve('started')
      await vi.advanceTimersByTimeAsync(5000)
      expect(v.acquired()).toBe(acquired)

      const rejecting = deferred<'started' | 'dismissed'>()
      const t2 = tools(deck(null), { requestSlideshow: () => rejecting.promise })
      const pending2 = t2.run('slideshow', { action: 'start' })
      await vi.advanceTimersByTimeAsync(120000)
      expect(await pending2).toMatchObject({ error: 'needs-user' })
      rejecting.reject(new Error('late failure'))
      await vi.advanceTimersByTimeAsync(10)
    })

    it('leaves no timer behind once the hook settles', async () => {
      vi.useFakeTimers()
      const t = tools(deck(null), { requestSlideshow: async () => 'dismissed' })
      await t.run('slideshow', { action: 'start' })
      expect(vi.getTimerCount()).toBe(0)
    })
  })
})

describe('slideshow in the queue', () => {
  it('takes its turn behind an earlier view-moving call', async () => {
    const gate = deferred<void>()
    const fake = fakeShow(0)
    const v = deck(fake.show, {
      goTo: async () => {
        await gate.promise
        return { kind: 'slides', page: 1, count: 10, presenting: false }
      },
    })
    const t = tools(v)
    const first = t.run('go_to', { slide: 2 })
    const second = t.run('slideshow', { action: 'next' })
    await settle()
    expect(fake.calls.next).toBe(0)
    gate.resolve()
    await first
    await second
    expect(fake.calls.next).toBe(1)
  })
})

describe('slideshow start while waiting for the hook', () => {
  it('answers the slide of a show the person started another way, aborts the hook and leaves no timer', async () => {
    vi.useFakeTimers()
    const fake = fakeShow(2)
    let running: ViewerShow | null = null
    let signal: AbortSignal | undefined
    const v = deck(null, { slideshow: () => running })
    const t = tools(v, {
      requestSlideshow: (opts) => {
        signal = opts.signal
        return new Promise(() => undefined)
      },
    })
    const pending = t.run('slideshow', { action: 'start' })
    await vi.advanceTimersByTimeAsync(1000)
    expect(signal?.aborted).toBe(false)
    running = fake.show
    await vi.advanceTimersByTimeAsync(250)
    expect(await pending).toEqual({ slide: 3, presenting: true })
    expect(signal?.aborted).toBe(true)
    expect(vi.getTimerCount()).toBe(0)
  })

  it('polls the controller bound at submit every 250 ms and acquires no other', async () => {
    vi.useFakeTimers()
    const v = deck(null)
    const t = tools(v, { requestSlideshow: () => new Promise(() => undefined), limits: { slideshowStartMs: 1000 } })
    const pending = t.run('slideshow', { action: 'start' })
    await vi.advanceTimersByTimeAsync(0)
    const before = v.calls.slideshow.length
    await vi.advanceTimersByTimeAsync(750)
    expect(v.calls.slideshow.length - before).toBe(3)
    await vi.advanceTimersByTimeAsync(250)
    expect(await pending).toMatchObject({ error: 'needs-user' })
    expect(v.acquired()).toBe(1)
  })

  it('aborts the hook on timeout and leaves no timer', async () => {
    vi.useFakeTimers()
    let signal: AbortSignal | undefined
    const t = tools(deck(null), {
      requestSlideshow: (opts) => {
        signal = opts.signal
        return new Promise(() => undefined)
      },
    })
    const pending = t.run('slideshow', { action: 'start' })
    await vi.advanceTimersByTimeAsync(119999)
    expect(signal?.aborted).toBe(false)
    await vi.advanceTimersByTimeAsync(1)
    expect(await pending).toMatchObject({ error: 'needs-user' })
    expect(signal?.aborted).toBe(true)
    expect(vi.getTimerCount()).toBe(0)
  })

  it('stops polling once the hook settles', async () => {
    vi.useFakeTimers()
    const hook = deferred<'started' | 'dismissed'>()
    const v = deck(null)
    const pending = tools(v, { requestSlideshow: () => hook.promise }).run('slideshow', { action: 'start' })
    await vi.advanceTimersByTimeAsync(600)
    hook.resolve('dismissed')
    expect(await pending).toMatchObject({ error: 'needs-user' })
    const acquired = v.acquired()
    await vi.advanceTimersByTimeAsync(2000)
    expect(v.acquired()).toBe(acquired)
    expect(vi.getTimerCount()).toBe(0)
  })

  it('a show the person starts on a new document after a swap is not reported: document-changed, hook aborted, no timer', async () => {
    vi.useFakeTimers()
    const old = deck(null)
    const fake = fakeShow(0)
    const fresh = deck(fake.show)
    let signal: AbortSignal | undefined
    const t = createDocumentTools(old.asRef(), {
      requestSlideshow: (opts) => {
        signal = opts.signal
        return new Promise(() => undefined)
      },
    })
    const pending = t.run('slideshow', { action: 'start' })
    await vi.advanceTimersByTimeAsync(300)
    old.swapTo(fresh)
    await vi.advanceTimersByTimeAsync(1000)
    expect(await pending).toMatchObject({ error: 'document-changed' })
    expect(signal?.aborted).toBe(true)
    expect(fresh.calls.slideshow).toEqual([])
    expect(vi.getTimerCount()).toBe(0)
  })
})

describe('slideshow checks its document after every await', () => {
  const swapDuringOutline = (show: ViewerShow | null, extra: Parameters<typeof fakeViewer>[0] = {}) => {
    const holder: { v?: ReturnType<typeof fakeViewer> } = {}
    holder.v = fakeViewer({
      slideshow: () => show,
      outline: async () => {
        holder.v!.emit({ type: 'document', source: 'user' })
        return DECK
      },
      ...extra,
    })
    return holder.v
  }

  it('next does not step a show when the document changed while outline was read', async () => {
    const fake = fakeShow(0)
    const v = swapDuringOutline(fake.show)
    expect(await tools(v).run('slideshow', { action: 'next' })).toMatchObject({ error: 'document-changed' })
    expect(fake.calls.next).toBe(0)
  })

  it('exit does not end a show when the document changed while outline was read', async () => {
    const fake = fakeShow(0)
    const v = swapDuringOutline(fake.show)
    expect(await tools(v).run('slideshow', { action: 'exit' })).toMatchObject({ error: 'document-changed' })
    expect(fake.calls.exit).toBe(0)
  })

  it('start does not call the hook when the document changed while outline was read', async () => {
    const hook = vi.fn(async () => 'started' as const)
    const v = swapDuringOutline(null)
    expect(await tools(v, { requestSlideshow: hook }).run('slideshow', { action: 'start', slide: 2 })).toMatchObject({ error: 'document-changed' })
    expect(hook).not.toHaveBeenCalled()
  })

  it('start does not call the hook when the document changed while it looked for a running show', async () => {
    const hook = vi.fn(async () => 'started' as const)
    const holder: { v?: ReturnType<typeof fakeViewer> } = {}
    holder.v = fakeViewer({
      outline: async () => DECK,
      slideshow: () => {
        holder.v!.emit({ type: 'document', source: 'user' })
        return null
      },
    })
    expect(await tools(holder.v, { requestSlideshow: hook }).run('slideshow', { action: 'start' })).toMatchObject({ error: 'document-changed' })
    expect(hook).not.toHaveBeenCalled()
  })
})
