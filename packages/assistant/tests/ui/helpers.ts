import type { ViewerError, ViewerShow } from 'officeview'
import { fakeViewer, type FakeViewer } from '../fake'

export interface Deferred<T> {
  promise: Promise<T>
  resolve(value: T): void
  reject(reason: unknown): void
}

export function deferred<T>(): Deferred<T> {
  let resolve!: (value: T) => void
  let reject!: (reason: unknown) => void
  const promise = new Promise<T>((res, rej) => {
    resolve = res
    reject = rej
  })
  return { promise, resolve, reject }
}

/** Lets pending promise chains run, including ones that pass through a macrotask. */
export async function flush(): Promise<void> {
  for (let round = 0; round < 3; round += 1) {
    for (let i = 0; i < 30; i += 1) await Promise.resolve()
    await new Promise((resolve) => setTimeout(resolve, 0))
  }
}

/** A clock and timers driven by hand: `advance` moves time and runs the timers that fall due, in order. */
export function manualClock() {
  let time = 0
  let next = 0
  const timers = new Map<number, { at: number; run: () => void }>()
  const setTimer = (run: () => void, ms = 0) => {
    next += 1
    timers.set(next, { at: time + ms, run })
    return next
  }
  const clearTimer = (id: number | undefined) => {
    if (id !== undefined) timers.delete(id)
  }
  return {
    now: () => time,
    setTimer: setTimer as unknown as typeof setTimeout,
    clearTimer: clearTimer as unknown as typeof clearTimeout,
    pending: () => timers.size,
    advance(ms: number) {
      const end = time + ms
      for (;;) {
        const due = [...timers.entries()].filter(([, t]) => t.at <= end).sort((a, b) => a[1].at - b[1].at)[0]
        if (!due) break
        timers.delete(due[0])
        time = due[1].at
        due[1].run()
      }
      time = end
    },
  }
}

export interface PresentCall {
  opts: unknown
}

export interface DeckViewer extends FakeViewer {
  presents: PresentCall[]
  presentFromCalls: number[]
  /** Settles the latest present() call. */
  present: Deferred<unknown>
  show: { current: ViewerShow | null }
}

/**
 * A fake deck whose handle also has `present` (recording each call synchronously) and, unless `presentFrom` is null,
 * a controller `presentFrom`.
 */
export function deckViewer(opts: { count?: number; presentFrom?: ((page: number) => number | ViewerError) | null } = {}): DeckViewer {
  const show: { current: ViewerShow | null } = { current: null }
  const v = fakeViewer({
    outline: async () => ({ kind: 'slides', count: opts.count ?? 5, copyAllowed: true }),
    slideshow: () => show.current,
  })
  const presents: PresentCall[] = []
  const presentFromCalls: number[] = []
  const result = v as DeckViewer
  result.presents = presents
  result.presentFromCalls = presentFromCalls
  result.show = show
  result.present = deferred<unknown>()
  const handle = v.ref.current as unknown as Record<string, unknown>
  handle.present = (o: unknown) => {
    presents.push({ opts: o })
    result.present = deferred<unknown>()
    return result.present.promise
  }
  if (opts.presentFrom !== null) {
    const map = opts.presentFrom ?? ((page: number) => page)
    v.controller.presentFrom = (page: number) => {
      presentFromCalls.push(page)
      return map(page)
    }
  }
  return result
}

export function runningShow(page: number): ViewerShow {
  return {
    page,
    next: () => undefined,
    previous: () => undefined,
    goTo: () => undefined,
    exit: () => undefined,
    ended: new Promise<void>(() => undefined),
  }
}
