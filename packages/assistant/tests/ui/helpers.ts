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

/** The stylesheet split at its `@media (prefers-reduced-motion: no-preference)` block: `motion` is that block, `still` is the rest. */
export function motionSplit(css: string): { still: string; motion: string } {
  const start = css.indexOf('@media (prefers-reduced-motion: no-preference)')
  if (start < 0) throw new Error('no motion block')
  let depth = 0
  let end = css.length
  for (let at = css.indexOf('{', start); at < css.length; at += 1) {
    if (css[at] === '{') depth += 1
    if (css[at] === '}') {
      depth -= 1
      if (depth === 0) {
        end = at + 1
        break
      }
    }
  }
  return { still: css.slice(0, start) + css.slice(end), motion: css.slice(start, end) }
}

export interface FakeShow extends ViewerShow {
  /** The show's host element (focusable, attached to the document body). */
  readonly host: HTMLElement
  /** Whether the show still runs. */
  running(): boolean
  /** Keys that reached a native keydown listener on the host. */
  readonly hostKeys: string[]
  /** How many summon listeners are registered now. */
  summoners(): number
  /** Presses `A` on the show: calls every summon listener. */
  summon(): void
  /** Ends the show: the host's children (the layer) go, then `ended` resolves. */
  end(): void
  /** How many times `layer()` was called. */
  layerCalls(): number
}

/**
 * A running show with a real host element and an in-show layer, as the viewer's local and streamed shows have. An Esc
 * that reaches the host ends the show, as the viewer's does. `doc` is the document the host lives in (default: this one).
 */
export function fakeShow(page = 0, opts: { layer?: boolean; doc?: Document } = {}): FakeShow {
  const doc = opts.doc ?? document
  const host = doc.createElement('div')
  host.setAttribute('data-officeview-show', '')
  host.tabIndex = -1
  doc.body.appendChild(host)
  const hostKeys: string[] = []
  host.addEventListener('keydown', (event) => {
    hostKeys.push(event.key)
    if (event.key === 'Escape') show.end()
  })
  const summoners = new Set<() => void>()
  let layer: HTMLElement | null = null
  let live = true
  let layerCalls = 0
  let finish!: () => void
  const ended = new Promise<void>((resolve) => {
    finish = resolve
  })
  const show: FakeShow = {
    page,
    host,
    running: () => live,
    hostKeys,
    next: () => undefined,
    previous: () => undefined,
    goTo: () => undefined,
    exit: () => show.end(),
    ended,
    onSummon(listener) {
      if (!live) return () => undefined
      const own = () => listener()
      summoners.add(own)
      return () => {
        summoners.delete(own)
      }
    },
    summoners: () => summoners.size,
    summon() {
      for (const listener of [...summoners]) listener()
    },
    end() {
      if (!live) return
      live = false
      summoners.clear()
      host.replaceChildren()
      layer = null
      finish()
    },
    layerCalls: () => layerCalls,
  }
  if (opts.layer !== false) {
    show.layer = () => {
      layerCalls += 1
      if (!live) return null
      if (!layer) {
        layer = doc.createElement('div')
        layer.setAttribute('data-officeview-show-layer', '')
        layer.style.pointerEvents = 'none'
        host.appendChild(layer)
      }
      return layer
    }
  }
  return show
}
