import type { OfficeViewerHandle, ViewerController, ViewerEvent, ViewerPosition } from 'officeview'
import type { ViewerRef } from '../src/types'

export type ControllerMethod = keyof ViewerController
export type FakeCalls = Record<ControllerMethod, unknown[][]>

export interface FakeViewer {
  ref: { current: OfficeViewerHandle | null }
  calls: FakeCalls
  controller: ViewerController
  acquired(): number
  asRef(): ViewerRef
  /** Sends `event` to every listener subscribed through this controller's on(). */
  emit(event: ViewerEvent): void
  /** How many listeners are subscribed through on() right now. */
  listening(): number
  /** The host opens another document: this controller emits `document`, and the handle hands out `next`'s controller. */
  swapTo(next: FakeViewer): void
}

const METHODS: ControllerMethod[] = ['outline', 'text', 'cells', 'search', 'showMatch', 'clearSearch', 'goTo', 'where', 'slideshow', 'on']

const POSITION: ViewerPosition = { kind: 'document', page: 0, count: 1, presenting: false }

function defaults(): ViewerController {
  return {
    outline: async () => ({ kind: 'document', count: 1, copyAllowed: true }),
    text: async () => ({ text: '' }),
    cells: async (sheet, range) => ({ sheet: String(sheet), range, cells: [], truncated: false }),
    search: async (query) => ({ query, total: 0, matches: [] }),
    showMatch: async () => ({ page: 0 }),
    clearSearch: () => undefined,
    goTo: async () => POSITION,
    where: () => POSITION,
    slideshow: () => null,
    on: () => () => undefined,
  }
}

export function fakeViewer(overrides: Partial<ViewerController> = {}): FakeViewer {
  const listeners = new Set<(e: ViewerEvent) => void>()
  const subscribe = (listener: (e: ViewerEvent) => void) => {
    listeners.add(listener)
    return () => {
      listeners.delete(listener)
    }
  }
  const base = { ...defaults(), on: subscribe, ...overrides }
  const calls = Object.fromEntries(METHODS.map((m) => [m, []])) as unknown as FakeCalls
  const controller = Object.fromEntries(
    METHODS.map((method) => [
      method,
      (...args: unknown[]) => {
        calls[method].push(args)
        return (base[method] as (...a: unknown[]) => unknown)(...args)
      },
    ]),
  ) as unknown as ViewerController
  let acquired = 0
  let current: ViewerController = controller
  const handle = {
    controller: async () => {
      acquired += 1
      return current
    },
  } as unknown as OfficeViewerHandle
  const ref = { current: handle as OfficeViewerHandle | null }
  const emit = (event: ViewerEvent) => {
    for (const listener of [...listeners]) listener(event)
  }
  return {
    ref,
    calls,
    controller,
    acquired: () => acquired,
    asRef: () => ref,
    emit,
    listening: () => listeners.size,
    swapTo(next) {
      current = next.controller
      emit({ type: 'document', source: 'user' })
    },
  }
}
