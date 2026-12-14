/**
 * The part of a sheet viewer's controller link that outlives any one mount: InteractiveSheetDoc remounts its
 * viewer on every document or source swap, so the epoch counter and the listener set live here, keyed by the
 * host's controllerRef. Lazy: imported by the sheet viewer chunk and the sheet controller only.
 */
export interface SheetHub {
  epoch: number
  listeners: Set<() => void>
  subscribe(fn: () => void): () => void
  notify(): void
}

const hubs = new WeakMap<object, SheetHub>()

export function hubOf(ref: object): SheetHub {
  let hub = hubs.get(ref)
  if (!hub) {
    const listeners = new Set<() => void>()
    hub = {
      epoch: 0, listeners,
      subscribe: (fn) => (listeners.add(fn), () => { listeners.delete(fn) }),
      notify: () => { for (const fn of [...listeners]) fn() },
    }
    hubs.set(ref, hub)
  }
  return hub
}
