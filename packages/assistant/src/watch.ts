import type { ViewerController } from 'officeview'
import type { ViewerRef } from './types'

/**
 * One tools object's view of which document is open. It keeps a `document` listener on the controller of its newest
 * acquisition, for the life of the tools object, and counts `document` events as a generation. A call reads the
 * generation when it is made; the call is stale once the generation has moved.
 */
export interface DocumentWatch {
  /** The generation now, or undefined while no controller has been acquired yet. */
  generation(): number | undefined
  /** Calls `callback` on each later `document` event until the returned function is called. */
  onChange(callback: () => void): () => void
  /** How many change callbacks are registered now. */
  waiting(): number
  /**
   * Acquires the viewer's controller. When this is the newest acquisition to resolve and its controller is a different
   * object from the watched one, the listener moves to it; an older acquisition that resolves later moves nothing.
   */
  acquire(viewerRef: ViewerRef): Promise<ViewerController>
  /** Removes the listener and stops watching for good. */
  dispose(): void
}

/** Thrown by `acquire` when the ref is empty; the binding answers no-viewer for it. */
export const NO_HANDLE = Symbol('no-viewer')

export function createWatch(): DocumentWatch {
  let generation = 0
  let watched: ViewerController | undefined
  let off: (() => void) | undefined
  let issued = 0
  let applied = 0
  let disposed = false
  const callbacks = new Set<() => void>()

  function bump(): void {
    generation += 1
    for (const callback of [...callbacks]) callback()
  }

  function unwatch(): void {
    const previous = off
    off = undefined
    previous?.()
  }

  function watch(controller: ViewerController, ticket: number): void {
    if (disposed || ticket < applied) return
    applied = ticket
    if (controller === watched) return
    unwatch()
    watched = controller
    off = controller.on((event) => {
      if (event.type === 'document' && watched === controller) bump()
    })
  }

  return {
    generation: () => (watched === undefined ? undefined : generation),
    onChange(callback) {
      callbacks.add(callback)
      return () => {
        callbacks.delete(callback)
      }
    },
    waiting: () => callbacks.size,
    async acquire(viewerRef) {
      issued += 1
      const ticket = issued
      const handle = viewerRef.current
      if (!handle) throw NO_HANDLE
      const controller = await handle.controller()
      watch(controller, ticket)
      return controller
    },
    dispose() {
      if (disposed) return
      disposed = true
      unwatch()
      callbacks.clear()
    },
  }
}
