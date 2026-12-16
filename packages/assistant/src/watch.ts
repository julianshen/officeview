import type { ViewerController } from 'officeview'
import type { ViewerRef } from './types'

/**
 * One tools object's view of which document is open. It keeps a `document` listener on the controller it acquired
 * last, for the life of the tools object, and counts `document` events as a generation. A call reads the generation
 * when it is made; the call is stale once the generation has moved.
 */
export interface DocumentWatch {
  /** The generation now, or undefined while no controller has been acquired yet. */
  generation(): number | undefined
  /** Resolves when the generation moves past `generation`. */
  changedFrom(generation: number): Promise<void>
  /** Acquires the viewer's controller and, when it is a different object from the last one, watches it instead. */
  acquire(viewerRef: ViewerRef): Promise<ViewerController>
}

export function createWatch(): DocumentWatch {
  let generation = 0
  let watched: ViewerController | undefined
  let off: (() => void) | undefined
  let announce: () => void = () => undefined
  let next = new Promise<void>((resolve) => {
    announce = resolve
  })

  function bump(): void {
    generation += 1
    const done = announce
    next = new Promise<void>((resolve) => {
      announce = resolve
    })
    done()
  }

  function watch(controller: ViewerController): void {
    if (controller === watched) return
    const previous = off
    watched = controller
    off = controller.on((event) => {
      if (event.type === 'document' && watched === controller) bump()
    })
    previous?.()
  }

  return {
    generation: () => (watched === undefined ? undefined : generation),
    changedFrom: (from) => (generation !== from ? Promise.resolve() : next.then(() => undefined)),
    async acquire(viewerRef) {
      const handle = viewerRef.current
      if (!handle) throw NO_HANDLE
      const controller = await handle.controller()
      watch(controller)
      return controller
    },
  }
}

/** Thrown by `acquire` when the ref is empty; the binding answers no-viewer for it. */
export const NO_HANDLE = Symbol('no-viewer')
