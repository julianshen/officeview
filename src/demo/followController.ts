import type { ViewerController, ViewerEvent } from '../components/controller/types'

/**
 * Hears the viewer's controller events the way the CHANGELOG asks a host to: after a `document` event it calls
 * controller() again and, when that hands back another controller (the viewer switched path), moves the subscription
 * to it. Returns the function that stops listening.
 */
export function followController(acquire: () => Promise<ViewerController | undefined> | undefined, listener: (e: ViewerEvent) => void): () => void {
  let stopped = false
  let current: ViewerController | undefined
  let off: (() => void) | undefined
  // Only the latest acquisition may subscribe: an older one that resolves later answers for a viewer already gone.
  let latest = 0
  const follow = async () => {
    const turn = ++latest
    let next: ViewerController | undefined
    // A viewer that has no controller (a streamed document, a load that failed) leaves the subscription as it is.
    try { next = await acquire() } catch { return }
    if (stopped || turn !== latest || !next || next === current) return
    off?.()
    current = next
    // The handle is updated in the commit that emitted the event: ask for it once that commit is done.
    off = next.on((e) => { listener(e); if (e.type === 'document') queueMicrotask(() => void follow()) })
  }
  void follow()
  return () => { stopped = true; off?.() }
}
