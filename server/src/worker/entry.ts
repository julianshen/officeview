/**
 * What a render worker starts with: it keeps the messages that arrive while the renderer is still loading, then
 * hands them over.
 *
 * The pool posts a worker's first message as soon as it has made it. Loading the renderer awaits (its modules have
 * top-level awaits), and a message delivered during such a wait, before `render-worker.ts` has set its handler,
 * is lost: the worker then never answers, and never counts as loaded. Measured on Bun 1.4.5 with the bundled
 * worker. So the handler below is set first, in a module that awaits nothing before it.
 */
export {}
declare const self: { onmessage: ((e: MessageEvent) => unknown) | null }

const early: MessageEvent[] = []
self.onmessage = (e) => { early.push(e) }
await import('./render-worker')
// `render-worker.ts` has set its own handler: the kept messages go to it in the order they came.
for (const e of early) void self.onmessage?.(e)
