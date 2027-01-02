/**
 * What a Python run's thread starts with. Like `worker/entry.ts`: the request is posted as soon as the thread is
 * made, and a message that arrives while `job-worker.ts` is still loading (its modules await) would be lost. So
 * it is kept here and handed over once the handler is set.
 */
export {}
declare const self: { onmessage: ((e: MessageEvent) => unknown) | null }

const early: MessageEvent[] = []
self.onmessage = (e) => { early.push(e) }
await import('./job-worker')
for (const e of early) void self.onmessage?.(e)
