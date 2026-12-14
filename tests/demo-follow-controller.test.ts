/**
 * The demo's controller panel follows the viewer's controller as the CHANGELOG asks hosts to: after a `document`
 * event it calls controller() again and, when that is another controller, moves its subscription there.
 */
import { describe, expect, test, vi } from 'vitest'
import { followController } from '../src/demo/followController'
import type { ViewerController, ViewerEvent } from '../src/components/controller/types'

function fake() {
  const listeners = new Set<(e: ViewerEvent) => void>()
  const off = vi.fn()
  const c = { on: vi.fn((fn: (e: ViewerEvent) => void) => { listeners.add(fn); return () => { listeners.delete(fn); off() } }) } as unknown as ViewerController
  return { c, off, emit: (e: ViewerEvent) => { for (const fn of [...listeners]) fn(e) }, count: () => listeners.size }
}
const settle = () => new Promise((r) => setTimeout(r, 0))

describe('followController', () => {
  test('a document event re-acquires: another controller takes the subscription, the old one is dropped', async () => {
    const a = fake(), b = fake()
    let current = a.c
    const heard: ViewerEvent[] = []
    const stop = followController(async () => current, (e) => heard.push(e))
    await settle()
    expect(a.count()).toBe(1)
    current = b.c
    a.emit({ type: 'document', source: 'user' })
    await settle()
    expect(a.off).toHaveBeenCalledTimes(1)
    expect(b.count()).toBe(1)
    b.emit({ type: 'navigate', page: 1, source: 'user' })
    expect(heard).toEqual([{ type: 'document', source: 'user' }, { type: 'navigate', page: 1, source: 'user' }])
    stop()
    expect(b.count()).toBe(0)
  })

  test('the same controller handed back keeps its one subscription', async () => {
    const a = fake()
    const stop = followController(async () => a.c, () => {})
    await settle()
    a.emit({ type: 'document', source: 'user' })
    await settle()
    expect(a.c.on).toHaveBeenCalledTimes(1)
    expect(a.count()).toBe(1)
    stop()
  })

  test('a slower, older acquisition is dropped: the latest one keeps the subscription', async () => {
    const a = fake(), b = fake(), latest = fake()
    let release!: (c: ViewerController) => void
    const slow = new Promise<ViewerController>((resolve) => { release = resolve })
    const answers = [Promise.resolve(a.c), slow, Promise.resolve(latest.c)]
    const stop = followController(() => answers.shift(), () => {})
    await settle()
    // The viewer switched path twice: the first re-acquisition is still loading when the second resolves.
    a.emit({ type: 'document', source: 'user' })
    await settle()
    a.emit({ type: 'document', source: 'user' })
    await settle()
    expect(latest.count()).toBe(1)
    release(b.c)
    await settle()
    expect(b.count()).toBe(0)
    expect(latest.count()).toBe(1)
    stop()
  })

  test('a controller() that rejects or a stop before it resolves subscribes nothing', async () => {
    const a = fake()
    followController(async () => { throw new Error('not-ready: loading') }, () => {})
    const stop = followController(async () => a.c, () => {})
    stop()
    await settle()
    expect(a.count()).toBe(0)
  })
})
