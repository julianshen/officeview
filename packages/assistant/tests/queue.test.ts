import { describe, expect, it } from 'vitest'
import { createDocumentTools } from '../src/index'
import { createQueue } from '../src/queue'
import type { ViewerError, ViewerPosition } from 'officeview'
import { fakeViewer } from './fake'

interface Deferred<T> {
  promise: Promise<T>
  resolve(value: T): void
  reject(reason: unknown): void
}

function deferred<T>(): Deferred<T> {
  let resolve!: (value: T) => void
  let reject!: (reason: unknown) => void
  const promise = new Promise<T>((res, rej) => {
    resolve = res
    reject = rej
  })
  return { promise, resolve, reject }
}

async function settle(): Promise<void> {
  for (let i = 0; i < 20; i += 1) await Promise.resolve()
}

const POSITION: ViewerPosition = { kind: 'document', page: 0, count: 5, presenting: false }

describe('createQueue', () => {
  it('runs tasks one at a time in the order enqueued', async () => {
    const queue = createQueue(8)
    const order: string[] = []
    const gates = [deferred<void>(), deferred<void>(), deferred<void>()]
    const results = ['a', 'b', 'c'].map((name, i) =>
      queue.enqueue(async () => {
        order.push(`start ${name}`)
        await gates[i].promise
        order.push(`end ${name}`)
        return name
      }),
    )
    await settle()
    expect(order).toEqual(['start a'])
    gates[0].resolve()
    await settle()
    expect(order).toEqual(['start a', 'end a', 'start b'])
    gates[1].resolve()
    gates[2].resolve()
    expect(await Promise.all(results)).toEqual(['a', 'b', 'c'])
    expect(order).toEqual(['start a', 'end a', 'start b', 'end b', 'start c', 'end c'])
  })

  it('goes on after a task throws, and hands the throw to its own caller', async () => {
    const queue = createQueue(8)
    const first = queue.enqueue(async () => {
      throw new Error('boom')
    })
    const second = queue.enqueue(async () => 'ok')
    await expect(first).rejects.toThrow('boom')
    expect(await second).toBe('ok')
  })

  it('releases the next waiter when a task throws synchronously', async () => {
    const queue = createQueue(8)
    const gate = deferred<void>()
    const first = queue.enqueue(() => {
      throw new Error('sync boom')
    })
    const second = queue.enqueue(async () => gate.promise.then(() => 'second'))
    const third = queue.enqueue(async () => 'third')
    await expect(first).rejects.toThrow('sync boom')
    gate.resolve()
    expect(await second).toBe('second')
    expect(await third).toBe('third')
  })

  it('answers busy at once when eight calls are waiting behind the running one', async () => {
    const queue = createQueue(8)
    const gate = deferred<void>()
    const running = queue.enqueue(async () => gate.promise.then(() => 'run'))
    const waiting = Array.from({ length: 8 }, (_, i) => queue.enqueue(async () => i))
    const ninth = await queue.enqueue(async () => 'never')
    expect(ninth).toMatchObject({ error: 'busy' })
    expect(typeof (ninth as { message: string }).message).toBe('string')
    gate.resolve()
    expect(await running).toBe('run')
    expect(await Promise.all(waiting)).toEqual([0, 1, 2, 3, 4, 5, 6, 7])
  })

  it('accepts a call again once the line has moved', async () => {
    const queue = createQueue(1)
    const gate = deferred<void>()
    const a = queue.enqueue(async () => gate.promise)
    const b = queue.enqueue(async () => 'b')
    expect(await queue.enqueue(async () => 'c')).toMatchObject({ error: 'busy' })
    gate.resolve()
    await a
    await b
    expect(await queue.enqueue(async () => 'd')).toBe('d')
  })
})

describe('the view-moving queue in run', () => {
  function recording() {
    const started: string[] = []
    const gates: Array<Deferred<ViewerPosition | ViewerError>> = []
    const v = fakeViewer({
      goTo: (target) => {
        started.push(`goTo ${JSON.stringify(target)}`)
        const gate = deferred<ViewerPosition | ViewerError>()
        gates.push(gate)
        return gate.promise
      },
      showMatch: async (index) => {
        started.push(`showMatch ${index}`)
        return { page: 0 }
      },
      search: async (query) => {
        started.push(`search ${query}`)
        return { query, total: 0, matches: [] }
      },
      text: async (target, opts) => {
        started.push(`text ${JSON.stringify(target)} reveal=${opts?.reveal}`)
        return { text: 'T' }
      },
      cells: async (sheet, range, opts) => {
        started.push(`cells ${String(sheet)} ${range} reveal=${opts?.reveal}`)
        return { sheet: 'S', range, cells: [], truncated: false }
      },
    })
    return { v, started, gates, tools: createDocumentTools(v.asRef()) }
  }

  it('runs a second go_to and a show_match after a pending go_to, in the order received', async () => {
    const { started, gates, tools } = recording()
    const first = tools.run('go_to', { page: 1 })
    const second = tools.run('go_to', { page: 2 })
    const third = tools.run('show_match', { match: 1 })
    await settle()
    expect(started).toEqual(['goTo {"page":0}'])
    gates[0].resolve(POSITION)
    await settle()
    expect(started).toEqual(['goTo {"page":0}', 'goTo {"page":1}'])
    gates[1].resolve(POSITION)
    await Promise.all([first, second, third])
    expect(started).toEqual(['goTo {"page":0}', 'goTo {"page":1}', 'showMatch 0'])
  })

  it('queues search behind a pending go_to', async () => {
    const { started, gates, tools } = recording()
    const first = tools.run('go_to', { page: 1 })
    const second = tools.run('search', { query: 'q' })
    await settle()
    expect(started).toEqual(['goTo {"page":0}'])
    gates[0].resolve(POSITION)
    await Promise.all([first, second])
    expect(started).toEqual(['goTo {"page":0}', 'search q'])
  })

  it('runs get_text without reveal at once, during a pending go_to', async () => {
    const { started, gates, tools } = recording()
    const move = tools.run('go_to', { page: 1 })
    expect(await tools.run('get_text', { page: 1 })).toMatchObject({ text: 'T' })
    expect(started).toEqual(['goTo {"page":0}', 'text {"page":0} reveal=false'])
    gates[0].resolve(POSITION)
    await move
  })

  it('makes get_text with reveal wait its turn', async () => {
    const { started, gates, tools } = recording()
    const move = tools.run('go_to', { page: 1 })
    const read = tools.run('get_text', { page: 1, reveal: true })
    await settle()
    expect(started).toEqual(['goTo {"page":0}'])
    gates[0].resolve(POSITION)
    expect(await read).toMatchObject({ text: 'T' })
    await move
    expect(started).toEqual(['goTo {"page":0}', 'text {"page":0} reveal=true'])
  })

  it('makes get_cells with reveal wait its turn and without reveal run at once', async () => {
    const { started, gates, tools } = recording()
    const move = tools.run('go_to', { page: 1 })
    await tools.run('get_cells', { sheet: 'S', range: 'A1' })
    const revealed = tools.run('get_cells', { sheet: 'S', range: 'B2', reveal: true })
    await settle()
    expect(started).toEqual(['goTo {"page":0}', 'cells S A1 reveal=false'])
    gates[0].resolve(POSITION)
    await Promise.all([move, revealed])
    expect(started).toEqual(['goTo {"page":0}', 'cells S A1 reveal=false', 'cells S B2 reveal=true'])
  })

  it('does not block the next call when one fails, rejects or throws', async () => {
    const { v, started, gates, tools } = recording()
    const first = tools.run('go_to', { page: 1 })
    const second = tools.run('go_to', { page: 2 })
    const third = tools.run('go_to', { page: 3 })
    await settle()
    gates[0].resolve({ error: 'no-such-page', message: 'none' })
    await settle()
    gates[1].reject(new Error('controller exploded'))
    await settle()
    gates[2].resolve(POSITION)
    expect(await first).toEqual({ error: 'no-such-page', message: 'none' })
    expect(await second).toEqual({ error: 'viewer-error', message: 'controller exploded' })
    expect(await third).toMatchObject({ kind: 'document' })
    expect(started).toHaveLength(3)
    expect(v.acquired()).toBe(3)
  })

  it('does not block the next call when the controller cannot be acquired', async () => {
    const { v, gates, tools } = recording()
    const original = v.ref.current
    v.ref.current = null
    expect(await tools.run('go_to', { page: 1 })).toMatchObject({ error: 'no-viewer' })
    v.ref.current = original
    const next = tools.run('go_to', { page: 1 })
    await settle()
    gates[0].resolve(POSITION)
    expect(await next).toMatchObject({ kind: 'document' })
  })

  it('answers busy at once when eight view-moving calls are waiting', async () => {
    const { started, gates, tools } = recording()
    const calls = Array.from({ length: 9 }, (_, i) => tools.run('go_to', { page: i + 1 }))
    const tenth = await tools.run('go_to', { page: 10 })
    expect(tenth).toMatchObject({ error: 'busy' })
    await settle()
    expect(started).toEqual(['goTo {"page":0}'])
    for (let i = 0; i < 9; i += 1) {
      await settle()
      gates[i].resolve(POSITION)
    }
    const results = await Promise.all(calls)
    expect(results.every((r) => (r as { kind?: string }).kind === 'document')).toBe(true)
    expect(started).toHaveLength(9)
  })

  it('does not count a read without reveal against the line', async () => {
    const { gates, tools } = recording()
    const calls = Array.from({ length: 9 }, (_, i) => tools.run('go_to', { page: i + 1 }))
    expect(await tools.run('get_text', { page: 1 })).toMatchObject({ text: 'T' })
    for (let i = 0; i < 9; i += 1) {
      await settle()
      gates[i].resolve(POSITION)
    }
    await Promise.all(calls)
  })

  it('never queues bad input and never moves the view for it', async () => {
    const { started, gates, tools } = recording()
    const move = tools.run('go_to', { page: 1 })
    expect(await tools.run('go_to', { page: 0 })).toMatchObject({ error: 'bad-input' })
    expect(await tools.run('go_to', {})).toMatchObject({ error: 'bad-input' })
    await settle()
    expect(started).toEqual(['goTo {"page":0}'])
    gates[0].resolve(POSITION)
    await move
  })

  it('keeps one queue per tools object', async () => {
    const a = recording()
    const b = recording()
    const first = a.tools.run('go_to', { page: 1 })
    const second = b.tools.run('go_to', { page: 1 })
    await settle()
    expect(a.started).toEqual(['goTo {"page":0}'])
    expect(b.started).toEqual(['goTo {"page":0}'])
    a.gates[0].resolve(POSITION)
    b.gates[0].resolve(POSITION)
    await Promise.all([first, second])
  })
})
