import { describe, expect, it } from 'vitest'
import type { ViewerError } from 'officeview'
import { createDocumentTools } from '../src/index'
import { fakeViewer } from './fake'

function deferred<T>() {
  let resolve!: (value: T) => void
  const promise = new Promise<T>((res) => {
    resolve = res
  })
  return { promise, resolve }
}

async function settle(): Promise<void> {
  for (let i = 0; i < 20; i += 1) await Promise.resolve()
}

/** Deck A whose first go_to waits on `gate`, so later view-moving calls queue behind it. */
function slowDeck(gate: Promise<void>) {
  return fakeViewer({
    outline: async () => ({ kind: 'slides', count: 5, copyAllowed: true }),
    goTo: async () => {
      await gate
      return { kind: 'slides', page: 0, count: 5, presenting: false }
    },
    text: async () => ({ text: 'text of deck A' }),
  })
}

describe('a call stays with the document open when it was made', () => {
  it('a queued get_text { reveal: true } across a swap answers document-changed and never reaches either controller', async () => {
    const gate = deferred<void>()
    const a = slowDeck(gate.promise)
    const b = fakeViewer({ text: async () => ({ text: 'text of deck B' }) })
    const tools = createDocumentTools(a.asRef())
    const first = tools.run('go_to', { slide: 1 })
    const read = tools.run('get_text', { slide: 1, reveal: true })
    await settle()
    a.swapTo(b)
    gate.resolve()
    await first
    expect(await read).toMatchObject({ error: 'document-changed' })
    expect(b.calls.text).toEqual([])
    expect(a.calls.text).toEqual([])
    expect(b.acquired()).toBe(0)
  })

  it('a queued go_to across a swap answers document-changed and does not move the new document', async () => {
    const gate = deferred<void>()
    const a = slowDeck(gate.promise)
    const b = fakeViewer()
    const tools = createDocumentTools(a.asRef())
    const first = tools.run('go_to', { slide: 1 })
    const second = tools.run('go_to', { slide: 3 })
    await settle()
    a.swapTo(b)
    gate.resolve()
    expect(await first).toMatchObject({ error: 'document-changed' })
    expect(await second).toMatchObject({ error: 'document-changed' })
    expect(a.calls.goTo).toHaveLength(1)
    expect(b.calls.goTo).toEqual([])
  })

  it('a read without reveal whose document changes while it runs answers document-changed, not the old answer', async () => {
    const gate = deferred<void>()
    const a = fakeViewer({
      outline: async () => {
        await gate.promise
        return { kind: 'document', count: 1, headings: [{ level: 1, text: 'old' }], copyAllowed: true }
      },
    })
    const b = fakeViewer()
    const pending = createDocumentTools(a.asRef()).run('get_outline', {})
    await settle()
    a.swapTo(b)
    gate.resolve()
    expect(await pending).toMatchObject({ error: 'document-changed' })
    expect(b.calls.outline).toEqual([])
  })

  it('acquires the controller once per call and keeps one document listener for the life of the tools object', async () => {
    const v = fakeViewer()
    const tools = createDocumentTools(v.asRef())
    const pending = tools.run('go_to', { page: 1 })
    await settle()
    expect(v.acquired()).toBe(1)
    await pending
    await tools.run('get_outline', {})
    await settle()
    expect(v.acquired()).toBe(2)
    expect(v.listening()).toBe(1)
  })

  it('answers normally when no document event arrives', async () => {
    const v = fakeViewer({ text: async () => ({ text: 'hello' }) })
    expect(await createDocumentTools(v.asRef()).run('get_text', { page: 1 })).toEqual({ page: 1, text: 'hello', truncated: false })
  })

  it('ignores events other than document', async () => {
    const gate = deferred<void>()
    const v = fakeViewer({
      text: async () => {
        await gate.promise
        return { text: 'kept' }
      },
    })
    const pending = createDocumentTools(v.asRef()).run('get_text', { page: 1 })
    await settle()
    v.emit({ type: 'navigate', page: 0, source: 'user' })
    v.emit({ type: 'search', query: 'x', total: 0, source: 'user' })
    gate.resolve()
    expect(await pending).toEqual({ page: 1, text: 'kept', truncated: false })
  })
})

describe('the tools write their own search-changed message', () => {
  const quoting: ViewerError = { error: 'search-changed', message: 'the find query was changed to "secret merger terms" during the call; search again' }

  it('search does not forward the query the person typed', async () => {
    const v = fakeViewer({ search: async () => quoting, outline: async () => ({ kind: 'document', count: 1, copyAllowed: false }) })
    const result = (await createDocumentTools(v.asRef()).run('search', { query: 'q' })) as { error: string; message: string }
    expect(result.error).toBe('search-changed')
    expect(result.message).not.toContain('secret merger terms')
    expect(result.message).toMatch(/person changed the search/)
  })

  it('show_match does not forward it either', async () => {
    const v = fakeViewer({ showMatch: async () => quoting })
    const result = (await createDocumentTools(v.asRef()).run('show_match', { match: 1 })) as { error: string; message: string }
    expect(result.error).toBe('search-changed')
    expect(result.message).not.toContain('secret merger terms')
  })
})

describe('run never rejects for a strange tool name', () => {
  it('answers unknown-tool for a revoked proxy', async () => {
    const { proxy, revoke } = Proxy.revocable({}, {})
    revoke()
    const result = (await createDocumentTools(fakeViewer().asRef()).run(proxy as never, {})) as { error: string }
    expect(result.error).toBe('unknown-tool')
  })

  it('answers unknown-tool for an object whose inspection throws', async () => {
    const hostile = new Proxy({}, { get: () => { throw new Error('no') }, ownKeys: () => { throw new Error('no') }, getPrototypeOf: () => { throw new Error('no') } })
    const result = (await createDocumentTools(fakeViewer().asRef()).run(hostile as never, {})) as { error: string }
    expect(result.error).toBe('unknown-tool')
  })
})

describe('the queue slot and the controller are taken when run is called', () => {
  it('keeps submit order when the first call acquires its controller slowly', async () => {
    const order: string[] = []
    const v = fakeViewer({
      search: async (query) => {
        order.push('search')
        return { query, total: 1, matches: [{ index: 0, page: 0 }] }
      },
      showMatch: async () => {
        order.push('showMatch')
        return { page: 0 }
      },
    })
    const slow = deferred<void>()
    let calls = 0
    const handle = {
      controller: async () => {
        calls += 1
        if (calls === 1) await slow.promise
        return v.controller
      },
    }
    const tools = createDocumentTools({ current: handle as never })
    const searching = tools.run('search', { query: 'q' })
    const showing = tools.run('show_match', { match: 1 })
    await settle()
    slow.resolve()
    await Promise.all([searching, showing])
    expect(order).toEqual(['search', 'showMatch'])
  })

  it('answers busy at once when eight calls wait, and a busy call acquires nothing', async () => {
    let acquisitions = 0
    const handle = {
      controller: () => {
        acquisitions += 1
        return new Promise(() => undefined)
      },
    }
    const tools = createDocumentTools({ current: handle as never })
    for (let i = 0; i < 9; i += 1) void tools.run('go_to', { page: 1 })
    let answer: unknown
    void tools.run('go_to', { page: 2 }).then((a) => {
      answer = a
    })
    await settle()
    expect(answer).toMatchObject({ error: 'busy' })
    expect(acquisitions).toBe(9)
  })
})

describe('a document event between acquisition and the first step', () => {
  it('a get_text { reveal: true } never reads when the event lands in the microtask after it was made', async () => {
    const v = fakeViewer()
    const tools = createDocumentTools(v.asRef())
    await tools.run('get_outline', {})
    const reading = tools.run('get_text', { page: 1, reveal: true })
    queueMicrotask(() => v.emit({ type: 'document', source: 'user' }))
    expect(await reading).toMatchObject({ error: 'document-changed' })
    expect(v.calls.text).toEqual([])
  })

  it("the first call of a tools object binds when its controller is acquired, so an event before that is not this call's", async () => {
    const v = fakeViewer({ text: async () => ({ text: 'hello' }) })
    const tools = createDocumentTools(v.asRef())
    const reading = tools.run('get_text', { page: 1 })
    v.emit({ type: 'document', source: 'user' })
    expect(await reading).toEqual({ page: 1, text: 'hello', truncated: false })
  })
})

describe('one document listener per tools object, with a generation read at submit', () => {
  it('a swap in the microtask after submit, with the controller already acquired, answers document-changed and does not move the new document', async () => {
    const a = fakeViewer()
    const b = fakeViewer()
    const tools = createDocumentTools(a.asRef())
    await tools.run('get_outline', {})
    const moving = tools.run('go_to', { page: 2 })
    queueMicrotask(() => a.swapTo(b))
    expect(await moving).toMatchObject({ error: 'document-changed' })
    expect(b.calls.goTo).toEqual([])
    expect(a.calls.goTo).toEqual([])
  })

  it('a swap while the queue holds three calls answers document-changed to all three', async () => {
    const gate = deferred<void>()
    const a = slowDeck(gate.promise)
    const b = fakeViewer()
    const tools = createDocumentTools(a.asRef())
    const calls = [tools.run('go_to', { slide: 1 }), tools.run('go_to', { slide: 2 }), tools.run('get_text', { slide: 1, reveal: true })]
    await settle()
    a.swapTo(b)
    gate.resolve()
    for (const answer of await Promise.all(calls)) expect(answer).toMatchObject({ error: 'document-changed' })
    expect(b.calls.goTo).toEqual([])
    expect(b.calls.text).toEqual([])
  })

  it('after a swap, a new call works on the new document', async () => {
    const a = fakeViewer()
    const b = fakeViewer({ text: async () => ({ text: 'from B' }) })
    const tools = createDocumentTools(a.asRef())
    await tools.run('get_outline', {})
    a.swapTo(b)
    expect(await tools.run('get_text', { page: 1 })).toEqual({ page: 1, text: 'from B', truncated: false })
    expect(await tools.run('go_to', { page: 1 })).toMatchObject({ kind: 'document' })
    expect(b.calls.goTo).toHaveLength(1)
  })

  it('keeps at most the current controller subscribed when the controller object changes again and again', async () => {
    const viewers = [fakeViewer(), fakeViewer(), fakeViewer(), fakeViewer()]
    const tools = createDocumentTools(viewers[0].asRef())
    await tools.run('get_outline', {})
    for (let i = 1; i < viewers.length; i += 1) {
      viewers[0].swapTo(viewers[i])
      await tools.run('get_outline', {})
    }
    await settle()
    expect(viewers.map((v) => v.listening())).toEqual([0, 0, 0, 1])
  })
})

describe('a viewerRef whose current getter throws', () => {
  function flakyRef(handle: unknown) {
    let throwing = true
    const ref = {
      get current() {
        if (throwing) throw new Error('ref broke')
        return handle as never
      },
    }
    return { ref, recover: () => { throwing = false } }
  }

  it('frees the queue slot: after the getter recovers the next view-moving call runs', async () => {
    const v = fakeViewer()
    const { ref, recover } = flakyRef(v.ref.current)
    const tools = createDocumentTools(ref)
    expect(await tools.run('go_to', { page: 1 })).toMatchObject({ error: 'viewer-error' })
    recover()
    expect(await tools.run('go_to', { page: 1 })).toMatchObject({ kind: 'document' })
  })

  it('nine throwing calls in a row do not make the tenth busy', async () => {
    const v = fakeViewer()
    const { ref, recover } = flakyRef(v.ref.current)
    const tools = createDocumentTools(ref)
    const failed = await Promise.all(Array.from({ length: 9 }, () => tools.run('go_to', { page: 1 })))
    for (const answer of failed) expect(answer).toMatchObject({ error: 'viewer-error' })
    recover()
    expect(await tools.run('go_to', { page: 1 })).toMatchObject({ kind: 'document' })
  })
})
