import { describe, expect, it, vi } from 'vitest'
import type { OfficeViewerHandle, ViewerController } from 'officeview'
import { createAssistantSession, describeStep, FAILED_NOTICE, type Agent, type AgentTurn, type AssistantSession, type SessionMessage } from '../../src/ui/index'
import type { DocumentTools } from '../../src/types'
import { fakeViewer, type FakeViewer } from '../fake'
import { deckViewer, deferred, flush, manualClock, runningShow } from './helpers'

type Assistant = Extract<SessionMessage, { role: 'assistant' }>

function lastAssistant(session: AssistantSession): Assistant {
  const found = [...session.messages()].reverse().find((m): m is Assistant => m.role === 'assistant')
  if (!found) throw new Error('no assistant message')
  return found
}

function setup(v: FakeViewer, agent: Agent, extra: Partial<Parameters<typeof createAssistantSession>[0]> = {}) {
  const clock = manualClock()
  const session = createAssistantSession({ viewer: v.asRef(), agent, now: clock.now, setTimer: clock.setTimer, clearTimer: clock.clearTimer, ...extra })
  return { session, clock }
}

function recordPencil(session: AssistantSession): string[] {
  const seen: string[] = []
  session.subscribe(() => {
    const state = session.pencil()
    if (seen[seen.length - 1] !== state) seen.push(state)
  })
  return seen
}

const matched = () => fakeViewer({ search: async (query) => ({ query, total: 1, matches: [{ index: 0, page: 1 }] }) })

describe('turns', () => {
  it('runs the agent once with the message, the earlier history and the tools', async () => {
    const turns: AgentTurn[] = []
    const { session } = setup(fakeViewer(), async (turn) => {
      turns.push(turn)
      return 'hi'
    })
    session.send('hello')
    await flush()
    expect(turns).toHaveLength(1)
    expect(turns[0].message).toBe('hello')
    expect(turns[0].history).toEqual([])
    expect(turns[0].tools.definitions.map((d) => d.name)).toContain('get_text')
    expect(turns[0].signal.aborted).toBe(false)
    expect(session.messages()[0]).toEqual({ role: 'user', text: 'hello' })
  })

  it('appends streamed chunks in order', async () => {
    const gates = [deferred<void>(), deferred<void>()]
    const { session } = setup(fakeViewer(), async function* () {
      yield 'Hel'
      await gates[0].promise
      yield 'lo'
      await gates[1].promise
      yield ' there'
    })
    session.send('x')
    await flush()
    expect(lastAssistant(session).text).toBe('Hel')
    expect(lastAssistant(session).status).toBe('running')
    expect(session.running()).toBe(true)
    gates[0].resolve()
    await flush()
    expect(lastAssistant(session).text).toBe('Hello')
    gates[1].resolve()
    await flush()
    expect(lastAssistant(session)).toMatchObject({ text: 'Hello there', status: 'done' })
    expect(session.running()).toBe(false)
  })

  it('shows a Promise<string> reply whole', async () => {
    const reply = deferred<string>()
    const { session } = setup(fakeViewer(), () => reply.promise)
    session.send('x')
    await flush()
    expect(lastAssistant(session).text).toBe('')
    reply.resolve('All of it at once.')
    await flush()
    expect(lastAssistant(session)).toMatchObject({ text: 'All of it at once.', status: 'done' })
  })

  it('ignores send while a turn runs and when the text is blank', async () => {
    const reply = deferred<string>()
    const agent = vi.fn(() => reply.promise)
    const { session } = setup(fakeViewer(), agent)
    session.send('   ')
    expect(agent).not.toHaveBeenCalled()
    expect(session.messages()).toHaveLength(0)
    session.send('one')
    session.send('two')
    await flush()
    expect(agent).toHaveBeenCalledTimes(1)
    expect(session.messages().filter((m) => m.role === 'user')).toHaveLength(1)
  })

  it('adds a step for a tool call: running while pending, done with the result after, in call order', async () => {
    const outline = deferred<void>()
    const v = fakeViewer({
      outline: async () => {
        await outline.promise
        return { kind: 'document', count: 3, copyAllowed: true }
      },
      text: async () => ({ text: 'body' }),
    })
    const results: unknown[] = []
    const { session } = setup(v, async ({ tools }) => {
      const first = tools.run('get_outline', {})
      const second = tools.run('get_text', { page: 2 })
      results.push(await second, await first)
      return ''
    })
    session.send('x')
    await flush()
    let steps = lastAssistant(session).parts.filter((p) => p.type === 'step')
    expect(steps.map((p) => p.type === 'step' && [p.step.tool, p.phase])).toEqual([
      ['get_outline', 'running'],
      ['get_text', 'done'],
    ])
    outline.resolve()
    await flush()
    steps = lastAssistant(session).parts.filter((p) => p.type === 'step')
    expect(steps.map((p) => p.type === 'step' && p.phase)).toEqual(['done', 'done'])
    expect(lastAssistant(session).steps).toEqual([
      { tool: 'get_outline', input: {}, result: { kind: 'document', count: 3, copy_allowed: true, truncated: false } },
      { tool: 'get_text', input: { page: 2 }, result: { page: 2, text: 'body', truncated: false } },
    ])
  })

  it("gives turn 2 a history of turn 1's user and assistant messages, with its steps, in the ruled shape", async () => {
    const histories: unknown[] = []
    let turn = 0
    const { session } = setup(fakeViewer(), async function* ({ tools, history }) {
      histories.push(history)
      turn += 1
      if (turn === 1) {
        yield 'Read it. '
        await tools.run('get_outline', {})
        yield 'Done.'
      } else {
        yield 'ok'
      }
    })
    session.send('one')
    await flush()
    session.send('two')
    await flush()
    expect(histories[1]).toStrictEqual([
      { role: 'user', text: 'one' },
      {
        role: 'assistant',
        text: 'Read it. Done.',
        steps: [{ tool: 'get_outline', input: {}, result: { kind: 'document', count: 1, copy_allowed: true, truncated: false } }],
        status: 'done',
      },
    ])
  })
})

describe('order', () => {
  it('renders text, step, text as three parts in that order and joins the text for history', async () => {
    const histories: unknown[] = []
    const { session } = setup(fakeViewer(), async function* ({ tools, history }) {
      histories.push(history)
      yield 'Looking. '
      await tools.run('get_outline', {})
      yield 'Found it.'
    })
    session.send('one')
    await flush()
    expect(lastAssistant(session).parts.map((p) => p.type)).toEqual(['text', 'step', 'text'])
    expect(lastAssistant(session).parts[0]).toEqual({ type: 'text', text: 'Looking. ' })
    expect(lastAssistant(session).parts[2]).toEqual({ type: 'text', text: 'Found it.' })
    session.send('two')
    await flush()
    expect(histories[1]).toMatchObject([{}, { text: 'Looking. Found it.' }])
  })
})

describe('stop', () => {
  it('aborts the signal and ends the turn stopped with the text so far; later output and tool calls are ignored', async () => {
    const gate = deferred<void>()
    let turn: AgentTurn | undefined
    let late: unknown
    const { session } = setup(fakeViewer(), async function* (t) {
      turn = t
      yield 'So far'
      await gate.promise
      yield ' and more'
      late = await t.tools.run('get_outline', {})
    })
    session.send('x')
    await flush()
    session.stop()
    expect(turn?.signal.aborted).toBe(true)
    expect(lastAssistant(session)).toMatchObject({ text: 'So far', status: 'stopped' })
    expect(session.running()).toBe(false)
    gate.resolve()
    await flush()
    expect(lastAssistant(session).text).toBe('So far')
    const after = await turn?.tools.run('get_outline', {})
    expect(after).toMatchObject({ error: 'stopped' })
    expect(late === undefined || (late as { error: string }).error === 'stopped').toBe(true)
    expect(lastAssistant(session).steps).toEqual([])
  })

  it("calls return() on the reply iterator", async () => {
    const returned = vi.fn()
    const never = new Promise<IteratorResult<string>>(() => undefined)
    let first = true
    const iterable: AsyncIterable<string> = {
      [Symbol.asyncIterator]: () => ({
        next: () => {
          if (!first) return never
          first = false
          return Promise.resolve({ value: 'a', done: false })
        },
        return: (value?: unknown) => {
          returned()
          return Promise.resolve({ value: value as string, done: true as const })
        },
      }),
    }
    const { session } = setup(fakeViewer(), () => iterable)
    session.send('x')
    await flush()
    session.stop()
    expect(returned).toHaveBeenCalledTimes(1)
  })

  it('a go_to queued behind a slow call answers disposed, and goTo is never called', async () => {
    const slow = deferred<void>()
    const v = fakeViewer({
      search: async (query) => {
        await slow.promise
        return { query, total: 0, matches: [] }
      },
    })
    let queued: Promise<unknown> | undefined
    const { session } = setup(v, async ({ tools }) => {
      void tools.run('search', { query: 'slow' })
      queued = tools.run('go_to', { page: 1 })
      await new Promise(() => undefined)
      return ''
    })
    session.send('x')
    await flush()
    expect(v.calls.search).toHaveLength(1)
    session.stop()
    expect(await queued).toMatchObject({ error: 'disposed' })
    slow.resolve()
    await flush()
    expect(v.calls.goTo).toHaveLength(0)
  })

  it('Stop during a start prompt clears the prompt and resolves the hook', async () => {
    const v = deckViewer()
    let started: Promise<unknown> | undefined
    const { session } = setup(v, async ({ tools }) => {
      started = tools.run('slideshow', { action: 'start' })
      await started
      return ''
    })
    session.send('x')
    await flush()
    expect(session.slideshowPrompt()).not.toBeNull()
    session.stop()
    expect(session.slideshowPrompt()).toBeNull()
    await expect(started).resolves.toMatchObject({ error: expect.any(String) })
  })

  it('a late tools.run from turn 1 during turn 2 answers stopped and adds no step to either turn', async () => {
    let first: DocumentTools | undefined
    const gate = deferred<void>()
    let late: unknown
    const { session } = setup(fakeViewer(), async ({ tools }) => {
      if (!first) {
        first = tools
        return 'one'
      }
      late = await first.run('get_outline', {})
      await gate.promise
      return 'two'
    })
    session.send('a')
    await flush()
    session.send('b')
    await flush()
    expect(late).toMatchObject({ error: 'stopped' })
    gate.resolve()
    await flush()
    const assistants = session.messages().filter((m): m is Assistant => m.role === 'assistant')
    expect(assistants.map((m) => m.steps.length)).toEqual([0, 0])
  })

  it('gives the next turn a fresh tools object after Stop', async () => {
    let turn = 0
    let result: unknown
    const { session } = setup(fakeViewer(), async ({ tools }) => {
      turn += 1
      if (turn === 1) await new Promise(() => undefined)
      result = await tools.run('get_outline', {})
      return ''
    })
    session.send('a')
    await flush()
    session.stop()
    session.send('b')
    await flush()
    expect(result).toMatchObject({ kind: 'document' })
  })
})

describe('errors', () => {
  const SECRET = 'provider-key sk-secret-123 failed'

  it.each([
    ['throws synchronously', (() => { throw new Error(SECRET) }) as Agent],
    ['rejects', (async () => { throw new Error(SECRET) }) as Agent],
    ['throws mid-stream', async function* () { yield 'part'; throw new Error(SECRET) } as Agent],
  ])('an agent that %s ends the turn failed with the generic notice, and onError gets the error', async (_name, agent) => {
    const onError = vi.fn()
    const { session } = setup(fakeViewer(), agent, { onError })
    session.send('x')
    await flush()
    expect(lastAssistant(session)).toMatchObject({ status: 'failed', notice: FAILED_NOTICE })
    expect(FAILED_NOTICE).toBe('The assistant ran into a problem.')
    expect(onError).toHaveBeenCalledTimes(1)
    expect((onError.mock.calls[0][0] as Error).message).toBe(SECRET)
    expect(JSON.stringify(session.messages())).not.toContain('sk-secret')
    expect(session.running()).toBe(false)
  })

  it('an agent that returns no text ends the turn done, showing only its steps', async () => {
    const { session } = setup(fakeViewer(), async ({ tools }) => {
      await tools.run('get_outline', {})
      return ''
    })
    session.send('x')
    await flush()
    expect(lastAssistant(session)).toMatchObject({ status: 'done', text: '' })
    expect(lastAssistant(session).parts.map((p) => p.type)).toEqual(['step'])
  })
})

describe('pencil', () => {
  it('thinking → working → pointing → thinking → done → idle for a turn with one search', async () => {
    const gate = deferred<void>()
    const { session, clock } = setup(matched(), async ({ tools }) => {
      await tools.run('search', { query: 'Q3' })
      await gate.promise
      return 'Found it.'
    })
    expect(session.pencil()).toBe('idle')
    const seen = recordPencil(session)
    session.send('x')
    await flush()
    expect(session.pencil()).toBe('pointing')
    clock.advance(1499)
    expect(session.pencil()).toBe('pointing')
    clock.advance(1)
    expect(session.pencil()).toBe('thinking')
    gate.resolve()
    await flush()
    expect(session.pencil()).toBe('done')
    clock.advance(1999)
    expect(session.pencil()).toBe('done')
    clock.advance(1)
    expect(seen).toEqual(['thinking', 'working', 'pointing', 'thinking', 'done', 'idle'])
  })

  it('a failed step → unsure, then idle after 3 s', async () => {
    const v = fakeViewer({ text: async () => ({ error: 'no-such-page', message: 'page 8 does not exist' }) })
    const { session, clock } = setup(v, async ({ tools }) => {
      await tools.run('get_text', { page: 9 })
      return ''
    })
    session.send('x')
    await flush()
    expect(session.pencil()).toBe('unsure')
    clock.advance(2999)
    expect(session.pencil()).toBe('unsure')
    clock.advance(1)
    expect(session.pencil()).toBe('idle')
  })

  it('a failed step mid-turn shows unsure, returns to thinking while the turn runs, and the turn ends unsure', async () => {
    const gate = deferred<void>()
    const v = fakeViewer({ text: async () => ({ error: 'no-such-page', message: 'no' }) })
    const { session, clock } = setup(v, async ({ tools }) => {
      await tools.run('get_text', { page: 9 })
      await gate.promise
      return 'ok'
    })
    session.send('x')
    await flush()
    expect(session.pencil()).toBe('unsure')
    clock.advance(3000)
    expect(session.pencil()).toBe('thinking')
    gate.resolve()
    await flush()
    expect(session.pencil()).toBe('unsure')
  })

  it('a failed turn → unsure', async () => {
    const { session } = setup(fakeViewer(), async () => {
      throw new Error('x')
    })
    session.send('x')
    await flush()
    expect(session.pencil()).toBe('unsure')
  })

  it('setTyping(true) while idle → listening, and back to idle', () => {
    const { session } = setup(fakeViewer(), async () => '')
    session.setTyping(true)
    expect(session.pencil()).toBe('listening')
    session.setTyping(false)
    expect(session.pencil()).toBe('idle')
  })
})

describe('slideshow', () => {
  it('the agent asking to start sets the prompt with the 1-based slide, and the pencil points', async () => {
    const v = deckViewer()
    const { session } = setup(v, async ({ tools }) => {
      await tools.run('slideshow', { action: 'start', slide: 3 })
      return ''
    })
    session.send('x')
    await flush()
    expect(session.slideshowPrompt()).toMatchObject({ slide: 3 })
    expect(session.pencil()).toBe('pointing')
  })

  it('start() calls present({ from: presentFrom(page) }) synchronously, and the tool answers the show', async () => {
    const v = deckViewer({ presentFrom: (page) => page - 1 })
    let answer: unknown
    const { session } = setup(v, async ({ tools }) => {
      answer = await tools.run('slideshow', { action: 'start', slide: 3 })
      return ''
    })
    session.send('x')
    await flush()
    expect(v.presentFromCalls).toEqual([2])
    session.slideshowPrompt()?.start()
    expect(v.presents).toEqual([{ opts: { from: 1 } }])
    expect(session.slideshowPrompt()).toBeNull()
    v.show.current = runningShow(2)
    v.present.resolve({})
    await flush()
    expect(answer).toEqual({ slide: 3, presenting: true })
  })

  it('a controller without presentFrom gets from unchanged', async () => {
    const v = deckViewer({ presentFrom: null })
    const { session } = setup(v, async ({ tools }) => {
      await tools.run('slideshow', { action: 'start', slide: 4 })
      return ''
    })
    session.send('x')
    await flush()
    session.slideshowPrompt()?.start()
    expect(v.presents).toEqual([{ opts: { from: 3 } }])
  })

  it('start without a slide shows slide 1 and presents from the beginning', async () => {
    const v = deckViewer()
    const { session } = setup(v, async ({ tools }) => {
      await tools.run('slideshow', { action: 'start' })
      return ''
    })
    session.send('x')
    await flush()
    expect(session.slideshowPrompt()).toMatchObject({ slide: 1 })
    session.slideshowPrompt()?.start()
    expect(v.presents).toEqual([{ opts: {} }])
    expect(v.presentFromCalls).toEqual([])
  })

  it('presentFrom answering an error ends the start with no-such-page and no prompt', async () => {
    const v = deckViewer({ presentFrom: () => ({ error: 'no-such-page', message: 'hidden' }) })
    let answer: unknown
    const { session } = setup(v, async ({ tools }) => {
      answer = await tools.run('slideshow', { action: 'start', slide: 2 })
      return ''
    })
    session.send('x')
    await flush()
    expect(session.slideshowPrompt()).toBeNull()
    expect(answer).toMatchObject({ error: 'no-such-page' })
    expect(v.presents).toEqual([])
  })

  it('present() rejecting rejects the hook with that error', async () => {
    const v = deckViewer()
    let answer: unknown
    const { session } = setup(v, async ({ tools }) => {
      answer = await tools.run('slideshow', { action: 'start', slide: 2 })
      return ''
    })
    session.send('x')
    await flush()
    session.slideshowPrompt()?.start()
    v.present.reject(Object.assign(new Error('already'), { code: 'already-presenting' }))
    await flush()
    expect(answer).toMatchObject({ error: 'already-presenting' })
  })

  it("dismiss() resolves the hook 'dismissed'", async () => {
    const v = deckViewer()
    let answer: unknown
    const { session } = setup(v, async ({ tools }) => {
      answer = await tools.run('slideshow', { action: 'start', slide: 2 })
      return ''
    })
    session.send('x')
    await flush()
    session.slideshowPrompt()?.dismiss()
    expect(session.slideshowPrompt()).toBeNull()
    await flush()
    expect(answer).toMatchObject({ error: 'needs-user', message: expect.stringContaining('did not start') })
    expect(v.presents).toEqual([])
  })

  it("the prompt clears when the hook's signal aborts", async () => {
    const v = deckViewer()
    let answer: unknown
    const { session } = setup(
      v,
      async ({ tools }) => {
        answer = await tools.run('slideshow', { action: 'start', slide: 2 })
        return ''
      },
      { limits: { slideshowStartMs: 20 } },
    )
    session.send('x')
    await flush()
    expect(session.slideshowPrompt()).not.toBeNull()
    await new Promise((resolve) => setTimeout(resolve, 40))
    await flush()
    expect(answer).toMatchObject({ error: 'needs-user' })
    expect(session.slideshowPrompt()).toBeNull()
  })

  it('a stale prompt does not present', async () => {
    const v = deckViewer()
    const { session } = setup(v, async ({ tools }) => {
      await tools.run('slideshow', { action: 'start', slide: 2 })
      return ''
    })
    session.send('x')
    await flush()
    const prompt = session.slideshowPrompt()
    session.stop()
    prompt?.start()
    expect(v.presents).toEqual([])
  })
})

describe('document swap', () => {
  it('a document event between turns adds one document-changed message, which the next history carries', async () => {
    const v = fakeViewer()
    const histories: unknown[] = []
    const { session } = setup(v, async ({ history }) => {
      histories.push(history)
      return 'ok'
    })
    session.send('one')
    await flush()
    v.emit({ type: 'document', source: 'user' })
    await flush()
    expect(session.messages().filter((m) => m.role === 'event')).toEqual([{ role: 'event', event: 'document-changed' }])
    session.send('two')
    await flush()
    expect(histories[1]).toEqual([
      { role: 'user', text: 'one' },
      { role: 'assistant', text: 'ok', steps: [], status: 'done' },
      { role: 'event', event: 'document-changed' },
    ])
  })

  it('a hand-off to another controller, followed by a tool call, adds exactly one marker', async () => {
    const a = fakeViewer()
    const b = fakeViewer()
    const { session } = setup(a, async ({ tools }) => {
      await tools.run('get_outline', {})
      return 'ok'
    })
    session.send('one')
    await flush()
    a.swapTo(b)
    await flush()
    session.send('two')
    await flush()
    expect(session.messages().map((m) => m.role)).toEqual(['user', 'assistant', 'event', 'user', 'assistant'])
    b.emit({ type: 'document', source: 'user' })
    await flush()
    expect(session.messages().filter((m) => m.role === 'event')).toHaveLength(2)
  })

  it('a swap during a turn adds the marker and the turn continues', async () => {
    const v = fakeViewer()
    const gate = deferred<void>()
    const { session } = setup(v, async function* () {
      yield 'before '
      await gate.promise
      yield 'after'
    })
    session.send('one')
    await flush()
    v.emit({ type: 'document', source: 'user' })
    await flush()
    gate.resolve()
    await flush()
    expect(session.messages().map((m) => m.role)).toEqual(['user', 'assistant', 'event'])
    expect(lastAssistant(session)).toMatchObject({ text: 'before after', status: 'done' })
  })
})

describe('document swap edges', () => {
  it('adds no marker before the first message', async () => {
    const v = fakeViewer()
    const { session } = setup(v, async () => 'ok')
    await flush()
    v.emit({ type: 'document', source: 'user' })
    await flush()
    expect(session.messages()).toEqual([])
  })

  it('adds one marker when the new controller arrives only after the next send', async () => {
    const a = fakeViewer()
    const b = fakeViewer()
    const slow = deferred<ViewerController>()
    let pending = false
    const ref = { current: { controller: () => (pending ? slow.promise : Promise.resolve(a.controller)) } as unknown as OfficeViewerHandle }
    const clock = manualClock()
    const session = createAssistantSession({ viewer: ref, agent: async () => 'ok', now: clock.now, setTimer: clock.setTimer, clearTimer: clock.clearTimer })
    session.send('one')
    await flush()
    pending = true
    a.emit({ type: 'document', source: 'user' })
    await flush()
    session.send('two')
    await flush()
    slow.resolve(b.controller)
    await flush()
    expect(session.messages().map((m) => m.role)).toEqual(['user', 'assistant', 'event', 'user', 'assistant'])
  })
})

describe('a turn that ends with calls still running', () => {
  it('disposes the tools, so a queued go_to never moves the view, and the next turn gets new tools', async () => {
    const slow = deferred<void>()
    const v = fakeViewer({
      search: async (query) => {
        await slow.promise
        return { query, total: 0, matches: [] }
      },
    })
    let queued: Promise<unknown> | undefined
    let turn = 0
    let later: unknown
    const { session } = setup(v, async ({ tools }) => {
      turn += 1
      if (turn === 2) {
        later = await tools.run('get_outline', {})
        return 'two'
      }
      void tools.run('search', { query: 'slow' })
      queued = tools.run('go_to', { page: 1 })
      return 'one'
    })
    session.send('x')
    await flush()
    expect(lastAssistant(session).status).toBe('done')
    expect(await queued).toMatchObject({ error: 'disposed' })
    slow.resolve()
    await flush()
    expect(v.calls.goTo).toHaveLength(0)
    session.send('y')
    await flush()
    expect(later).toMatchObject({ kind: 'document' })
  })
})

describe('lifetime', () => {
  it('dispose() disposes the tools, stops a running turn and clears timers', async () => {
    const v = matched()
    let turn: AgentTurn | undefined
    const { session, clock } = setup(v, async (t) => {
      turn = t
      await t.tools.run('search', { query: 'Q3' })
      await new Promise(() => undefined)
      return ''
    })
    session.send('x')
    await flush()
    expect(session.pencil()).toBe('pointing')
    expect(clock.pending()).toBeGreaterThan(0)
    expect(v.listening()).toBeGreaterThan(0)
    session.dispose()
    expect(turn?.signal.aborted).toBe(true)
    expect(lastAssistant(session).status).toBe('stopped')
    expect(clock.pending()).toBe(0)
    expect(v.listening()).toBe(0)
    session.send('again')
    expect(session.running()).toBe(false)
  })

  it('snapshots keep their identity until something changes', async () => {
    const reply = deferred<string>()
    const { session } = setup(fakeViewer(), () => reply.promise)
    expect(session.messages()).toBe(session.messages())
    expect(session.slideshowPrompt()).toBe(session.slideshowPrompt())
    session.send('x')
    const before = session.messages()
    expect(session.messages()).toBe(before)
    reply.resolve('done')
    await flush()
    const after = session.messages()
    expect(after).not.toBe(before)
    expect(session.messages()).toBe(after)
    expect(after[0]).toBe(before[0])
  })

  it('notifies subscribers and stops after unsubscribe', async () => {
    const { session } = setup(fakeViewer(), async () => 'ok')
    const listener = vi.fn()
    const off = session.subscribe(listener)
    session.send('x')
    await flush()
    expect(listener).toHaveBeenCalled()
    off()
    listener.mockClear()
    session.setTyping(true)
    expect(listener).not.toHaveBeenCalled()
  })
})

describe('re-entry while a turn ends', () => {
  it('a send from the abort listener during Stop starts a turn with fresh tools and a thinking pencil', async () => {
    let n = 0
    const results: unknown[] = []
    const gate = deferred<void>()
    let session!: AssistantSession
    ;({ session } = setup(fakeViewer(), async ({ tools, signal }) => {
      n += 1
      if (n === 1) {
        signal.addEventListener('abort', () => session.send('again'))
        await tools.run('get_outline', {})
        await new Promise(() => undefined)
      }
      await gate.promise
      results.push(await tools.run('get_outline', {}))
      return 'two'
    }))
    session.send('one')
    await flush()
    session.stop()
    expect(session.running()).toBe(true)
    expect(session.pencil()).toBe('thinking')
    gate.resolve()
    await flush()
    expect(results).toEqual([{ kind: 'document', count: 1, copy_allowed: true, truncated: false }])
    expect(lastAssistant(session)).toMatchObject({ status: 'done', text: 'two' })
  })

  it('a subscriber that sends when running() turns false, while a prompt is up, gets a thinking pencil for the new turn', async () => {
    const v = deckViewer()
    const promptUp = deferred<void>()
    const gate = deferred<void>()
    let n = 0
    const { session } = setup(v, async ({ tools }) => {
      n += 1
      if (n === 2) {
        await gate.promise
        return 'two'
      }
      void tools.run('slideshow', { action: 'start' })
      await promptUp.promise
      return 'one'
    })
    let sent = false
    session.subscribe(() => {
      if (!sent && n === 1 && !session.running()) {
        sent = true
        session.send('second')
      }
    })
    session.send('first')
    await flush()
    expect(session.slideshowPrompt()).not.toBeNull()
    promptUp.resolve()
    await flush()
    expect(sent).toBe(true)
    expect(session.running()).toBe(true)
    expect(session.pencil()).toBe('thinking')
    gate.resolve()
    await flush()
    expect(session.pencil()).toBe('done')
  })
})

describe('a hand-off with no document event', () => {
  it('puts the marker before the new turn and into its history', async () => {
    const a = fakeViewer()
    const b = fakeViewer()
    const histories: unknown[] = []
    const { session } = setup(a, async ({ history }) => {
      histories.push(history)
      return 'ok'
    })
    session.send('one')
    await flush()
    a.ref.current = b.ref.current
    session.send('two')
    await flush()
    expect(session.messages().map((m) => m.role)).toEqual(['user', 'assistant', 'event', 'user', 'assistant'])
    expect(histories[1]).toEqual([
      { role: 'user', text: 'one' },
      { role: 'assistant', text: 'ok', steps: [], status: 'done' },
      { role: 'event', event: 'document-changed' },
    ])
  })
})

describe('a prompt never flashes up after the turn is gone', () => {
  for (const how of ['stop', 'dispose'] as const) {
    it(`a controller() that resolves in the same tick as ${how}() shows no prompt and settles the hook`, async () => {
      const v = deckViewer()
      const handle = v.ref.current as unknown as { controller: () => Promise<ViewerController> }
      const original = handle.controller
      const slow = deferred<ViewerController>()
      let asked = 0
      handle.controller = () => {
        asked += 1
        return asked >= 4 ? slow.promise : original()
      }
      let answer: unknown
      const { session } = setup(v, async ({ tools }) => {
        answer = await tools.run('slideshow', { action: 'start' })
        return ''
      })
      const prompts: boolean[] = []
      session.subscribe(() => prompts.push(session.slideshowPrompt() !== null))
      session.send('x')
      await flush()
      expect(asked).toBe(4)
      session[how]()
      slow.resolve(v.controller)
      await flush()
      expect(prompts).not.toContain(true)
      expect(session.slideshowPrompt()).toBeNull()
      expect(answer).toMatchObject({ error: expect.any(String) })
      expect(v.presents).toEqual([])
    })
  }
})

describe('"Not now"', () => {
  it('reads as the person choosing, and does not make the pencil unsure', async () => {
    const v = deckViewer()
    const { session, clock } = setup(v, async ({ tools }) => {
      await tools.run('slideshow', { action: 'start', slide: 2 })
      return 'ok'
    })
    session.send('x')
    await flush()
    session.slideshowPrompt()?.dismiss()
    await flush()
    const part = lastAssistant(session).parts.find((p) => p.type === 'step')
    expect(part && part.type === 'step' && describeStep(part.step, part.phase)).toBe('You chose not to start the slideshow')
    expect(lastAssistant(session).steps[0].result).toMatchObject({ error: 'needs-user' })
    expect(session.pencil()).toBe('done')
    clock.advance(2000)
    expect(session.pencil()).toBe('idle')
  })

  it('a needs-user that is not the person choosing still reads as a failure', async () => {
    const v = deckViewer()
    const { session } = setup(
      v,
      async ({ tools }) => {
        await tools.run('slideshow', { action: 'start', slide: 2 })
        return 'ok'
      },
      { limits: { slideshowStartMs: 20 } },
    )
    session.send('x')
    await flush()
    await new Promise((resolve) => setTimeout(resolve, 40))
    await flush()
    const part = lastAssistant(session).parts.find((p) => p.type === 'step')
    expect(part && part.type === 'step' && describeStep(part.step, part.phase)).toBe("Couldn't start the slideshow: it needs you to start it")
    expect(session.pencil()).toBe('unsure')
  })
})

describe('the wait for the controller before the agent', () => {
  function slowViewer() {
    const v = fakeViewer()
    const gate = deferred<ViewerController>()
    let asked = 0
    ;(v.ref.current as unknown as { controller: () => Promise<ViewerController> }).controller = () => {
      asked += 1
      return gate.promise
    }
    return { v, gate, asked: () => asked }
  }

  it('starts the agent after 1000 ms when controller() never resolves', async () => {
    const { v } = slowViewer()
    const agent = vi.fn(async () => 'ok')
    const { session, clock } = setup(v, agent)
    session.send('hello')
    await flush()
    clock.advance(999)
    await flush()
    expect(agent).not.toHaveBeenCalled()
    clock.advance(1)
    await flush()
    expect(agent).toHaveBeenCalledTimes(1)
    expect(lastAssistant(session)).toMatchObject({ status: 'done', text: 'ok' })
  })

  it('never calls the agent when Stop comes during the wait', async () => {
    const { v } = slowViewer()
    const agent = vi.fn(async () => 'ok')
    const { session, clock } = setup(v, agent)
    session.send('hello')
    await flush()
    session.stop()
    clock.advance(1000)
    await flush()
    expect(agent).not.toHaveBeenCalled()
    expect(lastAssistant(session).status).toBe('stopped')
    expect(clock.pending()).toBe(0)
  })

  it('does not wait when there is no viewer', async () => {
    const v = fakeViewer()
    v.ref.current = null
    const agent = vi.fn(async () => 'ok')
    const { session } = setup(v, agent)
    session.send('hello')
    await flush()
    expect(agent).toHaveBeenCalledTimes(1)
  })

  it('a controller that arrives after the cap adds no marker, and the next send works', async () => {
    const { v, gate } = slowViewer()
    const agent = vi.fn(async () => 'ok')
    const { session, clock } = setup(v, agent)
    session.send('one')
    await flush()
    clock.advance(1000)
    await flush()
    gate.resolve(v.controller)
    await flush()
    session.send('two')
    await flush()
    expect(agent).toHaveBeenCalledTimes(2)
    expect(session.messages().map((m) => m.role)).toEqual(['user', 'assistant', 'user', 'assistant'])
  })

  it('does not hold a timer once the controller arrives first', async () => {
    const { session, clock } = setup(fakeViewer(), async () => 'ok')
    session.send('one')
    await flush()
    expect(clock.pending()).toBe(1)
    clock.advance(2000)
    expect(clock.pending()).toBe(0)
  })
})

describe('pointing after a slideshow step', () => {
  async function pencilAfterStep(v: ReturnType<typeof deckViewer>, act: (session: AssistantSession) => void) {
    const gate = deferred<void>()
    const { session } = setup(v, async ({ tools }) => {
      await tools.run('slideshow', { action: 'start' })
      await gate.promise
      return 'ok'
    })
    const seen = recordPencil(session)
    session.send('x')
    await flush()
    act(session)
    await flush()
    const after = seen.slice(seen.lastIndexOf('working') + 1)
    gate.resolve()
    await flush()
    return { session, after }
  }

  it('does not point after "Not now"', async () => {
    const { after } = await pencilAfterStep(deckViewer(), (session) => session.slideshowPrompt()?.dismiss())
    expect(after).toEqual(['thinking'])
  })

  it('does not point when start answers already: true', async () => {
    const v = deckViewer()
    v.show.current = runningShow(0)
    const { session, after } = await pencilAfterStep(v, () => undefined)
    expect(lastAssistant(session).steps[0].result).toMatchObject({ already: true })
    expect(after).toEqual(['thinking'])
  })

  it('points when the show starts', async () => {
    const v = deckViewer()
    const { after } = await pencilAfterStep(v, (session) => {
      session.slideshowPrompt()?.start()
      v.show.current = runningShow(0)
      v.present.resolve(undefined)
    })
    expect(after[0]).toBe('pointing')
  })
})

describe('codex fix round 1', () => {
  it('a prompt made on one viewer does not start another the ref now points at', async () => {
    const a = deckViewer()
    const b = deckViewer()
    const answers: unknown[] = []
    const { session } = setup(a, async ({ tools }) => {
      answers.push(await tools.run('slideshow', { action: 'start', slide: 2 }))
      return 'ok'
    })
    session.send('x')
    await flush()
    const prompt = session.slideshowPrompt()
    expect(prompt).not.toBeNull()
    a.ref.current = b.ref.current
    const opened = await prompt!.start()
    await flush()
    expect(opened).toBe(false)
    expect(b.presents).toEqual([])
    expect(a.presents).toEqual([])
    expect(session.slideshowPrompt()).toBeNull()
    expect(answers[0]).toMatchObject({ error: 'needs-user' })
  })

  for (const retire of ['stop', 'dispose'] as const) {
    it(`a present() still pending at ${retire} keeps the show but start() resolves false and nothing reaches the turn`, async () => {
      const v = deckViewer()
      const { session } = setup(v, async ({ tools }) => {
        await tools.run('slideshow', { action: 'start' })
        return 'ok'
      })
      session.send('x')
      await flush()
      const opening = session.slideshowPrompt()!.start()
      expect(v.presents).toHaveLength(1)
      session[retire]()
      await flush()
      const before = JSON.stringify(session.messages())
      v.show.current = runningShow(0)
      v.present.resolve(undefined)
      expect(await opening).toBe(false)
      await flush()
      expect(JSON.stringify(session.messages())).toBe(before)
      expect(lastAssistant(session).status).toBe('stopped')
    })
  }

  it('does not pull the reply iterator again after a Stop made from a subscriber', async () => {
    let pulls = 0
    const iterable: AsyncIterable<string> = {
      [Symbol.asyncIterator]: () => ({
        next: async () => {
          pulls += 1
          return pulls === 1 ? { value: 'first', done: false } : new Promise<IteratorResult<string>>(() => undefined)
        },
        return: async () => ({ value: undefined, done: true }),
      }),
    }
    const { session } = setup(fakeViewer(), () => iterable)
    session.subscribe(() => {
      if (session.running() && lastAssistant(session).text === 'first') session.stop()
    })
    session.send('x')
    await flush()
    expect(lastAssistant(session).status).toBe('stopped')
    expect(pulls).toBe(1)
  })

  it('a reacquisition stalled for over 1000 ms no longer hides a later document change', async () => {
    const a = fakeViewer()
    const stalled = new Promise<ViewerController>(() => undefined)
    let stall = false
    const ref = { current: { controller: () => (stall ? stalled : Promise.resolve(a.controller)) } as unknown as OfficeViewerHandle }
    const clock = manualClock()
    const session = createAssistantSession({ viewer: ref, agent: async () => 'ok', now: clock.now, setTimer: clock.setTimer, clearTimer: clock.clearTimer })
    session.send('one')
    await flush()
    stall = true
    a.emit({ type: 'document', source: 'user' })
    await flush()
    clock.advance(1000)
    session.send('two')
    await flush()
    clock.advance(1000)
    await flush()
    expect(session.running()).toBe(false)
    a.emit({ type: 'document', source: 'user' })
    await flush()
    expect(session.messages().map((m) => m.role)).toEqual(['user', 'assistant', 'event', 'user', 'assistant', 'event'])
  })
})

describe('codex fix round 2', () => {
  function onceStalled(a: FakeViewer) {
    let stallNext = false
    let asked = 0
    const ref = {
      current: {
        controller: () => {
          asked += 1
          if (stallNext) {
            stallNext = false
            return new Promise<ViewerController>(() => undefined)
          }
          return Promise.resolve(a.controller)
        },
      } as unknown as OfficeViewerHandle,
    }
    return { ref, stall: () => (stallNext = true), asked: () => asked }
  }

  it('a second document change during a stalled reacquisition still gets its marker after a turn', async () => {
    const a = fakeViewer()
    const { ref, stall } = onceStalled(a)
    const clock = manualClock()
    const session = createAssistantSession({ viewer: ref, agent: async () => 'ok', now: clock.now, setTimer: clock.setTimer, clearTimer: clock.clearTimer })
    session.send('one')
    await flush()
    stall()
    a.emit({ type: 'document', source: 'user' })
    await flush()
    session.send('two')
    await flush()
    expect(session.running()).toBe(false)
    a.emit({ type: 'document', source: 'user' })
    await flush()
    clock.advance(1000)
    await flush()
    expect(session.messages().map((m) => m.role)).toEqual(['user', 'assistant', 'event', 'user', 'assistant', 'event'])
  })

  it('a second change with no turn in between adds no second marker', async () => {
    const a = fakeViewer()
    const { ref, stall } = onceStalled(a)
    const clock = manualClock()
    const session = createAssistantSession({ viewer: ref, agent: async () => 'ok', now: clock.now, setTimer: clock.setTimer, clearTimer: clock.clearTimer })
    session.send('one')
    await flush()
    stall()
    a.emit({ type: 'document', source: 'user' })
    a.emit({ type: 'document', source: 'user' })
    await flush()
    clock.advance(1000)
    await flush()
    expect(session.messages().map((m) => m.role)).toEqual(['user', 'assistant', 'event'])
  })

  function stepThenStop(session: AssistantSession) {
    session.subscribe(() => {
      if (session.running() && lastAssistant(session).parts.some((p) => p.type === 'step')) session.stop()
    })
  }

  it('does not open the reply iterator for a turn stopped before the agent returned it', async () => {
    let opened = 0
    const { session } = setup(fakeViewer(), (turn) => {
      void turn.tools.run('get_outline', {})
      return {
        [Symbol.asyncIterator]: () => {
          opened += 1
          return { next: async () => ({ value: 'x', done: false }) }
        },
      }
    })
    stepThenStop(session)
    session.send('x')
    await flush()
    expect(lastAssistant(session).status).toBe('stopped')
    expect(opened).toBe(0)
  })

  it('closes an iterator whose opening stopped the turn', async () => {
    let returned = 0
    const holder: { session?: AssistantSession } = {}
    const { session } = setup(fakeViewer(), () => ({
      [Symbol.asyncIterator]: () => {
        holder.session?.stop()
        return {
          next: async () => ({ value: 'x', done: false }),
          return: async () => {
            returned += 1
            return { value: undefined, done: true }
          },
        }
      },
    }))
    holder.session = session
    session.send('x')
    await flush()
    expect(lastAssistant(session).status).toBe('stopped')
    expect(lastAssistant(session).text).toBe('')
    expect(returned).toBe(1)
  })

  it('ignores a late reply promise of a stopped turn, also when it rejects', async () => {
    const onError = vi.fn()
    const reply = deferred<string>()
    const { session } = setup(fakeViewer(), (turn) => {
      void turn.tools.run('get_outline', {})
      return reply.promise
    }, { onError })
    stepThenStop(session)
    session.send('x')
    await flush()
    reply.reject(new Error('late'))
    await flush()
    expect(lastAssistant(session).status).toBe('stopped')
    expect(onError).not.toHaveBeenCalled()
  })

  it('a dispose from a marker subscriber leaves no reacquisition or timer behind', async () => {
    const a = fakeViewer()
    const { ref, asked } = onceStalled(a)
    const clock = manualClock()
    const session = createAssistantSession({ viewer: ref, agent: async () => 'ok', now: clock.now, setTimer: clock.setTimer, clearTimer: clock.clearTimer })
    session.send('one')
    await flush()
    clock.advance(10000)
    session.subscribe(() => {
      if (session.messages().some((m) => m.role === 'event')) session.dispose()
    })
    const before = asked()
    a.emit({ type: 'document', source: 'user' })
    await flush()
    expect(session.messages().map((m) => m.role)).toEqual(['user', 'assistant', 'event'])
    expect(asked()).toBe(before)
    expect(clock.pending()).toBe(0)
  })
})

describe('codex fix round 3', () => {
  function onceStalled(a: FakeViewer) {
    let stallNext = false
    const ref = {
      current: {
        controller: () => {
          if (stallNext) {
            stallNext = false
            return new Promise<ViewerController>(() => undefined)
          }
          return Promise.resolve(a.controller)
        },
      } as unknown as OfficeViewerHandle,
    }
    return { ref, stall: () => (stallNext = true) }
  }

  it('a remembered change is placed before the next send and is in that turn\'s history', async () => {
    const a = fakeViewer()
    const { ref, stall } = onceStalled(a)
    const clock = manualClock()
    const histories: string[][] = []
    const session = createAssistantSession({
      viewer: ref,
      agent: async ({ history }) => {
        histories.push(history.map((m) => m.role))
        return 'ok'
      },
      now: clock.now,
      setTimer: clock.setTimer,
      clearTimer: clock.clearTimer,
    })
    session.send('one')
    await flush()
    stall()
    a.emit({ type: 'document', source: 'user' })
    await flush()
    session.send('two')
    await flush()
    a.emit({ type: 'document', source: 'user' })
    await flush()
    session.send('three')
    await flush()
    expect(session.messages().map((m) => m.role)).toEqual(['user', 'assistant', 'event', 'user', 'assistant', 'event', 'user', 'assistant'])
    expect(histories[2]).toEqual(['user', 'assistant', 'event', 'user', 'assistant', 'event'])
    clock.advance(1000)
    await flush()
    expect(session.messages().filter((m) => m.role === 'event')).toHaveLength(2)
  })

  it('a remembered change with no later message adds its marker once, at the end', async () => {
    const a = fakeViewer()
    const { ref, stall } = onceStalled(a)
    const clock = manualClock()
    const session = createAssistantSession({ viewer: ref, agent: async () => 'ok', now: clock.now, setTimer: clock.setTimer, clearTimer: clock.clearTimer })
    session.send('one')
    await flush()
    stall()
    a.emit({ type: 'document', source: 'user' })
    await flush()
    session.send('two')
    await flush()
    a.emit({ type: 'document', source: 'user' })
    a.emit({ type: 'document', source: 'user' })
    await flush()
    clock.advance(1000)
    await flush()
    clock.advance(1000)
    await flush()
    expect(session.messages().map((m) => m.role)).toEqual(['user', 'assistant', 'event', 'user', 'assistant', 'event'])
  })

  it('does not call the iterator factory when reading it stops the turn', async () => {
    let opened = 0
    const holder: { session?: AssistantSession } = {}
    const reply = {
      get [Symbol.asyncIterator]() {
        holder.session?.stop()
        return () => {
          opened += 1
          return { next: async () => ({ value: 'x', done: false }) }
        }
      },
    }
    const { session } = setup(fakeViewer(), () => reply as unknown as AsyncIterable<string>)
    holder.session = session
    session.send('x')
    await flush()
    expect(lastAssistant(session).status).toBe('stopped')
    expect(opened).toBe(0)
  })
})

describe('codex fix round 4', () => {
  function scripted(a: FakeViewer) {
    const queue: Array<Promise<ViewerController>> = []
    const ref = {
      current: { controller: () => queue.shift() ?? Promise.resolve(a.controller) } as unknown as OfficeViewerHandle,
    }
    return { ref, next: (answer: Promise<ViewerController>) => queue.push(answer) }
  }
  const never = () => new Promise<ViewerController>(() => undefined)

  it('a dispose from the subscriber that sees the remembered marker stops send() from starting a turn', async () => {
    const a = fakeViewer()
    const { ref, next } = scripted(a)
    const clock = manualClock()
    const agent = vi.fn(async () => 'ok')
    const session = createAssistantSession({ viewer: ref, agent, now: clock.now, setTimer: clock.setTimer, clearTimer: clock.clearTimer })
    session.send('one')
    await flush()
    next(never())
    a.emit({ type: 'document', source: 'user' })
    await flush()
    session.send('two')
    await flush()
    a.emit({ type: 'document', source: 'user' })
    await flush()
    session.subscribe(() => {
      if (session.messages().filter((m) => m.role === 'event').length === 2) session.dispose()
    })
    session.send('three')
    await flush()
    expect(agent).toHaveBeenCalledTimes(2)
    expect(session.running()).toBe(false)
    expect(session.messages().map((m) => m.role)).toEqual(['user', 'assistant', 'event', 'user', 'assistant', 'event'])
  })

  it('a redundant remembered change does not crowd out a later one', async () => {
    const a = fakeViewer()
    const { ref, next } = scripted(a)
    const clock = manualClock()
    const session = createAssistantSession({ viewer: ref, agent: async () => 'ok', now: clock.now, setTimer: clock.setTimer, clearTimer: clock.clearTimer })
    session.send('one')
    await flush()
    next(never())
    a.emit({ type: 'document', source: 'user' })
    await flush()
    const pending = deferred<ViewerController>()
    next(pending.promise)
    session.send('two')
    await flush()
    a.emit({ type: 'document', source: 'user' })
    await flush()
    pending.resolve(a.controller)
    await flush()
    expect(session.running()).toBe(false)
    a.emit({ type: 'document', source: 'user' })
    await flush()
    clock.advance(1000)
    await flush()
    expect(session.messages().map((m) => m.role)).toEqual(['user', 'assistant', 'event', 'user', 'assistant', 'event'])
  })

  it('a Stop from the step subscriber keeps the tool from running', async () => {
    const v = fakeViewer()
    const { session } = setup(v, async ({ tools }) => {
      await tools.run('get_outline', {})
      return 'ok'
    })
    session.subscribe(() => {
      if (session.running() && lastAssistant(session).parts.some((p) => p.type === 'step')) session.stop()
    })
    session.send('x')
    await flush()
    expect(lastAssistant(session).status).toBe('stopped')
    expect(v.calls.outline).toEqual([])
  })

  it('handles the rejection of a reply promise abandoned while its iterator getter stops the turn', async () => {
    const unhandled = vi.fn()
    process.on('unhandledRejection', unhandled)
    try {
      const holder: { session?: AssistantSession } = {}
      const late = deferred<string>()
      Object.defineProperty(late.promise, Symbol.asyncIterator, {
        get() {
          holder.session?.stop()
          return undefined
        },
      })
      const { session } = setup(fakeViewer(), () => late.promise)
      holder.session = session
      session.send('x')
      await flush()
      late.reject(new Error('late'))
      await flush()
      await new Promise((resolve) => setTimeout(resolve, 20))
      expect(lastAssistant(session).status).toBe('stopped')
      expect(unhandled).not.toHaveBeenCalled()
    } finally {
      process.off('unhandledRejection', unhandled)
    }
  })
})

describe('codex fix round 5', () => {
  it('a change during a send\'s controller wait is in that turn\'s history, before its message', async () => {
    const a = fakeViewer()
    const queue: Array<Promise<ViewerController>> = []
    const ref = { current: { controller: () => queue.shift() ?? Promise.resolve(a.controller) } as unknown as OfficeViewerHandle }
    const clock = manualClock()
    const histories: string[][] = []
    const session = createAssistantSession({
      viewer: ref,
      agent: async ({ history }) => {
        histories.push(history.map((m) => m.role))
        return 'ok'
      },
      now: clock.now,
      setTimer: clock.setTimer,
      clearTimer: clock.clearTimer,
    })
    session.send('one')
    await flush()
    queue.push(new Promise<ViewerController>(() => undefined))
    a.emit({ type: 'document', source: 'user' })
    await flush()
    session.send('two')
    await flush()
    const wait = deferred<ViewerController>()
    queue.push(wait.promise)
    session.send('three')
    await flush()
    a.emit({ type: 'document', source: 'user' })
    await flush()
    wait.resolve(a.controller)
    await flush()
    expect(session.messages().map((m) => m.role)).toEqual(['user', 'assistant', 'event', 'user', 'assistant', 'event', 'user', 'assistant'])
    expect(histories[2]).toEqual(['user', 'assistant', 'event', 'user', 'assistant', 'event'])
  })

  it('handles the rejection of a reply promise whose iterator getter stops the turn and throws', async () => {
    const unhandled = vi.fn()
    process.on('unhandledRejection', unhandled)
    try {
      const holder: { session?: AssistantSession } = {}
      const late = deferred<string>()
      Object.defineProperty(late.promise, Symbol.asyncIterator, {
        get() {
          holder.session?.stop()
          throw new Error('getter')
        },
      })
      const { session } = setup(fakeViewer(), () => late.promise)
      holder.session = session
      session.send('x')
      await flush()
      late.reject(new Error('late'))
      await flush()
      await new Promise((resolve) => setTimeout(resolve, 20))
      expect(lastAssistant(session).status).toBe('stopped')
      expect(unhandled).not.toHaveBeenCalled()
    } finally {
      process.off('unhandledRejection', unhandled)
    }
  })
})

describe('final cleanup', () => {
  it('streams an async iterable whose then getter throws', async () => {
    const reply = {
      get then(): never {
        throw new Error('not a promise')
      },
      async *[Symbol.asyncIterator]() {
        yield 'Hel'
        yield 'lo'
      },
    }
    const { session } = setup(fakeViewer(), () => reply as unknown as AsyncIterable<string>)
    session.send('x')
    await flush()
    expect(lastAssistant(session).status).toBe('done')
    expect(lastAssistant(session).text).toBe('Hello')
  })
})
