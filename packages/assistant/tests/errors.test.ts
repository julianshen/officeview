import { describe, expect, it } from 'vitest'
import { createDocumentTools } from '../src/index'
import type { ViewerError } from 'officeview'
import { createDefinitions } from '../src/definitions'
import { DEFAULT_LIMITS } from '../src/limits'
import { createRun, type ToolHandlers } from '../src/run'
import { TOOL_NAMES } from '../src/types'
import { fakeViewer } from './fake'

const CODES: ViewerError['error'][] = [
  'no-such-page',
  'no-such-match',
  'search-changed',
  'text-unavailable',
  'not-supported',
  'document-changed',
  'empty-query',
  'not-moved',
  'not-ready',
  'not-a-spreadsheet',
  'no-such-sheet',
  'bad-range',
  'too-large',
  'quota-exhausted',
  'rate-limited',
  'bad-query',
  'sorted-view',
]

describe('ViewerError results', () => {
  for (const code of CODES) {
    it(`returns ${code} with ${code === 'search-changed' ? 'its own message' : 'its message'}${code === 'not-ready' || code === 'rate-limited' ? ' and retry: true' : ''}`, async () => {
      const v = fakeViewer({ text: async () => ({ error: code, message: `msg ${code}` }) })
      const result = await createDocumentTools(v.asRef()).run('get_text', { page: 1 })
      const retry = code === 'not-ready' || code === 'rate-limited'
      if (code === 'search-changed') expect(result).toMatchObject({ error: code, message: expect.stringMatching(/person changed the search/) })
      else expect(result).toEqual(retry ? { error: code, message: `msg ${code}`, retry: true } : { error: code, message: `msg ${code}` })
    })
  }

  it('normalises an outline error too', async () => {
    const v = fakeViewer({ outline: async () => ({ error: 'not-ready', message: 'still loading' }) })
    expect(await createDocumentTools(v.asRef()).run('get_outline', {})).toEqual({ error: 'not-ready', message: 'still loading', retry: true })
  })
})

describe('controller acquisition', () => {
  it('answers no-viewer when the ref is empty', async () => {
    const result = (await createDocumentTools({ current: null }).run('get_outline', {})) as { error: string; message: string }
    expect(result.error).toBe('no-viewer')
    expect(result.message.length).toBeGreaterThan(0)
  })

  it('turns Error("not-ready: loading") into not-ready with retry', async () => {
    const v = fakeViewer()
    v.ref.current = { controller: async () => Promise.reject(new Error('not-ready: loading')) } as never
    const result = (await createDocumentTools(v.asRef()).run('get_outline', {})) as { error: string; message: string; retry?: boolean }
    expect(result.error).toBe('not-ready')
    expect(result.retry).toBe(true)
    expect(result.message).toContain('loading')
  })

  it('returns a rejected { error, message } object as it is', async () => {
    const v = fakeViewer()
    v.ref.current = { controller: () => Promise.reject({ error: 'not-supported', message: 'no controller here' }) } as never
    expect(await createDocumentTools(v.asRef()).run('get_outline', {})).toEqual({ error: 'not-supported', message: 'no controller here' })
  })

  it('adds retry to a rejected rate-limited object', async () => {
    const v = fakeViewer()
    v.ref.current = { controller: () => Promise.reject({ error: 'rate-limited', message: 'slow down' }) } as never
    expect(await createDocumentTools(v.asRef()).run('get_outline', {})).toEqual({ error: 'rate-limited', message: 'slow down', retry: true })
  })

  it('turns any other rejection into viewer-error', async () => {
    const v = fakeViewer()
    v.ref.current = { controller: async () => Promise.reject(new Error('boom')) } as never
    expect(await createDocumentTools(v.asRef()).run('get_outline', {})).toEqual({ error: 'viewer-error', message: 'boom' })
  })

  it('turns a synchronous throw from controller() into viewer-error', async () => {
    const v = fakeViewer()
    v.ref.current = {
      controller: () => {
        throw new Error('sync boom')
      },
    } as never
    expect(await createDocumentTools(v.asRef()).run('get_outline', {})).toEqual({ error: 'viewer-error', message: 'sync boom' })
  })

  it('turns a non-Error rejection into viewer-error', async () => {
    const v = fakeViewer()
    v.ref.current = { controller: () => Promise.reject('plain string') } as never
    expect(await createDocumentTools(v.asRef()).run('get_outline', {})).toEqual({ error: 'viewer-error', message: 'plain string' })
  })

  it('acquires the controller on every call and uses the new document\'s', async () => {
    const first = fakeViewer({ text: async () => ({ text: 'one' }) })
    const second = fakeViewer({ text: async () => ({ text: 'two' }) })
    const ref = { current: first.ref.current }
    const tools = createDocumentTools(ref)
    expect(await tools.run('get_text', { page: 1 })).toMatchObject({ text: 'one' })
    ref.current = second.ref.current
    expect(await tools.run('get_text', { page: 1 })).toMatchObject({ text: 'two' })
    expect(first.acquired()).toBe(1)
    expect(second.acquired()).toBe(1)
  })
})

describe('a controller method that fails', () => {
  it('turns a rejection into viewer-error', async () => {
    const v = fakeViewer({ text: async () => Promise.reject(new Error('worker died')) })
    expect(await createDocumentTools(v.asRef()).run('get_text', { page: 1 })).toEqual({ error: 'viewer-error', message: 'worker died' })
  })

  it('turns a synchronous throw into viewer-error', async () => {
    const v = fakeViewer({
      cells: () => {
        throw new Error('sync cells')
      },
    })
    expect(await createDocumentTools(v.asRef()).run('get_cells', { sheet: 'S', range: 'A1' })).toEqual({ error: 'viewer-error', message: 'sync cells' })
  })

  it('maps a rejected ViewerError object like a returned one', async () => {
    const v = fakeViewer({ outline: () => Promise.reject({ error: 'rate-limited', message: 'slow' }) })
    expect(await createDocumentTools(v.asRef()).run('get_outline', {})).toEqual({ error: 'rate-limited', message: 'slow', retry: true })
  })
})

describe('describing an exotic failure', () => {
  const exotic: Array<[string, () => unknown]> = [
    ['an object without a prototype', () => Object.create(null)],
    [
      'an object whose toString throws',
      () => ({
        toString() {
          throw new Error('no string for you')
        },
      }),
    ],
    [
      'an object whose message getter throws',
      () => ({
        get message(): string {
          throw new Error('no message for you')
        },
      }),
    ],
    ['a symbol', () => Symbol('x')],
  ]

  for (const [label, make] of exotic) {
    it(`answers viewer-error for a controller() rejection with ${label}`, async () => {
      const v = fakeViewer()
      v.ref.current = { controller: () => Promise.reject(make()) } as never
      const result = (await createDocumentTools(v.asRef()).run('get_outline', {})) as { error: string; message: string }
      expect(result.error).toBe('viewer-error')
      expect(result.message.length).toBeGreaterThan(0)
    })

    it(`answers viewer-error for a method that throws ${label}`, async () => {
      const v = fakeViewer({
        outline: () => {
          throw make()
        },
      })
      const result = (await createDocumentTools(v.asRef()).run('get_outline', {})) as { error: string; message: string }
      expect(result.error).toBe('viewer-error')
      expect(result.message.length).toBeGreaterThan(0)
    })
  }
})

describe('error shapes', () => {
  it('accepts an object with an error code and no message, with a message built from the code', async () => {
    const v = fakeViewer({ outline: () => Promise.reject({ error: 'not-supported' }) })
    const result = (await createDocumentTools(v.asRef()).run('get_outline', {})) as { error: string; message: string }
    expect(result.error).toBe('not-supported')
    expect(result.message).toContain('not-supported')
  })

  it('replaces a non-string message and still adds retry', async () => {
    const v = fakeViewer({ outline: async () => ({ error: 'rate-limited', message: 42 }) as never })
    const result = (await createDocumentTools(v.asRef()).run('get_outline', {})) as { error: string; message: string; retry?: boolean }
    expect(result.error).toBe('rate-limited')
    expect(result.retry).toBe(true)
    expect(result.message).toContain('rate-limited')
  })

  it('accepts a rejected controller() shape without a message', async () => {
    const v = fakeViewer()
    v.ref.current = { controller: () => Promise.reject({ error: 'not-ready' }) } as never
    const result = (await createDocumentTools(v.asRef()).run('get_outline', {})) as { error: string; message: string; retry?: boolean }
    expect(result).toMatchObject({ error: 'not-ready', retry: true })
    expect(result.message).toContain('not-ready')
  })
})

describe('the not-ready prefix', () => {
  it('is recognised on a plain object with a message', async () => {
    const v = fakeViewer()
    v.ref.current = { controller: () => Promise.reject({ message: 'not-ready: still loading' }) } as never
    expect(await createDocumentTools(v.asRef()).run('get_outline', {})).toEqual({ error: 'not-ready', message: 'still loading', retry: true })
  })

  it('is recognised on a thrown object from a controller method', async () => {
    const v = fakeViewer({
      cells: () => {
        throw { message: 'not-ready: worker starting' }
      },
    })
    expect(await createDocumentTools(v.asRef()).run('get_cells', { sheet: 'S', range: 'A1' })).toEqual({
      error: 'not-ready',
      message: 'worker starting',
      retry: true,
    })
  })
})

describe('the outer safety net', () => {
  const ctx = { viewerRef: fakeViewer().asRef(), limits: DEFAULT_LIMITS, options: {} }
  const defs = createDefinitions(DEFAULT_LIMITS)
  const throwing = (failure: () => unknown): ToolHandlers => {
    const handlers = Object.fromEntries(TOOL_NAMES.map((n) => [n, async () => 'ok'])) as unknown as ToolHandlers
    handlers.get_outline = async () => {
      throw failure()
    }
    handlers.go_to = () => {
      throw failure()
    }
    return handlers
  }

  it('turns a rejecting handler into viewer-error', async () => {
    const run = createRun(ctx, defs, throwing(() => new Error('handler broke')))
    expect(await run('get_outline', {})).toEqual({ error: 'viewer-error', message: 'handler broke' })
  })

  it('turns a synchronously throwing view-moving handler into viewer-error and frees the queue', async () => {
    const run = createRun(ctx, defs, throwing(() => new Error('sync broke')))
    expect(await run('go_to', { page: 1 })).toEqual({ error: 'viewer-error', message: 'sync broke' })
    expect(await run('go_to', { page: 1 })).toEqual({ error: 'viewer-error', message: 'sync broke' })
  })

  it('survives a handler that throws a prototype-less object', async () => {
    const run = createRun(ctx, defs, throwing(() => Object.create(null)))
    expect(await run('get_outline', {})).toMatchObject({ error: 'viewer-error' })
  })

  it('still reports bad input as bad-input, outside the net', async () => {
    const run = createRun(ctx, defs, throwing(() => new Error('x')))
    expect(await run('get_outline', { extra: 1 })).toMatchObject({ error: 'bad-input' })
  })
})

describe('reading a failure once', () => {
  it('uses the error value it tested, even if a getter answers differently the second time', async () => {
    let reads = 0
    const shape = {
      get error() {
        reads += 1
        return reads === 1 ? 'not-supported' : 42
      },
      message: 'x',
    }
    const v = fakeViewer({ outline: () => Promise.reject(shape) })
    expect(await createDocumentTools(v.asRef()).run('get_outline', {})).toEqual({ error: 'not-supported', message: 'x' })
  })

  it('uses the message value it tested', async () => {
    let reads = 0
    const shape = {
      error: 'not-supported',
      get message() {
        reads += 1
        return reads === 1 ? 'first' : 42
      },
    }
    const v = fakeViewer({ outline: () => Promise.reject(shape) })
    const result = (await createDocumentTools(v.asRef()).run('get_outline', {})) as { message: unknown }
    expect(typeof result.message).toBe('string')
  })
})

describe('the message of a failure', () => {
  const run = async (failure: unknown) => {
    const v = fakeViewer({ outline: () => Promise.reject(failure) })
    return (await createDocumentTools(v.asRef()).run('get_outline', {})) as { error: string; message: string }
  }

  it('is capped at 400 characters for a thrown Error and for an error shape', async () => {
    const long = 'x'.repeat(5000)
    expect((await run(new Error(long))).message.length).toBeLessThanOrEqual(400)
    expect((await run({ error: 'not-supported', message: long })).message.length).toBeLessThanOrEqual(400)
    expect((await run(long)).message.length).toBeLessThanOrEqual(400)
  })

  it('keeps a short message whole', async () => {
    expect((await run(new Error('short'))).message).toBe('short')
  })

  it('does not print the source of a function', async () => {
    const failure = function secretName() {
      return 'secret source'
    }
    const result = await run(failure)
    expect(result.error).toBe('viewer-error')
    expect(result.message).not.toContain('secret')
    expect(result.message.length).toBeGreaterThan(0)
  })

  it('is replaced by a default when it is empty', async () => {
    expect((await run(new Error(''))).message.length).toBeGreaterThan(0)
    expect((await run('')).message.length).toBeGreaterThan(0)
    const shape = await run({ error: 'not-supported', message: '' })
    expect(shape.message).toContain('not-supported')
  })
})
