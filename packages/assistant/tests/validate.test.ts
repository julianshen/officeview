import { describe, expect, it } from 'vitest'
import { createDefinitions } from '../src/definitions'
import { DEFAULT_LIMITS } from '../src/limits'
import { createRun, type ToolHandlers } from '../src/run'
import { fakeViewer } from './fake'

const NAMES = ['get_outline', 'get_text', 'get_cells', 'search', 'show_match', 'go_to', 'slideshow']
const reachedHandler = { error: 'not-ready', message: 'not implemented', retry: true }
const stubs = Object.fromEntries(NAMES.map((n) => [n, async () => reachedHandler])) as unknown as ToolHandlers
const tools = { run: createRun({ viewerRef: fakeViewer().asRef(), limits: DEFAULT_LIMITS, options: {} }, createDefinitions(DEFAULT_LIMITS), stubs) }

const valid: Record<string, unknown[]> = {
  get_outline: [{}],
  get_text: [{ page: 1 }, { slide: 3, offset: 0, reveal: true }, { page: 2, offset: 8000 }],
  get_cells: [{ sheet: 'Sheet1', range: 'A1:B2' }, { sheet_number: 2, range: 'C3', reveal: false }],
  search: [{ query: 'budget' }, { query: '', case_sensitive: true }],
  show_match: [{ match: 1 }],
  go_to: [{ page: 4 }, { slide: 1 }, { sheet: 'Q1' }, { sheet_number: 3 }],
  slideshow: [{ action: 'start' }, { action: 'start', slide: 2 }, { action: 'next' }, { action: 'previous' }, { action: 'go_to', slide: 5 }, { action: 'exit' }],
}

async function badInput(name: string, input: unknown, field: string | string[]) {
  const result = (await tools.run(name, input)) as { error: string; message: string }
  expect(result.error, `${name} ${JSON.stringify(input)}`).toBe('bad-input')
  for (const f of Array.isArray(field) ? field : [field]) expect(result.message, `${name} ${JSON.stringify(input)}`).toContain(f)
  expect(Object.keys(result).sort()).toEqual(['error', 'message'])
}

describe('valid input passes validation', () => {
  for (const name of NAMES) {
    it(`${name}: reaches the handler`, async () => {
      for (const input of valid[name]) {
        expect(await tools.run(name, input), JSON.stringify(input)).toEqual(reachedHandler)
      }
    })
  }
})

describe('bad input is answered, never thrown', () => {
  it('get_outline: an extra key', async () => {
    await badInput('get_outline', { page: 1 }, 'page')
  })

  it('get_text', async () => {
    await badInput('get_text', { page: '2' }, 'page')
    await badInput('get_text', { page: 0 }, 'page')
    await badInput('get_text', { page: 1.5 }, 'page')
    await badInput('get_text', { page: -1 }, 'page')
    await badInput('get_text', { page: Number.NaN }, 'page')
    await badInput('get_text', { slide: '1' }, 'slide')
    await badInput('get_text', { page: 1, slide: 1 }, ['page', 'slide'])
    await badInput('get_text', {}, ['page', 'slide'])
    await badInput('get_text', { page: 1, extra: true }, 'extra')
    await badInput('get_text', { page: 1, offset: -1 }, 'offset')
    await badInput('get_text', { page: 1, offset: 2.5 }, 'offset')
    await badInput('get_text', { page: 1, offset: '0' }, 'offset')
    await badInput('get_text', { page: 1, reveal: 'yes' }, 'reveal')
  })

  it('get_cells', async () => {
    await badInput('get_cells', { range: 'A1' }, ['sheet', 'sheet_number'])
    await badInput('get_cells', { sheet: 'S', sheet_number: 1, range: 'A1' }, ['sheet', 'sheet_number'])
    await badInput('get_cells', { sheet: 1, range: 'A1' }, 'sheet')
    await badInput('get_cells', { sheet_number: 0, range: 'A1' }, 'sheet_number')
    await badInput('get_cells', { sheet_number: '1', range: 'A1' }, 'sheet_number')
    await badInput('get_cells', { sheet: 'S' }, 'range')
    await badInput('get_cells', { sheet: 'S', range: 5 }, 'range')
    await badInput('get_cells', { sheet: 'S', range: 'A1', reveal: 1 }, 'reveal')
  })

  it('search', async () => {
    await badInput('search', {}, 'query')
    await badInput('search', { query: 5 }, 'query')
    await badInput('search', { query: null }, 'query')
    await badInput('search', { query: 'x', case_sensitive: 'true' }, 'case_sensitive')
    await badInput('search', { query: 'x', limit: 5 }, 'limit')
  })

  it('show_match', async () => {
    await badInput('show_match', {}, 'match')
    await badInput('show_match', { match: 0 }, 'match')
    await badInput('show_match', { match: '1' }, 'match')
    await badInput('show_match', { match: 1.2 }, 'match')
  })

  it('go_to', async () => {
    await badInput('go_to', {}, ['page', 'slide', 'sheet', 'sheet_number'])
    await badInput('go_to', { page: 1, slide: 1 }, ['page', 'slide'])
    await badInput('go_to', { page: 1, sheet: 'S' }, ['page', 'sheet'])
    await badInput('go_to', { sheet: 'S', sheet_number: 1 }, ['sheet', 'sheet_number'])
    await badInput('go_to', { page: 0 }, 'page')
    await badInput('go_to', { page: '3' }, 'page')
    await badInput('go_to', { sheet: 2 }, 'sheet')
    await badInput('go_to', { sheet_number: 0 }, 'sheet_number')
  })

  it('slideshow', async () => {
    await badInput('slideshow', {}, 'action')
    await badInput('slideshow', { action: 'pause' }, 'action')
    await badInput('slideshow', { action: 1 }, 'action')
    await badInput('slideshow', { action: 'go_to' }, 'slide')
    await badInput('slideshow', { action: 'go_to', slide: 0 }, 'slide')
    await badInput('slideshow', { action: 'start', slide: '2' }, 'slide')
    await badInput('slideshow', { action: 'next', page: 2 }, 'page')
  })

  it('names the tool and a hint in the message', async () => {
    const result = (await tools.run('get_text', { page: 0 })) as { message: string }
    expect(result.message).toContain('get_text')
    expect(result.message).toMatch(/1-based|at least 1|>= 1|1 or more/i)
  })

  it('an input that is not an object', async () => {
    for (const input of [null, [], [{ page: 1 }], 'page 1', 5, true, undefined]) {
      for (const name of NAMES) await badInput(name, input, 'object')
    }
  })
})

describe('unknown tool', () => {
  it('lists the valid names', async () => {
    const result = (await tools.run('nope', {})) as { error: string; message: string }
    expect(result.error).toBe('unknown-tool')
    for (const name of NAMES) expect(result.message).toContain(name)
    expect(result.message).toContain('nope')
  })

  it('does not treat inherited keys as tools', async () => {
    for (const name of ['toString', 'constructor', '__proto__', 'hasOwnProperty']) {
      const result = (await tools.run(name, {})) as { error: string }
      expect(result.error, name).toBe('unknown-tool')
    }
  })

  it('does not throw on a non-string name', async () => {
    const result = (await tools.run(5 as unknown as string, {})) as { error: string }
    expect(result.error).toBe('unknown-tool')
  })

  it('answers unknown-tool before looking at the input', async () => {
    expect(((await tools.run('nope', null)) as { error: string }).error).toBe('unknown-tool')
  })
})

describe('results are plain JSON', () => {
  it('survives a JSON round trip', async () => {
    for (const result of [await tools.run('nope', {}), await tools.run('get_text', {}), await tools.run('get_outline', {})]) {
      expect(JSON.parse(JSON.stringify(result))).toEqual(result)
    }
  })
})

describe('values the formatter could choke on', () => {
  const hostile = [Symbol('s'), () => 1, 10n, { a: 1 }, [1], new Map(), Object.create(null)]
  it('never rejects, whatever sits in a field', async () => {
    for (const value of hostile) {
      for (const field of ['page', 'slide', 'offset', 'reveal', 'query', 'range', 'sheet', 'sheet_number', 'match', 'action', 'case_sensitive', 'extra']) {
        for (const name of NAMES) {
          const result = (await tools.run(name, { [field]: value })) as { error: string }
          expect(typeof result.error, `${name}.${field}`).toBe('string')
        }
      }
    }
  })

  it('answers unknown-tool for names that are not strings', async () => {
    for (const name of [Symbol('x'), 10n, () => 1, {}, null, undefined, 3]) {
      const result = (await tools.run(name as unknown as string, {})) as { error: string }
      expect(result.error).toBe('unknown-tool')
    }
  })

  it('answers bad-input for a field whose getter throws', async () => {
    const input = Object.defineProperty({}, 'page', { enumerable: true, get() { throw new Error('boom') } })
    const result = (await tools.run('get_text', input)) as { error: string; message: string }
    expect(result.error).toBe('bad-input')
    expect(result.message).toContain('get_text')
  })
})

describe('integers and plain objects', () => {
  it('refuses integers beyond the safe range and non-finite numbers', async () => {
    await badInput('get_text', { page: 2 ** 60 }, 'page')
    await badInput('get_text', { page: 1e21 }, 'page')
    await badInput('get_text', { page: Infinity }, 'page')
    await badInput('get_text', { page: -Infinity }, 'page')
    await badInput('get_text', { page: Number.NaN }, 'page')
    await badInput('get_text', { page: -0 }, 'page')
    await badInput('show_match', { match: 2 ** 53 }, 'match')
  })

  it('accepts the largest safe integer', async () => {
    expect(await tools.run('get_text', { page: Number.MAX_SAFE_INTEGER })).toMatchObject({ error: 'not-ready' })
  })

  it('refuses objects that are not plain', async () => {
    await badInput('get_text', new Map([['page', 1]]), 'object')
    await badInput('get_text', new (class Box { page = 1 })(), 'object')
    await badInput('get_text', Object.create({ page: 1 }), 'object')
    await badInput('get_text', { __proto__: { page: 1 } }, 'object')
    expect(await tools.run('get_text', Object.assign(Object.create(null), { page: 1 }))).toMatchObject({ error: 'not-ready' })
  })

  it('treats __proto__ and constructor as unknown fields', async () => {
    await badInput('get_text', JSON.parse('{"page":1,"__proto__":{"slide":1}}'), '__proto__')
    await badInput('get_outline', JSON.parse('{"__proto__":{}}'), '__proto__')
    await badInput('get_text', { page: 1, constructor: 'x' }, 'constructor')
    await badInput('search', { query: 'x', toString: 1 }, 'toString')
  })

  it('accepts {} for get_outline and refuses extra keys on the other tools', async () => {
    expect(await tools.run('get_outline', {})).toMatchObject({ error: 'not-ready' })
    await badInput('get_cells', { sheet: 'S', range: 'A1', page: 1 }, 'page')
    await badInput('show_match', { match: 1, page: 1 }, 'page')
    await badInput('go_to', { page: 1, extra: 1 }, 'extra')
  })
})

describe('handlers only see validated input', () => {
  const ctx = { viewerRef: fakeViewer().asRef(), limits: DEFAULT_LIMITS, options: {} }
  const defs = createDefinitions(DEFAULT_LIMITS)

  function spied() {
    const seen: Array<{ name: string; input: unknown }> = []
    const handler = (name: string) => async (_ctx: unknown, input: unknown) => {
      await Promise.resolve()
      seen.push({ name, input: { ...(input as object) } })
      return { ok: name }
    }
    const handlers = Object.fromEntries(NAMES.map((n) => [n, handler(n)])) as unknown as ToolHandlers
    return { seen, run: createRun(ctx, defs, handlers) }
  }

  it('never calls a handler for bad input or an unknown tool', async () => {
    const { seen, run } = spied()
    const bad: Array<[string, unknown]> = [
      ['get_text', { page: '1' }], ['get_text', { page: 1, slide: 1 }], ['get_text', {}], ['get_text', null], ['get_text', [1]],
      ['get_cells', { sheet: 'S' }], ['search', { query: 3 }], ['show_match', { match: 0 }], ['go_to', {}], ['slideshow', { action: 'go_to' }],
      ['get_outline', { x: 1 }], ['get_text', { page: 2 ** 60 }], ['nope', {}], ['toString', {}],
    ]
    for (const [name, input] of bad) expect(await run(name, input), name).toMatchObject({ error: expect.any(String) })
    expect(seen).toEqual([])
  })

  it('passes one validated copy built from own fields', async () => {
    const { seen, run } = spied()
    const caller = { page: 3, offset: -0, reveal: true }
    const pending = run('get_text', caller)
    caller.page = 99
    ;(caller as Record<string, unknown>).slide = 5
    expect(await pending).toEqual({ ok: 'get_text' })
    expect(seen).toHaveLength(1)
    expect(seen[0].input).toEqual({ page: 3, offset: 0, reveal: true })
    expect(Object.is((seen[0].input as { offset: number }).offset, 0)).toBe(true)
  })

  it('reaches the handler named by the call', async () => {
    const { seen, run } = spied()
    for (const name of NAMES) for (const input of valid[name]) await run(name, input)
    expect(seen.map((s) => s.name)).toEqual(NAMES.flatMap((n) => valid[n].map(() => n)))
  })
})
