import { describe, expect, it } from 'vitest'
import { createDocumentTools } from '../src/index'
import type { ViewerError } from 'officeview'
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
    it(`returns ${code} with its message${code === 'not-ready' || code === 'rate-limited' ? ' and retry: true' : ''}`, async () => {
      const v = fakeViewer({ text: async () => ({ error: code, message: `msg ${code}` }) })
      const result = await createDocumentTools(v.asRef()).run('get_text', { page: 1 })
      const retry = code === 'not-ready' || code === 'rate-limited'
      expect(result).toEqual(retry ? { error: code, message: `msg ${code}`, retry: true } : { error: code, message: `msg ${code}` })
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
