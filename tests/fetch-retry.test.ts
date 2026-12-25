import { describe, it, expect } from 'vitest'
import { fetchBytesWithRetry, retryAfterMs } from '../scripts/fetch-retry'

const bytes = new Uint8Array([1, 2, 3])
const ok = () => new Response(bytes)
const status = (code: number, headers: Record<string, string> = {}) => new Response('no', { status: code, headers })

function harness(answers: Array<(() => Response) | Error>) {
  const waits: number[] = []
  let calls = 0
  return {
    waits,
    calls: () => calls,
    options: {
      fetch: async () => { const a = answers[calls++]; if (a instanceof Error) throw a; return a() },
      sleep: async (ms: number) => { waits.push(ms) },
      random: () => 0.5,
      baseDelayMs: 1000,
    },
  }
}

describe('fetchBytesWithRetry', () => {
  it('returns the bytes of a first good answer without waiting', async () => {
    const h = harness([ok])
    expect(await fetchBytesWithRetry('u', h.options)).toEqual(bytes)
    expect(h.waits).toEqual([])
  })

  it('retries a rate limit, a server error and a dropped connection, doubling the wait', async () => {
    const h = harness([() => status(429), () => status(503), new Error('socket closed'), ok])
    expect(await fetchBytesWithRetry('u', h.options)).toEqual(bytes)
    expect(h.waits).toEqual([1000, 2000, 4000])
  })

  it('waits as long as Retry-After asks, up to the ceiling', async () => {
    const h = harness([() => status(429, { 'retry-after': '7' }), () => status(429, { 'retry-after': '600' }), ok])
    await fetchBytesWithRetry('u', { ...h.options, maxDelayMs: 30_000 })
    expect(h.waits).toEqual([7000, 30_000])
  })

  it('fails at once on an answer that will not change', async () => {
    const h = harness([() => status(404), ok])
    await expect(fetchBytesWithRetry('https://x/y', h.options)).rejects.toThrow('HTTP 404 for https://x/y')
    expect(h.calls()).toBe(1)
  })

  it('gives up after the last try and says why', async () => {
    const h = harness([() => status(429), () => status(429), () => status(429)])
    await expect(fetchBytesWithRetry('https://x/y', { ...h.options, attempts: 3 })).rejects.toThrow('HTTP 429 for https://x/y (after 3 tries)')
    expect(h.calls()).toBe(3)
    expect(h.waits).toHaveLength(2)
  })
})

describe('retryAfterMs', () => {
  it('reads seconds and HTTP dates, and nothing else', () => {
    expect(retryAfterMs('12')).toBe(12_000)
    expect(retryAfterMs('Thu, 01 Jan 2026 00:00:10 GMT', Date.parse('2026-01-01T00:00:00Z'))).toBe(10_000)
    expect(retryAfterMs('Thu, 01 Jan 2026 00:00:00 GMT', Date.parse('2026-01-01T00:00:09Z'))).toBe(0)
    expect(retryAfterMs(null)).toBeUndefined()
    expect(retryAfterMs('soon')).toBeUndefined()
  })
})
