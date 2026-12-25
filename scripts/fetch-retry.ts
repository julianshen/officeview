/**
 * A download that waits and tries again when the host is busy. The corpus comes from
 * raw.githubusercontent.com, which answers HTTP 429 to a burst of requests (several CI jobs fetch at once).
 * A rate limit, a server error or a dropped connection is retried; any other answer (a 404, say) fails at once.
 */
export interface RetryOptions {
  /** Tries in all, the first included. */
  attempts?: number
  /** Wait before the second try; it doubles for each later one. */
  baseDelayMs?: number
  /** Ceiling for one wait, a Retry-After included. */
  maxDelayMs?: number
  fetch?: (url: string) => Promise<Response>
  sleep?: (ms: number) => Promise<void>
  random?: () => number
  onRetry?: (reason: string, attempt: number, waitMs: number) => void
}

const retryable = (status: number) => status === 429 || status === 408 || status >= 500

/** Retry-After as milliseconds: seconds, or an HTTP date. Undefined when absent or unreadable. */
export function retryAfterMs(value: string | null, now = Date.now()): number | undefined {
  if (!value) return undefined
  const text = value.trim()
  if (/^\d+$/.test(text)) return Number(text) * 1000
  const at = Date.parse(text)
  return Number.isNaN(at) ? undefined : Math.max(0, at - now)
}

export async function fetchBytesWithRetry(url: string, options: RetryOptions = {}): Promise<Uint8Array> {
  const {
    attempts = 6, baseDelayMs = 2000, maxDelayMs = 60_000,
    fetch: doFetch = (u: string) => fetch(u),
    sleep = (ms: number) => new Promise<void>((resolve) => setTimeout(resolve, ms)),
    random = Math.random, onRetry,
  } = options
  for (let attempt = 1; ; attempt++) {
    let reason: string
    let asked: number | undefined
    try {
      const res = await doFetch(url)
      if (res.ok) return new Uint8Array(await res.arrayBuffer())
      reason = `HTTP ${res.status}`
      if (!retryable(res.status)) throw new FinalError(`${reason} for ${url}`)
      asked = retryAfterMs(res.headers.get('retry-after'))
    } catch (e) {
      if (e instanceof FinalError) throw new Error(e.message)
      reason = e instanceof Error ? e.message : String(e)
    }
    if (attempt >= attempts) throw new Error(`${reason} for ${url} (after ${attempts} tries)`)
    // Jitter spreads the parallel jobs' retries so they do not arrive together again.
    const backoff = baseDelayMs * 2 ** (attempt - 1) * (0.5 + random())
    const waitMs = Math.min(maxDelayMs, Math.max(asked ?? 0, backoff))
    onRetry?.(reason, attempt, waitMs)
    await sleep(waitMs)
  }
}

class FinalError extends Error {}
