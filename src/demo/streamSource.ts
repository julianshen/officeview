import type { StreamSource } from '../stream/source'

/** The `?stream=<ws url>` demo parameter as a stream source; anything but a ws:// or wss:// URL is ignored. */
export function streamSourceFromSearch(search: string): StreamSource | null {
  const url = new URLSearchParams(search).get('stream')
  if (!url) return null
  try {
    const { protocol } = new URL(url)
    return protocol === 'ws:' || protocol === 'wss:' ? { kind: 'stream', url } : null
  } catch { return null }
}
