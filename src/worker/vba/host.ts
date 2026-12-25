// Private, single-use transport. A trusted activation is necessary here and
// the viewer must also check document eligibility and validate every result.
import { ARENA, REPLY, REQUEST, VERSION, Wire } from './wire'

const POLICY = "default-src 'none'; connect-src 'none'; script-src 'none'; worker-src 'none'"
const consumed = new WeakSet<Event>()
export interface RunStamp { run: number; document: number; overlay: number }
export function dispatchOnce(event: MouseEvent, enabled: boolean, stamp: RunStamp, signal: AbortSignal, encode: (wire: Wire) => void): Promise<Wire> {
  if (!enabled || signal.aborted || !(event instanceof MouseEvent) || !event.isTrusted || event.type !== 'click' || consumed.has(event) ||
      !navigator.userActivation?.isActive || document.visibilityState !== 'visible' || !isSecureContext)
    return Promise.reject(new Error('MacroConsentError'))
  consumed.add(event)
  const start = performance.now()
  const url = new URL('/officeview-vba.js', location.origin)
  return new Promise((resolve, reject) => {
    let worker: Worker | undefined, finished = false
    const abort = new AbortController()
    const end = (error?: string, wire?: Wire) => {
      if (finished) return
      finished = true
      worker?.terminate()
      abort.abort()
      clearTimeout(timer)
      signal.removeEventListener('abort', cancel)
      document.removeEventListener('visibilitychange', cancel)
      window.removeEventListener('pagehide', cancel)
      if (wire && !error) resolve(wire)
      else reject(new Error(error || 'MacroIsolationError'))
    }
    const cancel = () => end('MacroCancelledError')
    const timer = setTimeout(() => end('MacroLimitError'), 2000)
    signal.addEventListener('abort', cancel, { once: true })
    document.addEventListener('visibilitychange', cancel)
    window.addEventListener('pagehide', cancel)
    const launch = async () => {
      const response = await fetch(url, { method: 'HEAD', credentials: 'omit', cache: 'no-store', redirect: 'error', signal: abort.signal })
      if (finished) return
      if (response.status !== 200 || response.url !== url.href || response.headers.get('Content-Security-Policy') !== POLICY)
        return end('MacroIsolationError')
      const input = new ArrayBuffer(ARENA)
      const w = new Wire(new Uint8Array(input, REQUEST, REPLY - REQUEST))
      w.write(VERSION)
      w.write(stamp.run)
      w.write(stamp.document)
      w.write(stamp.overlay)
      encode(w)
      w.finish()
      if (finished || signal.aborted) return cancel()
      if (performance.now() - start >= 2000) return end('MacroLimitError')
      worker = new Worker(url, { type: 'module', credentials: 'omit' })
      worker.onmessage = e => {
        if (signal.aborted || document.hidden) return cancel()
        if (performance.now() - start >= 2000) return end('MacroLimitError')
        try {
          if (!(e.data instanceof ArrayBuffer) || e.data.byteLength !== ARENA - REPLY || e.ports.length) return end('MacroProtocolError')
          const r = new Wire(new Uint8Array(e.data), true)
          if (r.uint() !== VERSION || r.uint() !== stamp.run || r.uint() !== stamp.document || r.uint() !== stamp.overlay)
            return end('MacroStaleError')
          const status = r.uint()
          if (status === 0) return end(undefined, r)
          const code = r.text(64)
          const feature = r.text(128), module = r.uint(), from = r.uint(), to = r.uint()
          r.done()
          if (status !== 1 || !/^Macro(Syntax|Limit|Forbidden|Unsupported|Runtime|Protection)Error$/.test(code) ||
            !/^[A-Za-z0-9 ._-]{1,128}$/.test(feature) || module >= 256 || to < from || to > 1048576) return end('MacroProtocolError')
          end(code + ' (' + feature + ', module ' + (module + 1) + ', bytes ' + from + '–' + to + ')')
        } catch { end('MacroProtocolError') }
      }
      worker.onmessageerror = () => end('MacroProtocolError')
      worker.onerror = e => { e.preventDefault(); end('MacroIsolationError') }
      worker.postMessage(input, [input])
    }
    void launch().catch(() => end('MacroIsolationError'))
  })
}
