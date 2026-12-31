import { readFileSync } from 'node:fs'

const forbidden = JSON.parse(readFileSync(new URL('../tests/helpers/vba-forbidden.json', import.meta.url), 'utf8'))

// Transport fixtures receive empty input only. They never interpret source.
// Build a well-formed error response, varying a single field per negative case.
function respond(e, overrides) {
  const [version, run, document, overlay] = new Uint32Array(e.data, 12 * 1024 * 1024 + 4, 4)
  const fields = { version, run, document, overlay, status: 1, code: 'MacroRuntimeError',
    feature: 'test', module: 0, start: 1, end: 2, ...overrides }
  const buffer = new ArrayBuffer(256 * 1024), view = new DataView(buffer)
  let pos = 4
  const word = n => { view.setUint32(pos, n, true); pos += 4 }
  const text = s => {
    const bytes = new TextEncoder().encode(s)
    word(bytes.length)
    new Uint8Array(buffer, pos, bytes.length).set(bytes)
    pos += bytes.length
  }
  for (const key of ['version', 'run', 'document', 'overlay', 'status']) word(fields[key])
  text(fields.code)
  text(fields.feature)
  word(fields.module)
  word(fields.start)
  word(fields.end)
  if (fields.trailing) word(0)
  view.setUint32(0, pos, true)
  const ports = fields.port ? [new MessageChannel().port1] : []
  postMessage(buffer, [buffer, ...ports])
}

// Serialized only into the test worker, alongside the production bundle.
function assertLocked(keys) {
  for (const key of keys) {
    for (let obj = globalThis; obj; obj = Object.getPrototypeOf(obj)) {
      const d = Object.getOwnPropertyDescriptor(obj, key)
      if (d && (d.value !== undefined || d.get || d.set || d.writable || d.configurable))
        throw new Error('unexpected capability ' + key)
    }
    if (Reflect.get(globalThis, key) !== undefined) throw new Error('unexpected global ' + key)
  }
}

export async function sandboxChecks(page, check, good, worker, serve) {
  const accepted = { messages: ['ok'], value: null }
  await check(good, accepted, { replay: true })
  for (const interrupt of ['pagehide', 'visibilitychange']) {
    await check(good, 'MacroCancelledError', { interrupt })
  }
  // The transport-only worker acknowledges receipt to the test console and
  // stays idle. Cancellation must close it even after the request arrived.
  serve('self.onmessage = () => console.log("fixture received request")')
  for (const reason of ['cancel', 'pagehide', 'visibilitychange', 'timeout']) {
    const created = page.waitForEvent('worker')
    const received = page.waitForEvent('console', m => m.text() === 'fixture received request')
    const checked = check('', reason === 'timeout' ? 'MacroLimitError' : 'MacroCancelledError')
    const closed = created.then(w => w.waitForEvent('close', { timeout: 4000 }))
    await received
    if (reason !== 'timeout') await page.evaluate(reason => {
      if (reason === 'cancel') document.getElementById('cancel').click()
      else (reason === 'pagehide' ? window : document).dispatchEvent(new Event(reason))
    }, reason)
    await Promise.all([closed, checked])
  }
  const error = async (fields, expected) => {
    serve('self.onmessage = e => (' + respond.toString() + ')(e,' + JSON.stringify(fields) + ')')
    await check('', expected)
  }
  await error({}, 'MacroRuntimeError (test, module 1, bytes 1–2)')
  for (const fields of [{ document: 8 }, { overlay: 1 }]) await error(fields, 'MacroStaleError')
  for (const fields of [
    { status: 2 }, { code: 'OtherError' }, { feature: 'line\nbreak' }, { feature: 'x'.repeat(129) },
    { module: 256 }, { start: 3 }, { end: 1048577 }, { trailing: true }, { port: true },
  ]) await error(fields, 'MacroProtocolError')
  serve('self.onmessage = () => { throw new Error("fixture") }')
  await check('', 'MacroIsolationError')

  // Each empty-input transport fixture tries one fixed, inert action.
  // Require an enforced violation from the corresponding browser directive.
  // A generic exception, missing API, report-only event or timeout cannot pass.
  for (const [directive, attempt] of [
    ['connect-src', 'fetch("data:text/plain,fixture").then(unexpected, () => {})'],
    ['script-src', 'try { Function("return 42")(); unexpected() } catch (error) { if (error.name !== "EvalError") throw error }'],
    ['script-src-elem', 'import("data:text/javascript,export default 42").then(unexpected, () => {})'],
    ['worker-src', `try {
      const nested = new Worker("data:text/javascript,postMessage(42)")
      nested.onmessage = unexpected
    } catch (error) { if (error.name !== "SecurityError") throw error }`],
  ]) {
    serve(`self.onmessage = e => {
      const reply = ${respond.toString()}
      const unexpected = () => postMessage(null)
      self.addEventListener('securitypolicyviolation', event => {
        if (event.disposition !== 'enforce') return unexpected()
        reply(e, { feature: 'CSP ' + event.effectiveDirective })
      })
      ${attempt}
    }`)
    await check('', 'MacroRuntimeError (CSP ' + directive + ',')
  }

  // A test-only postlude in the actual built module inspects the worker
  // global after lockdown and before the first message can be delivered.
  const absent = [
    'document', 'window', 'fetch', 'XMLHttpRequest', 'WebSocket', 'WebSocketStream', 'WebTransport',
    'EventSource', 'RTCPeerConnection', 'indexedDB', 'caches', 'navigator', 'localStorage', 'sessionStorage',
    'cookieStore', 'storageBuckets', 'importScripts', 'Worker', 'SharedWorker', 'BroadcastChannel',
    'MessageChannel', 'postMessage', 'eval', 'Function', 'WebAssembly', 'SharedArrayBuffer', 'Atomics',
    'setTimeout', 'setInterval', 'requestAnimationFrame', 'FileReader', 'FileReaderSync',
    'webkitRequestFileSystem', 'webkitResolveLocalFileSystemURL',
    'webkitRequestFileSystemSync', 'webkitResolveLocalFileSystemSyncURL',
  ]
  serve(worker.toString() + '\n;(' + assertLocked.toString() + ')(' + JSON.stringify(absent) + ')')
  await check(good, accepted)
  serve(undefined)
  // Production bundle. The forbidden name sits in an unreachable branch
  // of a called helper. Resume Next cannot turn policy errors into success.
  const prefix = [
    'Sub Main()', 'On Error Resume Next', 'Range("A1").Value2 = 1',
    'MsgBox "discard"', 'Call Helper()', 'End Sub', 'Private Sub Helper()', 'If False Then',
    'Application.',
  ].join('\n')
  for (const name of forbidden) {
    const mixed = [...name].map((c, i) => i % 2 ? c.toUpperCase() : c).join('')
    const source = prefix + mixed + ' "inert"\nEnd If\nEnd Sub'
    await check(source, `MacroForbiddenError (${name}, module 1, bytes ${prefix.length}–${prefix.length + name.length})`)
  }
  await check(good, accepted)
}
