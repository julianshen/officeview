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

  // Verify the actual worker response policy, independently of lockdown.
  // A data URL needs no server, credentials or external connection.
  serve(`self.onmessage = e => {
    self.addEventListener('securitypolicyviolation', event => {
      if (event.effectiveDirective === 'connect-src' && event.disposition === 'enforce')
        (${respond.toString()})(e, { feature: 'CSP enforced' })
    })
    fetch('data:text/plain,fixture').then(() => postMessage(null), () => {})
  }`)
  await check('', 'MacroRuntimeError (CSP enforced,')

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
  serve(worker.toString() + '\n;for (const key of ' + JSON.stringify(absent) +
    ') if (Reflect.get(globalThis, key) !== undefined) throw new Error("unexpected capability " + key)')
  await check(good, accepted)
  serve(undefined)
  await check(good, accepted)
}
