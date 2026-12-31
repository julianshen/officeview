// Dedicated module worker only. Nothing is exported to the viewer bundle.
import { calculateChain } from './calculateChain'
import { Syntax, MacroError, LIMIT } from './syntax'
import { Excel } from './excel'
import { Parser } from './parser'
import { Program } from './program'
import { interpret } from './machine'
import { Kind, Scalars } from './scalars'
import { ARENA, BATCH, CHAIN, DEPENDENT, REQUEST, REPLY, VERSION, Wire } from './wire'

const scope = globalThis as unknown as {
  postMessage(message: ArrayBuffer, transfer: ArrayBuffer[]): void
  onmessage: ((event: MessageEvent<unknown>) => void) | null
  close(): void
}
const reply = scope.postMessage.bind(scope)
const shutdown = scope.close.bind(scope)

// Remove capabilities from the global and its prototype chain before
// accepting any document data. Fail closed on non-configurable bindings.
function lockdown() {
  if (typeof document !== 'undefined' || !('DedicatedWorkerGlobalScope' in globalThis)) throw new Error('worker required')
  const blocked = [
    'fetch', 'XMLHttpRequest', 'WebSocket', 'WebSocketStream', 'EventSource', 'WebTransport', 'RTCPeerConnection',
    'indexedDB', 'caches', 'navigator', 'localStorage', 'sessionStorage', 'cookieStore', 'storageBuckets',
    'importScripts', 'Worker', 'SharedWorker', 'BroadcastChannel', 'MessageChannel', 'postMessage',
    'eval', 'Function', 'WebAssembly', 'SharedArrayBuffer', 'Atomics', 'setTimeout', 'setInterval',
    'requestAnimationFrame', 'FileReader', 'FileReaderSync', 'webkitRequestFileSystem', 'webkitResolveLocalFileSystemURL',
    'webkitRequestFileSystemSync', 'webkitResolveLocalFileSystemSyncURL',
  ]
  for (const name of blocked) {
    for (let p = globalThis; p; p = Object.getPrototypeOf(p)) {
      if (Object.prototype.hasOwnProperty.call(p, name)) Object.defineProperty(p, name, { value: undefined, configurable: false, writable: false })
    }
    if (Reflect.get(globalThis, name) !== undefined) throw new Error('worker lockdown')
  }
}
function execute(memory: ArrayBuffer) {
  const s = new Syntax(performance.now() + 2000, memory)
  const input = new Wire(new Uint8Array(memory, REQUEST, REPLY - REQUEST), true)
  const output = new Wire(new Uint8Array(memory, REPLY))
  if (input.uint() !== VERSION) throw new Error('version')
  output.write(VERSION)
  for (let i = 0; i < 3; i++) output.write(input.uint()) // run, document, overlay
  const kind = input.uint(), epoch = input.uint()
  const dependent = kind === DEPENDENT || kind === BATCH
  const chain = kind === CHAIN || dependent
  const index = chain ? 0 : input.uint(), name = chain ? '' : input.text(255)
  if (kind > BATCH || (!chain && !/^[a-z][a-z0-9_]*$/i.test(name))) throw new Error('entry')
  const count = input.uint()
  if (dependent ? count !== 0 : count > LIMIT.modules || index >= count) throw new Error('modules')
  const parser = new Parser(s)
  for (let i = 0; i < count; i++) parser.module(input.data(LIMIT.source))
  if (epoch > 1) s.fail('Protection', 'date system')
  const values = new Scalars(s, epoch === 1)
  if (chain) return calculateChain(s, values, input, output, kind)
  const argc = input.uint()
  if (argc > 64) s.fail('Unsupported', 'argument count')
  for (let a = 0; a < argc; a++) {
    const value = input.value()
    if (typeof value === 'string') values.string(a, value, 0)
    else if (typeof value === 'boolean') values.put(a, Kind.Boolean, Number(value), 0)
    else if (typeof value === 'number') values.put(a, (value | 0) === value ? Kind.Long : Kind.Double, value, 0)
    else s.fail('Unsupported', 'empty argument')
  }
  const excel = kind === 0 ? new Excel(s, values, input) : undefined
  input.done()
  const program = new Program(s, kind === 1, excel)
  const entry = program.bind(index, name)
  if (argc < program.required[entry] || argc > program.params[entry]) s.fail('Unsupported', 'argument count')
  output.write(0)
  let messages = 0
  interpret(program, values, entry, argc, {
    message(text, t) {
      if (++messages > 8 || text.length > 1024 || new TextEncoder().encode(text).length > 1024) s.fail('Limit', 'messages', t)
      output.write(1)
      output.string(text, 1024)
    },
    member(id, op, slot, base) { excel!.member(id, op, slot, base) },
    clearRange(slot) { excel!.clearRange(slot) },
    isNothing(slot) { return excel!.isNothing(slot) },
    advance(start, base, index) { return excel!.advance(start, base, index) },
    assign(target, source, t) { excel!.assign(target, source, t) },
    load(target, op, t, allocate) { excel!.load(target, op, t, allocate) },
    store(target, start, rows, cols, scratch, t) { excel!.store(target, start, rows, cols, scratch, t) },
    copy(target, source, op, t) { excel!.copy(target, source, op, t) },
  })
  output.write(0)
  switch (values.type[0]) {
    case Kind.Empty:
      if (kind === 1) s.fail('Unsupported', 'empty function result', s.token[entry])
      output.scalar(null)
      break
    case Kind.Boolean: output.scalar(!!values.value[0]); break
    case Kind.String: output.scalar(values.text(0, 0)); break
    default: output.scalar(kind === 1 ? values.resultNumber(0, 0) : values.worksheetNumber(0, 0))
  }
  if (excel) excel.publish(output)
  else output.write(0)
  output.finish()
}

lockdown()
scope.onmessage = event => {
  scope.onmessage = null
  try {
    const memory = event.data
    if (!(memory instanceof ArrayBuffer) || memory.byteLength !== ARENA || event.ports.length) return
    // Discard all host-supplied bytes outside the request before allocating.
    new Uint8Array(memory, 0, REQUEST).fill(0)
    new Uint8Array(memory, REPLY).fill(0)
    try { execute(memory) } catch (error) {
      const failure = new Wire(new Uint8Array(memory, REPLY))
      failure.bytes.fill(0)
      const original = new DataView(memory, REQUEST)
      failure.write(VERSION)
      for (let i = 0; i < 3; i++) failure.write(original.getUint32(8 + i * 4, true))
      failure.write(1)
      const e = error instanceof MacroError ? error : new MacroError('Syntax', 'invalid message', 0, 0, 0)
      failure.string(e.name, 64)
      failure.string(e.feature, 128)
      failure.write(e.module)
      failure.write(e.start)
      failure.write(e.end)
      failure.finish()
    }
    const result = memory.slice(REPLY)
    reply(result, [result])
  } finally { shutdown() }
}
