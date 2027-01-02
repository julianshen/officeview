/**
 * The stream server's end of the runner service (sandbox design,
 * "Architecture"). It connects to `ov-pyrunner`'s Unix socket, reads the
 * service's one frame about itself, and hands back the rest of the
 * connection as the sandbox's byte channel.
 *
 * The runner service is a second boundary and not a trusted peer: a sandbox
 * escape lands in it. So its greeting is decoded as strictly as a sandbox's
 * frames, it has a deadline, and anything else it sends is only ever bytes
 * for the run driver, which trusts none of them.
 */
import { FrameReader, ProtocolError } from './protocol'
import type { Sandbox } from './run'
import type { Probe, SandboxKind } from './runner'

/** A greeting is a few hundred bytes. More is not a greeting. */
const GREETING_MAX_BYTES = 4096
const KINDS: readonly SandboxKind[] = ['firecracker', 'gvisor', 'kubernetes', 'shared-kernel']

export type RunnerRefusal = 'busy' | 'start-failed' | 'unreachable' | 'bad-greeting' | 'no-greeting'
export type RunnerConnection = { probe: Probe; sandbox: Sandbox } | { refused: RunnerRefusal }

/** Reads the service's first frame. Exported for its tests. */
export function decodeGreeting(body: Uint8Array): { probe: Probe } | { refused: 'busy' | 'start-failed' } {
  let parsed: unknown
  try { parsed = JSON.parse(new TextDecoder('utf-8', { fatal: true }).decode(body)) } catch { throw new ProtocolError('not-json') }
  if (typeof parsed !== 'object' || parsed === null || Array.isArray(parsed)) throw new ProtocolError('not-an-object')
  const o = parsed as Record<string, unknown>
  if (o.step !== 'runner') throw new ProtocolError('wrong-step')
  const keys = Object.keys(o).sort().join(',')
  if (keys === 'refused,step') {
    if (o.refused !== 'busy' && o.refused !== 'start-failed') throw new ProtocolError('wrong-type', 'refused')
    return { refused: o.refused }
  }
  if (keys !== 'image,kind,step,unsafe,version') throw new ProtocolError('unknown-key')
  if (typeof o.kind !== 'string' || !(KINDS as readonly string[]).includes(o.kind)) throw new ProtocolError('wrong-type', 'kind')
  if (typeof o.version !== 'string' || o.version.length > 256 || typeof o.image !== 'string' || o.image.length > 256 || typeof o.unsafe !== 'boolean') throw new ProtocolError('wrong-type')
  // A sandbox kind that shares the host's kernel is always reported as unsafe, whatever the service claims.
  return { probe: { kind: o.kind as SandboxKind, version: o.version, image: o.image, unsafe: o.unsafe || o.kind === 'shared-kernel' } }
}

/** Connects for one run. Never throws: a runner that cannot be reached or does not greet is a refusal. */
export async function connectRunner(path: string, greetingMs = 15_000): Promise<RunnerConnection> {
  const chunks: Array<Uint8Array | null> = [], waiters: Array<(chunk: Uint8Array | null) => void> = []
  let closed = false
  const give = (chunk: Uint8Array | null) => {
    if (closed) return
    if (chunk === null) closed = true
    const waiter = waiters.shift()
    if (waiter) waiter(chunk); else chunks.push(chunk)
  }
  const read = (): Promise<Uint8Array | null> => chunks.length ? Promise.resolve(chunks.shift()!) : closed ? Promise.resolve(null) : new Promise(resolve => waiters.push(resolve))
  const pending: Uint8Array[] = []
  let socket: import('bun').Socket
  const flush = () => {
    while (pending.length) {
      const wrote = socket.write(pending[0])
      if (wrote < 0) return
      if (wrote < pending[0].length) { pending[0] = pending[0].subarray(wrote); return }
      pending.shift()
    }
  }
  try {
    socket = await Bun.connect<undefined>({ unix: path, socket: { data(_s, chunk) { give(new Uint8Array(chunk)) }, drain() { flush() }, close() { give(null) }, error() { give(null) } } })
  } catch { return { refused: 'unreachable' } }
  const hangUp = () => { give(null); for (const waiter of waiters.splice(0)) waiter(null); socket.end() }

  let timer: ReturnType<typeof setTimeout> | undefined
  const late = new Promise<'late'>(resolve => { timer = setTimeout(() => resolve('late'), greetingMs) })
  let held = new Uint8Array(0)
  try {
    for (;;) {
      const chunk = await Promise.race([read(), late])
      if (chunk === 'late' || chunk === null) { hangUp(); return { refused: 'no-greeting' } }
      const joined = new Uint8Array(held.length + chunk.length); joined.set(held); joined.set(chunk, held.length); held = joined
      if (held.length < 4) continue
      const size = new DataView(held.buffer, held.byteOffset, 4).getUint32(0)
      if (size === 0 || size > GREETING_MAX_BYTES) { hangUp(); return { refused: 'bad-greeting' } }
      if (held.length < 4 + size) continue
      const [frame] = new FrameReader(GREETING_MAX_BYTES).push(held.subarray(0, 4 + size))
      const greeting = decodeGreeting(frame)
      if ('refused' in greeting) { hangUp(); return greeting }
      // What came after the greeting in the same bytes already belongs to the sandbox.
      const rest = held.subarray(4 + size)
      if (rest.length) chunks.unshift(rest)
      return { probe: greeting.probe, sandbox: { write(bytes) { if (!closed) { pending.push(bytes); flush() } }, read, kill: hangUp } }
    }
  } catch { hangUp(); return { refused: 'bad-greeting' } } finally { clearTimeout(timer) }
}
