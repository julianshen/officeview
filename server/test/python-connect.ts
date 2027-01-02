import { FrameReader } from '../src/python/protocol'
import type { Sandbox } from '../src/python/run'

/** A client connection as the stream server will hold it: the service's greeting first, then the sandbox's bytes. */
export async function connect(path: string): Promise<{ greeting: Record<string, unknown>; sandbox: Sandbox; closed: Promise<void> }> {
  const chunks: Array<Uint8Array | null> = [], waiters: Array<(c: Uint8Array | null) => void> = []
  const give = (c: Uint8Array | null) => { const w = waiters.shift(); if (w) w(c); else chunks.push(c) }
  let done!: () => void
  const closed = new Promise<void>(resolve => { done = resolve })
  const socket = await Bun.connect({ unix: path, socket: { data(_s, c) { give(new Uint8Array(c)) }, close() { give(null); done() }, error() { give(null); done() } } })
  const read = () => chunks.length ? Promise.resolve(chunks.shift()!) : new Promise<Uint8Array | null>(resolve => waiters.push(resolve))
  // The greeting is one frame; whatever follows it in the same chunk already belongs to the sandbox.
  const reader = new FrameReader()
  let held = new Uint8Array(0)
  for (;;) {
    const chunk = await read()
    if (chunk === null) throw new Error('closed before the greeting')
    const joined = new Uint8Array(held.length + chunk.length); joined.set(held); joined.set(chunk, held.length); held = joined
    if (held.length >= 4 && held.length >= 4 + new DataView(held.buffer).getUint32(0)) break
  }
  const size = new DataView(held.buffer).getUint32(0)
  const [frame] = reader.push(held.subarray(0, 4 + size))
  const rest = held.subarray(4 + size)
  if (rest.length) chunks.unshift(rest)
  return { greeting: JSON.parse(new TextDecoder().decode(frame)), sandbox: { write(b) { socket.write(b) }, read, kill() { socket.end() } }, closed }
}
