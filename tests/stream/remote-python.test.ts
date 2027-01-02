/** Python cells on the viewer's side of a stream session: the one message the server adds, and the notice line. */
import { describe, expect, it } from 'vitest'
import { gzipSync } from 'node:zlib'
import { pythonNoticeKey } from '../../src/core/python'
import { encodeMessage } from '../../src/stream/frame'
import { encodeManifest, type Manifest } from '../../src/stream/manifest'
import { StreamSession, type StreamNotice } from '../../src/stream/remote/session'

const b64url = (o: object) => btoa(JSON.stringify(o)).replace(/\+/g, '-').replace(/\//g, '_').replace(/=+$/, '')
const settle = (ms = 20) => new Promise((r) => setTimeout(r, ms))
const manifestWith = (notices: string[]): Manifest => ({
  v: 1, docRef: 'a'.repeat(24), kind: 'xlsx', name: 'book.xlsx',
  units: { count: 1, list: [{ w: 960, h: 540 }] },
  layoutFingerprint: 'f'.repeat(64),
  session: { sid: '0123456789ab', token: `h.${b64url({ jti: 'j1' })}.s`, expiresSec: 300, resume: 'session' },
  policy: { contentPolicy: 'visible-only', protection: 'final-raster', semantic: 'visible-only', contentPolicyId: 'visible-only@1', viewerMarkId: 'fixed' },
  can: { search: true, copy: false, print: true, textA11y: false, present: false, notes: false, links: false },
  caps: { copy: null, a11y: 'off', print: { maxPages: null, maxSessionPages: null } },
  recorder: { commands: 'ovsd-1', textMode: 'text', scalesBuckets: [1, 2], requiredFaces: [], projection: 'final-raster' },
  limits: { maxUnitPx: 8192, maxAssetBytes: 8 * 1024 * 1024, wsFrameBytes: 1 << 20, tilePx: 512 },
  notices,
})

class FakeSocket extends EventTarget {
  binaryType: BinaryType = 'blob'
  readyState = 0
  sent: Array<Record<string, any>> = []
  send(d: string) { this.sent.push(JSON.parse(d)) }
  close() { if (this.readyState === 3) return; this.readyState = 3; queueMicrotask(() => this.dispatchEvent(Object.assign(new Event('close'), { code: 1005, reason: '' }))) }
  open() { this.readyState = 1; this.dispatchEvent(new Event('open')) }
  deliver(data: ArrayBuffer | string) { this.dispatchEvent(Object.assign(new Event('message'), { data })) }
  frame(kind: number, reqId: number, payload: Uint8Array) {
    for (const f of encodeMessage({ ver: 1, kind: kind as never, reqId, payload, compress: (b) => new Uint8Array(gzipSync(b)) })) this.deliver(f.slice().buffer)
  }
}

async function opened(notices: string[]) {
  const sock = new FakeSocket(), seen: StreamNotice[] = []
  const p = StreamSession.open({ kind: 'stream', url: 'wss://x/stream' }, { client: () => sock as never, faces: async () => [], onNotice: (n) => seen.push(n) })
  sock.open(); await settle()
  sock.frame(1, sock.sent.find((x) => x.type === 'hello')!.reqId, encodeManifest(manifestWith(notices)))
  const s = await p
  let changes = 0
  s.onManifestChange(() => { changes++ })
  seen.length = 0
  return { s, sock, seen, changes: () => changes }
}
const tell = async (sock: FakeSocket, message: object) => { sock.deliver(JSON.stringify(message)); await settle(5) }

describe('python-state in a stream session', () => {
  it('fresh results: the running notice becomes "ready", the views are told, and the session goes on', async () => {
    const { s, sock, seen, changes } = await opened(['forensic-off', 'python-running'])
    await tell(sock, { type: 'python-state', state: 'ready' })
    expect(s.manifest.notices).toEqual(['forensic-off', 'python-ready'])
    expect(seen).toEqual([{ code: 'python-ready' }])
    expect(changes()).toBe(1)
    expect(sock.readyState).toBe(1)
  })

  it('nothing changed: the saved results stand, and the line says they are saved', async () => {
    const { s, sock, seen } = await opened(['python-running'])
    await tell(sock, { type: 'python-state', state: 'saved' })
    expect(s.manifest.notices).toEqual(['python-not-run'])
    expect(seen).toEqual([{ code: 'python-not-run' }])
  })

  it('a message the session was not waiting for, said twice, or malformed changes nothing', async () => {
    const idle = await opened(['forensic-off'])
    await tell(idle.sock, { type: 'python-state', state: 'ready' })
    expect(idle.s.manifest.notices).toEqual(['forensic-off'])
    expect(idle.changes()).toBe(0)

    const waiting = await opened(['python-running'])
    for (const bad of [{ type: 'python-state' }, { type: 'python-state', state: 'fresh' }, { type: 'python-state', state: 1 }]) await tell(waiting.sock, bad)
    expect(waiting.s.manifest.notices).toEqual(['python-running'])
    await tell(waiting.sock, { type: 'python-state', state: 'ready' })
    await tell(waiting.sock, { type: 'python-state', state: 'saved' })
    expect(waiting.s.manifest.notices).toEqual(['python-ready'])
    expect(waiting.changes()).toBe(1)
    expect(waiting.sock.readyState).toBe(1)
  })
})

describe('the Python line of a remote view', () => {
  it('names one line for what the manifest says, and none when it says nothing', () => {
    expect(pythonNoticeKey(['forensic-off'])).toBeUndefined()
    expect(pythonNoticeKey(['python-not-run'])).toBe('core.python')
    expect(pythonNoticeKey(['forensic-off', 'python-running'])).toBe('stream.pythonRunning')
    expect(pythonNoticeKey(['python-ready'])).toBe('stream.pythonReady')
    expect(pythonNoticeKey(['python-ran'])).toBe('stream.pythonRan')
    expect(pythonNoticeKey(['python-partial'])).toBe('stream.pythonPartial')
  })
})
