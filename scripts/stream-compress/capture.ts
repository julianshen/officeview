/**
 * Measurement only: records the decoded payload of every binary message the stream server sends for a set of
 * sample documents, plus the JSON text messages, so compression methods can be compared offline on real traffic.
 *
 *   bun --preload ./scripts/stream-s0/napi-preload.ts scripts/stream-compress/capture.ts <outDir> [fileFilter]
 *
 * Output: <outDir>/<mode>/<doc>/<seq>-k<kind>.bin (one decoded payload each) and text.jsonl.
 * Modes: protected@1, protected@2 (final raster, forensic mark on), relaxed@1 (drawing commands), tiles (xlsx).
 */
import { mkdirSync, readFileSync, readdirSync, writeFileSync, appendFileSync } from 'node:fs'
import { join, resolve } from 'node:path'
import { Client, disposePool, start, type Msg } from '../../server/test/harness'

const root = resolve(import.meta.dir, '../..')
const OUT = process.argv[2] ?? '/tmp/ovcap'
const FILTER = process.argv[3]
const MAX_UNITS = Number(process.env.OV_CAP_UNITS ?? 8)
const docs = ['corpus', 'corpus-s0'].flatMap((d) => readdirSync(join(root, d)).filter((f) => /\.(docx|pptx|xlsx)$/.test(f)).map((f) => join(root, d, f))).filter((f) => !FILTER || f.includes(FILTER))

async function session(path: string, mode: string, policy: object, features: string[], run: (c: Client, count: number) => Promise<void>) {
  const name = path.split('/').pop()!
  const dir = join(OUT, mode, name); mkdirSync(dir, { recursive: true })
  const h = await start({ doc: new Uint8Array(readFileSync(path)), policy: policy as never })
  const c = new Client(h.url)
  let seq = 0
  const origPush = c.msgs.push.bind(c.msgs)
  c.msgs.push = (...ms: Msg[]) => {
    for (const m of ms) {
      if ('binary' in m) writeFileSync(join(dir, `${String(seq++).padStart(4, '0')}-k${m.binary.kind}.bin`), m.binary.payload)
      else appendFileSync(join(dir, 'text.jsonl'), JSON.stringify(m.text) + '\n')
    }
    return origPush(...ms)
  }
  try {
    const m = await c.hello(features.length ? { features } : {}, 60_000)
    await c.ready()
    await run(c, m.units.count)
  } catch (e) { console.error(`  ${mode} ${name}: ${(e as Error).message.slice(0, 120)}`) }
  c.close(); await h.stop()
  return seq
}
const units = (scale: number) => async (c: Client, count: number) => {
  for (let i = 0; i < Math.min(count, MAX_UNITS); i++) {
    c.unit(100 + i, i, scale)
    try { await c.unitMessages(100 + i) } catch (e) { console.error(`    unit ${i}: ${(e as Error).message.slice(0, 80)}`) }
  }
}
for (const path of docs) {
  const name = path.split('/').pop()!
  const t0 = performance.now()
  const n: number[] = []
  if (process.env.OV_CAP_PLAIN) {
    n.push(await session(path, 'plain@1', { forensicMark: false, visibleMark: 'off' }, [], units(1)))
  } else if (!process.env.OV_CAP_NOMARK) {
    n.push(await session(path, 'protected@1', {}, [], units(1)))
    n.push(await session(path, 'protected@2', {}, [], units(2)))
    n.push(await session(path, 'relaxed@1', { projection: 'relaxed' }, [], units(1)))
  } else {
    n.push(await session(path, 'nomark@1', { forensicMark: false }, [], units(1)))
    n.push(await session(path, 'nomark@2', { forensicMark: false }, [], units(2)))
  }
  if (name.endsWith('.xlsx')) {
    const pol = process.env.OV_CAP_PLAIN ? { forensicMark: false, visibleMark: 'off' } : process.env.OV_CAP_NOMARK ? { forensicMark: false } : {}, tag = process.env.OV_CAP_PLAIN ? 'tiles-plain' : process.env.OV_CAP_NOMARK ? 'tiles-nomark' : 'tiles'
    for (const dpr of [1, 2]) n.push(await session(path, `${tag}@${dpr}`, pol, ['sheet-tiles@1'], async (c) => {
      const tiles = []; for (let r = 0; r < 3; r++) for (let col = 0; col < 3; col++) tiles.push({ col, row: r })
      await c.tiles(10, { sheetId: '0', viewGen: 0, zoomStep: 5, dpr, palette: 'light', tiles }, { ms: 60_000 })
    }))
  }
  console.log(`${name}: ${n.join('/')} messages, ${Math.round(performance.now() - t0)} ms`)
}
await disposePool()
process.exit(0)
