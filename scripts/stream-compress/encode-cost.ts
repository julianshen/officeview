/**
 * Measurement only: what one delivered raster costs the server and weighs on the wire, before and after
 * `raster-webp@1`, on canonical rasters captured by `capture.ts` (forensic mark off, so they are what the mark job
 * receives). "PNG" is the shipped path (`markRaster`, then gzip 6); "WebP" is `markRasterWebp`, then gzip 0.
 *
 *   bun scripts/stream-compress/encode-cost.ts <label> <captureDir/mode> [every=1] [outDir]
 *
 * With `outDir`, writes each pair as NNNN.png / NNNN.webp for the browser decode timing (`decode-cost.mjs`).
 */
import { mkdirSync, readFileSync, readdirSync, writeFileSync } from 'node:fs'
import { join } from 'node:path'
import { gzipSync } from 'node:zlib'
import { markRaster, markRasterWebp } from '../../server/src/mark/mark-raster'
import { decodePng } from '../../server/src/mark/png'
import { encodeWebpLossless } from '../../server/src/mark/webp'

const [label, dir, everyArg, out] = [process.argv[2]!, process.argv[3]!, process.argv[4], process.argv[5]]
const every = Number(everyArg ?? 1)
const files: string[] = []
for (const d of readdirSync(dir).sort()) for (const f of readdirSync(join(dir, d)).sort()) if (/-k[35]\.bin$/.test(f)) files.push(join(dir, d, f))
const kBasis = new Uint8Array(32).fill(7)
const code = (() => { const c = new Int8Array(512); let s = 12345; for (let i = 0; i < 512; i++) { s = (s * 1103515245 + 12345) >>> 0; c[i] = s & 0x10000 ? 1 : -1 } return c })()
await encodeWebpLossless(8, 8, new Uint8Array(256)) // load the encoder before timing
if (out) mkdirSync(out, { recursive: true })
let n = 0, px = 0, pngWire = 0, webpWire = 0, tPng = 0, tWebp = 0, tGz6 = 0, tGz0 = 0, marked = 0
for (const f of files.filter((_, i) => i % every === 0)) {
  const b = new Uint8Array(readFileSync(f))
  let at = 0; while (!(b[at] === 0x89 && b[at + 1] === 0x50 && b[at + 2] === 0x4e && b[at + 3] === 0x47)) at++
  const png = b.subarray(at), { w, h } = decodePng(png)
  let t = performance.now(); const a = markRaster({ png, w, h, kBasis, code }); tPng += performance.now() - t
  t = performance.now(); const z6 = gzipSync(a.png, { level: 6 }); tGz6 += performance.now() - t
  t = performance.now(); const c = await markRasterWebp({ png, w, h, kBasis, code }); tWebp += performance.now() - t
  t = performance.now(); const z0 = gzipSync(c.png, { level: 0 }); tGz0 += performance.now() - t
  if (!('unmarked' in a)) marked++
  pngWire += z6.length; webpWire += z0.length; px += w * h
  if (out) { writeFileSync(join(out, `${String(n).padStart(4, '0')}.png`), a.png); writeFileSync(join(out, `${String(n).padStart(4, '0')}.webp`), c.png) }
  n++
}
const mp = px / 1e6
console.log(`${label}: ${n} images (${marked} marked), ${mp.toFixed(1)} MP`)
console.log(`  PNG  (shipped): ${(pngWire / 1e6).toFixed(2)} MB on the wire; mark job ${(tPng / mp).toFixed(0)} ms/MP + gzip ${(tGz6 / mp).toFixed(1)} ms/MP`)
console.log(`  WebP (new)    : ${(webpWire / 1e6).toFixed(2)} MB on the wire (${(webpWire / pngWire * 100).toFixed(0)} %); mark job ${(tWebp / mp).toFixed(0)} ms/MP + gzip ${(tGz0 / mp).toFixed(1)} ms/MP`)
