/**
 * Measurement only: browser decode time of the PNG and WebP pairs `encode-cost.ts` wrote, in headless Chromium.
 * Each image is decoded with `createImageBitmap` and drawn to a canvas (as the viewer does). Best of 3 passes.
 * `--throttle 4` slows the CPU four times through DevTools, as a rough stand-in for a phone.
 *
 *   node scripts/stream-compress/decode-cost.mjs <dir> [--throttle N]
 */
import { readFileSync, readdirSync } from 'node:fs'
import { join } from 'node:path'
import { chromium } from 'playwright'

const dir = process.argv[2], ti = process.argv.indexOf('--throttle'), throttle = ti > 0 ? Number(process.argv[ti + 1]) : 1
const names = readdirSync(dir).filter((f) => f.endsWith('.png')).sort().map((f) => f.slice(0, -4))
// A pre-installed Chromium can be named with OV_CHROMIUM when Playwright's own download is absent.
const browser = await chromium.launch(process.env.OV_CHROMIUM ? { executablePath: process.env.OV_CHROMIUM } : {})
const page = await browser.newPage()
if (throttle > 1) { const cdp = await page.context().newCDPSession(page); await cdp.send('Emulation.setCPUThrottlingRate', { rate: throttle }) }
const load = (ext) => names.map((n) => readFileSync(join(dir, `${n}.${ext}`)).toString('base64'))
const run = (b64, mime) => page.evaluate(async ({ b64, mime }) => {
  const blobs = b64.map((s) => new Blob([Uint8Array.from(atob(s), (c) => c.charCodeAt(0))], { type: mime }))
  const canvas = new OffscreenCanvas(16, 16), ctx = canvas.getContext('2d')
  let best = Infinity, px = 0
  for (let pass = 0; pass < 3; pass++) {
    const t = performance.now(); px = 0
    for (const b of blobs) { const bmp = await createImageBitmap(b); px += bmp.width * bmp.height; canvas.width = bmp.width; canvas.height = bmp.height; ctx.drawImage(bmp, 0, 0); ctx.getImageData(0, 0, 1, 1); bmp.close() }
    best = Math.min(best, performance.now() - t)
  }
  return { ms: best, mp: px / 1e6 }
}, { b64, mime })
const png = await run(load('png'), 'image/png'), webp = await run(load('webp'), 'image/webp')
console.log(`${dir}: ${names.length} images, ${png.mp.toFixed(1)} MP, CPU throttle ${throttle}x: PNG ${(png.ms / png.mp).toFixed(1)} ms/MP, WebP ${(webp.ms / webp.mp).toFixed(1)} ms/MP`)
await browser.close()
