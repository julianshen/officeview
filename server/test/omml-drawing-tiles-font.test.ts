/**
 * A workbook opened for tiles first builds its static paintables later, on its first units use. That build paints with
 * the math font outcome its entry's layout fingerprint was computed from at the tiles open, never one read later.
 */
import { afterAll, describe, expect, it } from 'bun:test'
import { copyFileSync, mkdtempSync, rmSync } from 'node:fs'
import { join } from 'node:path'
import { tmpdir } from 'node:os'
import { fileURLToPath } from 'node:url'
import { createCanvas } from '@napi-rs/canvas'
import { stixTwoMathUrl } from '@officeview/omml/stix-two-math'
import { buildChartDocument } from '../../src/testdata/chart-gallery'
import { PAINT_MATH, type PaintMath, type PaintMathLine } from '../../src/core/text-recording'
import { DocumentHost } from '../src/render'

const GREEN = [0, 200, 0] as const
const picture = () => {
  const canvas = createCanvas(1, 1), ctx = canvas.getContext('2d')
  ctx.fillStyle = `rgb(${GREEN.join(',')})`
  ctx.fillRect(0, 0, 1, 1)
  return new Uint8Array(canvas.toBuffer('image/png'))
}
const sheet = async () => buildChartDocument('xlsx', [{ name: 'eq', choice: 'omml', fallback: picture() }])

const dirs: string[] = []
afterAll(() => { for (const dir of dirs) rmSync(dir, { recursive: true, force: true }) })

/** Renders unit 0 of `docKey`: the equations announced by PAINT_MATH and the saved picture's green pixels. */
function paint(host: DocumentHost, docKey: string, w: number, h: number) {
  const lines: PaintMathLine[] = []
  let green = 0
  const spy = {
    beforeUnit() {},
    afterUnit(ctx: CanvasRenderingContext2D) {
      const d = ctx.getImageData(0, 0, Math.ceil(w), Math.ceil(h)).data
      for (let i = 0; i < d.length; i += 4) if (Math.abs(d[i]! - GREEN[0]) < 8 && Math.abs(d[i + 1]! - GREEN[1]) < 8 && Math.abs(d[i + 2]! - GREEN[2]) < 8) green++
    },
    wrap: (ctx: CanvasRenderingContext2D) => new Proxy(ctx, {
      get(target, key) {
        if (key === PAINT_MATH) {
          const inner = Reflect.get(target, key) as PaintMath | undefined
          return (line: PaintMathLine, draw: () => void) => { lines.push(line); if (inner) inner(line, draw); else draw() }
        }
        const v = Reflect.get(target, key) as unknown
        return typeof v === 'function' ? (v as (...a: unknown[]) => unknown).bind(target) : v
      },
      set: (target, key, value) => Reflect.set(target, key, value),
    }),
  }
  host.render(docKey, { unitIndex: 0, scale: 1, projection: 'final-raster', mark: { kind: 'fixed' } }, [spy])
  return { lines, green }
}

describe('the math font outcome of a tiles-first workbook entry', () => {
  it('unavailable at the tiles open, readable by the units build: the build keeps the fallback under the old fingerprint', async () => {
    const dir = mkdtempSync(join(tmpdir(), 'officeview-tiles-font-'))
    dirs.push(dir)
    const fontPath = join(dir, 'math.otf')
    const host = new DocumentHost(undefined, undefined, { officeMath: true, mathFontPath: fontPath })
    const bytes = await sheet()
    const tiles = await host.open('book', bytes, 'visible-only', { sheetMode: 'tiles' })
    // The font becomes readable before the entry's first units use.
    copyFileSync(fileURLToPath(stixTwoMathUrl().href), fontPath)
    await host.ensurePaintables(tiles.docKey)
    const { w, h } = { w: 1000, h: 800 }
    const later = paint(host, tiles.docKey, w, h)
    expect(later.lines.length).toBe(0)
    expect(later.green).toBeGreaterThan(50)
    // A fresh open sees the readable font: a different fingerprint, and its equation is drawn.
    const fresh = await host.open('book', bytes, 'visible-only')
    expect(fresh.layoutFingerprint).not.toBe(tiles.layoutFingerprint)
    const drawn = paint(host, fresh.docKey, w, h)
    expect(drawn.lines.length).toBe(1)
    expect(drawn.green).toBe(0)
    host.drop(tiles.docKey)
    host.drop(fresh.docKey)
  }, 120_000)
})
