// @vitest-environment node
/**
 * An equation in a sheet viewport away from the sheet's origin: the viewport shifts each top-level drawing by its
 * origin, and the shapes of an equation Choice must shift with the saved picture they replace.
 */
import { readFileSync } from 'node:fs'
import { join } from 'node:path'
import { createCanvas, loadImage } from 'canvas'
import { describe, expect, it } from 'vitest'
import { prepareSheetAssets } from '../src/components/xlsx/sheetAssets'
import { OfficePackage } from '../src/core/zip'
import { buildChartDocument } from '../src/testdata/chart-gallery'
import { parseXlsx } from '../src/xlsx/parse'
import { renderSheetViewport } from '../src/xlsx/view/renderViewport'
import { buildSheetGeometry } from '../src/xlsx/view/viewport'

const PNG = (() => { const c = createCanvas(1, 1), x = c.getContext('2d'); x.fillStyle = 'rgb(0,200,0)'; x.fillRect(0, 0, 1, 1); return new Uint8Array(c.toBuffer('image/png')) })()
const fontBytes = async () => new Uint8Array(readFileSync(join(process.cwd(), 'packages/omml/fonts/STIXTwoMath-Regular.otf')))
const W = 900, H = 500

/** The bounds of the near-black ink (the equation; grid lines are light) in a viewport whose origin is (x, y). */
async function inkAt(x: number, y: number) {
  const doc = await parseXlsx(await OfficePackage.load(await buildChartDocument('xlsx', [{ name: 'eq', choice: 'omml', fallback: PNG }])))
  const lease = await prepareSheetAssets(doc, { officeMath: true, mathFont: fontBytes, decodeImage: async bytes => loadImage(Buffer.from(bytes)) as never })
  try {
    const sheet = doc.sheets[0]
    const canvas = createCanvas(W, H), ctx = canvas.getContext('2d') as unknown as CanvasRenderingContext2D
    renderSheetViewport(sheet, ctx, buildSheetGeometry(sheet), { box: { x, y, width: W, height: H }, zoom: 1, deviceScale: 1 } as never, lease.assets)
    const d = ctx.getImageData(0, 0, W, H).data
    let x0 = Infinity, y0 = Infinity, x1 = -1, y1 = -1, n = 0, green = 0
    for (let py = 0; py < H; py++) for (let px = 0; px < W; px++) {
      const i = (py * W + px) * 4
      if (d[i + 3] > 200 && d[i] < 60 && d[i + 1] < 60 && d[i + 2] < 60) { n++; x0 = Math.min(x0, px); y0 = Math.min(y0, py); x1 = Math.max(x1, px); y1 = Math.max(y1, py) }
      if (d[i] < 20 && d[i + 1] > 180 && d[i + 2] < 20) green++
    }
    return { x0, y0, x1, y1, n, green }
  } finally { lease.dispose() }
}

describe('an equation in a scrolled sheet viewport', () => {
  it('moves with the viewport origin, like the picture it replaces', async () => {
    const origin = await inkAt(0, 0)
    expect(origin.n).toBeGreaterThan(20)
    expect(origin.green).toBe(0)
    const dx = 120, dy = 10
    const scrolled = await inkAt(dx, dy)
    expect(scrolled.green).toBe(0)
    expect([scrolled.x0, scrolled.y0, scrolled.x1, scrolled.y1]).toEqual([origin.x0 - dx, origin.y0 - dy, origin.x1 - dx, origin.y1 - dy])
    expect(scrolled.n).toBe(origin.n)
  }, 120_000)
})
