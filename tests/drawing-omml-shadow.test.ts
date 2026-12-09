// @vitest-environment node
/** A drawn PowerPoint or Excel equation takes its run's text shadow, as the run's text would. */
import { readFileSync } from 'node:fs'
import { join } from 'node:path'
import { createCanvas } from 'canvas'
import { describe, expect, it } from 'vitest'
import { OfficePackage } from '../src/core/zip'
import { loadMathFont, mathContextFor } from '../src/docx/math-font'
import { paintTextBody } from '../src/drawing/text-paint'
import { parsePptx } from '../src/pptx/parse'
import { buildChartDocument } from '../src/testdata/chart-gallery'

const PNG = new Uint8Array(createCanvas(1, 1).toBuffer('image/png'))
const fontBytes = async () => new Uint8Array(readFileSync(join(process.cwd(), 'packages/omml/fonts/STIXTwoMath-Regular.otf')))

async function paintEquation(shadow: boolean) {
  const doc = await parsePptx(await OfficePackage.load(await buildChartDocument('pptx', [{ name: 'eq', choice: 'omml', fallback: PNG }])))
  const math = mathContextFor(await loadMathFont(fontBytes))
  const shape = doc.slides[0].shapes.find(s => s.mathAlternate)!.mathAlternate!.choice[0]
  const body = shape.textBody!
  if (shadow) for (const paragraph of body.paragraphs) for (const run of paragraph.runs) run.textShadow = { color: '#ff0000', blurPx: 0, offsetX: 4, offsetY: 4 }
  const w = shape.widthEmu / 9525, h = shape.heightEmu / 9525
  const canvas = createCanvas(Math.ceil(w), Math.ceil(h)), ctx = canvas.getContext('2d') as unknown as CanvasRenderingContext2D
  paintTextBody(body, ctx, 0, 0, w, h, f => f, undefined, { math })
  const pixels = ctx.getImageData(0, 0, canvas.width, canvas.height).data
  let red = 0, ink = 0
  for (let i = 0; i < pixels.length; i += 4) {
    if (pixels[i + 3] < 128) continue
    if (pixels[i] > 200 && pixels[i + 1] < 60 && pixels[i + 2] < 60) red++
    else if (pixels[i] < 60 && pixels[i + 1] < 60 && pixels[i + 2] < 60) ink++
  }
  return { red, ink }
}

describe('a drawn equation and its run\'s text shadow', () => {
  it('casts the shadow', async () => {
    const { red, ink } = await paintEquation(true)
    expect(ink).toBeGreaterThan(50)
    expect(red).toBeGreaterThan(50)
  }, 120_000)

  it('casts none without one', async () => {
    const { red, ink } = await paintEquation(false)
    expect(ink).toBeGreaterThan(50)
    expect(red).toBe(0)
  }, 120_000)
})
