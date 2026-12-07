// @vitest-environment node
/**
 * An equation Choice replaces its saved picture (or Excel's saved fallback) only when it would draw everything the
 * Choice holds: a Choice whose equations were not all read keeps the fallback, flag on.
 */
import { readFileSync } from 'node:fs'
import { join } from 'node:path'
import { createCanvas, loadImage } from 'canvas'
import JSZip from 'jszip'
import { describe, expect, it } from 'vitest'
import { OfficePackage } from '../src/core/zip'
import { parsePptx } from '../src/pptx/parse'
import type { PptxDocument } from '../src/pptx/types'
import { getPaintables, type PaintOptions } from '../src/render/paint'
import { buildChartDocument, type ChartDocFormat, type ChartDocObject } from '../src/testdata/chart-gallery'
import { parseXlsx } from '../src/xlsx/parse'
import type { XlsxDocument } from '../src/xlsx/types'

/** The saved picture: one green pixel, stretched over the shape. */
const GREEN = [0, 200, 0] as const
const PNG = (() => {
  const canvas = createCanvas(1, 1), ctx = canvas.getContext('2d')
  ctx.fillStyle = `rgb(${GREEN.join(',')})`
  ctx.fillRect(0, 0, 1, 1)
  return new Uint8Array(canvas.toBuffer('image/png'))
})()
const equation = (name: string): ChartDocObject => ({ name, choice: 'omml', fallback: PNG })
const fontBytes = async () => new Uint8Array(readFileSync(join(process.cwd(), 'packages/omml/fonts/STIXTwoMath-Regular.otf')))
const decodeImage: PaintOptions['decodeImage'] = async bytes => loadImage(Buffer.from(bytes)) as never
const ON: PaintOptions = { officeMath: true, mathFont: fontBytes, decodeImage }
const OFF: PaintOptions = { decodeImage }
const PAINT_MS = 120_000

async function open(format: ChartDocFormat, objects: ChartDocObject[], edit?: (xml: string) => string): Promise<PptxDocument | XlsxDocument> {
  let bytes = await buildChartDocument(format, objects)
  if (edit) {
    const zip = await JSZip.loadAsync(bytes)
    const part = format === 'pptx' ? 'ppt/slides/slide1.xml' : 'xl/drawings/drawing1.xml'
    const before = await zip.file(part)!.async('string'), after = edit(before)
    if (after === before) throw new Error('the edit changed nothing')
    zip.file(part, after)
    bytes = await zip.generateAsync({ type: 'uint8array' })
  }
  const pkg = await OfficePackage.load(bytes)
  return format === 'pptx' ? parsePptx(pkg) : parseXlsx(pkg)
}
/** Edits only the equation Choice of the first alternate (the Choice comes before its Fallback). */
const inChoice = (edit: (choice: string) => string) => (xml: string) => xml.replace(/<mc:Choice[^>]*>[\s\S]*?<\/mc:Choice>/, edit)

/** Paints unit 0: how many pixels are the saved picture's green, how many equations were drawn, and the diagnostics. */
async function paint(doc: PptxDocument | XlsxDocument, options: PaintOptions) {
  const pages = await getPaintables(doc, options)
  try {
    const { widthPx, heightPx } = pages[0].spec
    const canvas = createCanvas(widthPx, heightPx)
    const ctx = canvas.getContext('2d') as unknown as CanvasRenderingContext2D
    pages[0].paint(ctx)
    const d = ctx.getImageData(0, 0, widthPx, heightPx).data
    let green = 0
    for (let i = 0; i < d.length; i += 4) if (Math.abs(d[i] - GREEN[0]) < 8 && Math.abs(d[i + 1] - GREEN[1]) < 8 && Math.abs(d[i + 2] - GREEN[2]) < 8) green++
    return { green, mathDiagnostics: pages.mathDiagnostics }
  } finally { pages.dispose() }
}

/** The gallery's equation wrapper moved out of the a14 namespace (same local name `m`). */
const OTHER_NS = (choice: string) => choice.replace('<a14:m>', '<x:m xmlns:x="urn:example:not-a14">').replace('</a14:m>', '</x:m>')

describe('a Choice whose equation wrapper is in another namespace', () => {
  for (const format of ['pptx', 'xlsx'] as const) {
    it(`${format}: keeps the whole saved fallback with officeMath on, as with it off`, async () => {
      const off = await paint(await open(format, [equation('eq')], inChoice(OTHER_NS)), OFF)
      const on = await paint(await open(format, [equation('eq')], inChoice(OTHER_NS)), ON)
      expect(off.green).toBeGreaterThan(1000)
      expect(on.green).toBe(off.green)
    }, PAINT_MS)
  }

  for (const format of ['pptx', 'xlsx'] as const) {
    it(`${format}: one good and one unreadable equation in the Choice keep the fallback, with one diagnostic`, async () => {
      // A second paragraph whose equation sits in a wrapper of another namespace: the Choice holds two equations, one is read.
      const twoEquations = (choice: string) => choice.replace(/(<a:p><a14:m>[\s\S]*?<\/a14:m><\/a:p>)/, (p: string) => p + OTHER_NS(p))
      const off = await paint(await open(format, [equation('eq')], inChoice(twoEquations)), OFF)
      const on = await paint(await open(format, [equation('eq')], inChoice(twoEquations)), ON)
      expect(off.green).toBeGreaterThan(1000)
      expect(on.green).toBe(off.green)
      expect(on.mathDiagnostics).toEqual([{ unit: 0, kind: 'math-picture-fallback', message: expect.any(String) }])
    }, PAINT_MS)
  }

  it('control: the unedited Choice is drawn natively (no green, no diagnostic)', async () => {
    for (const format of ['pptx', 'xlsx'] as const) {
      const on = await paint(await open(format, [equation('eq')]), ON)
      expect(on.green).toBe(0)
      expect(on.mathDiagnostics).toBeUndefined()
    }
  }, PAINT_MS)
})

describe('a Choice text box with no room for its text', () => {
  // The box is 220 px tall; these insets leave it no interior, so the painter would draw none of its text.
  const NO_HEIGHT = (choice: string) => choice.replace('<a:bodyPr/>', '<a:bodyPr tIns="1500000" bIns="1500000"/>')
  const NO_WIDTH = (choice: string) => choice.replace('<a:bodyPr/>', '<a:bodyPr lIns="2000000" rIns="2000000"/>')
  for (const format of ['pptx', 'xlsx'] as const) {
    for (const [name, edit] of [['vertical', NO_HEIGHT], ['horizontal', NO_WIDTH]] as const) {
      it(`${format}: no ${name} interior keeps the saved fallback, with one diagnostic`, async () => {
        const off = await paint(await open(format, [equation('eq')], inChoice(edit)), OFF)
        const on = await paint(await open(format, [equation('eq')], inChoice(edit)), ON)
        expect(off.green).toBeGreaterThan(1000)
        expect(on.green).toBe(off.green)
        expect(on.mathDiagnostics).toEqual([{ unit: 0, kind: 'math-picture-fallback', message: expect.any(String) }])
      }, PAINT_MS)
    }
  }
})
