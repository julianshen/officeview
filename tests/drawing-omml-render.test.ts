// @vitest-environment node
/**
 * PowerPoint and Excel equations drawn natively: with `officeMath`, a shape whose saved picture stands for an
 * equation paints the equation Choice instead, unless one of its equations can't be drawn (then the whole shape keeps
 * the picture, and the slide or sheet gets one diagnostic). Without the flag everything paints as before.
 */
import { readFileSync } from 'node:fs'
import { join } from 'node:path'
import { createCanvas, loadImage } from 'canvas'
import JSZip from 'jszip'
import { describe, expect, it } from 'vitest'
import { buildTextIndex } from '../src/core/search'
import { OfficePackage } from '../src/core/zip'
import { parsePptx } from '../src/pptx/parse'
import type { PptxDocument } from '../src/pptx/types'
import { getPaintables, type PaintOptions } from '../src/render/paint'
import { buildChartDocument, type ChartDocFormat, type ChartDocObject } from '../src/testdata/chart-gallery'
import { parseXlsx } from '../src/xlsx/parse'
import type { XlsxDocument } from '../src/xlsx/types'

/** The saved picture: one pixel of a green no text or equation ink uses, stretched over the shape. */
const GREEN = [0, 200, 0] as const
const PNG = (() => {
  const canvas = createCanvas(1, 1), ctx = canvas.getContext('2d')
  ctx.fillStyle = `rgb(${GREEN.join(',')})`
  ctx.fillRect(0, 0, 1, 1)
  return new Uint8Array(canvas.toBuffer('image/png'))
})()
const equation = (name: string): ChartDocObject => ({ name, choice: 'omml', fallback: PNG })
const fontBytes = async () => new Uint8Array(readFileSync(join(process.cwd(), 'packages/omml/fonts/STIXTwoMath-Regular.otf')))
const offline = async (): Promise<Uint8Array> => { throw new Error('offline') }
const decodeImage: PaintOptions['decodeImage'] = async bytes => loadImage(Buffer.from(bytes)) as never
const ON: PaintOptions = { officeMath: true, mathFont: fontBytes, decodeImage }
const OFF: PaintOptions = { decodeImage }
/** A paint prepares fonts, appearance and charts on first use: slow on a loaded machine. */
const PAINT_MS = 120_000

async function open(format: 'pptx', objects: ChartDocObject[], edit?: (xml: string) => string): Promise<PptxDocument>
async function open(format: 'xlsx', objects: ChartDocObject[], edit?: (xml: string) => string): Promise<XlsxDocument>
async function open(format: ChartDocFormat, objects: ChartDocObject[], edit?: (xml: string) => string): Promise<PptxDocument | XlsxDocument> {
  let bytes = await buildChartDocument(format, objects)
  if (edit) {
    const zip = await JSZip.loadAsync(bytes)
    const part = format === 'pptx' ? 'ppt/slides/slide1.xml' : 'xl/drawings/drawing1.xml'
    zip.file(part, edit(await zip.file(part)!.async('string')))
    bytes = await zip.generateAsync({ type: 'uint8array' })
  }
  const pkg = await OfficePackage.load(bytes)
  return format === 'pptx' ? parsePptx(pkg) : parseXlsx(pkg)
}
/** Edits only the equation Choice of the first alternate (the Choice comes before its Fallback). */
const inChoice = (edit: (choice: string) => string) => (xml: string) => xml.replace(/<mc:Choice[^>]*>[\s\S]*?<\/mc:Choice>/, edit)

/** Paints unit 0 and reads its pixels. */
async function paint(doc: PptxDocument | XlsxDocument, options: PaintOptions) {
  const pages = await getPaintables(doc, options)
  try {
    const { widthPx, heightPx } = pages[0].spec
    const canvas = createCanvas(widthPx, heightPx)
    const ctx = canvas.getContext('2d') as unknown as CanvasRenderingContext2D
    pages[0].paint(ctx)
    return { pixels: ctx.getImageData(0, 0, widthPx, heightPx), mathDiagnostics: pages.mathDiagnostics }
  } finally { pages.dispose() }
}
type Box = { x0: number; y0: number; x1: number; y1: number }
const isGreen = (d: Uint8ClampedArray, i: number) => Math.abs(d[i] - GREEN[0]) < 8 && Math.abs(d[i + 1] - GREEN[1]) < 8 && Math.abs(d[i + 2] - GREEN[2]) < 8
const isInk = (d: Uint8ClampedArray, i: number) => d[i + 3] > 0 && d[i] + d[i + 1] + d[i + 2] < 3 * 160
function count(image: ImageData, test: (d: Uint8ClampedArray, i: number) => boolean, box: Box = { x0: 0, y0: 0, x1: image.width, y1: image.height }): number {
  let n = 0
  for (let y = Math.max(0, box.y0); y < Math.min(image.height, box.y1); y++) for (let x = Math.max(0, box.x0); x < Math.min(image.width, box.x1); x++) if (test(image.data, (y * image.width + x) * 4)) n++
  return n
}
/** The bounding box of every pixel passing `test`. */
function bounds(image: ImageData, test: (d: Uint8ClampedArray, i: number) => boolean): Box | undefined {
  let box: Box | undefined
  for (let y = 0; y < image.height; y++) for (let x = 0; x < image.width; x++) {
    if (!test(image.data, (y * image.width + x) * 4)) continue
    box = box ? { x0: Math.min(box.x0, x), y0: Math.min(box.y0, y), x1: Math.max(box.x1, x + 1), y1: Math.max(box.y1, y + 1) } : { x0: x, y0: y, x1: x + 1, y1: y + 1 }
  }
  return box
}
/** The slide shape's box in pixels, shrunk by `inset` so edge antialiasing stays out. */
const EMU = 9525
const boxOf = (shape: { xEmu: number; yEmu: number; widthEmu: number; heightEmu: number }, inset = 0): Box =>
  ({ x0: Math.round(shape.xEmu / EMU) + inset, y0: Math.round(shape.yEmu / EMU) + inset, x1: Math.round((shape.xEmu + shape.widthEmu) / EMU) - inset, y1: Math.round((shape.yEmu + shape.heightEmu) / EMU) - inset })
const area = (b: Box) => (b.x1 - b.x0) * (b.y1 - b.y0)

/** A line break inside an inline equation: the equation package can't lay it out on one line, so it is refused. */
const REFUSED = '<m:oMath><m:r><m:t>x</m:t></m:r><m:r><m:br/><m:t>y</m:t></m:r></m:oMath>'

describe('a PowerPoint equation drawn natively', () => {
  it('draws the equation box natively with the flag on', async () => {
    const doc = await open('pptx', [equation('eq')])
    const box = boxOf(doc.slides[0].shapes[0], 2)
    const off = await paint(doc, OFF)
    expect(count(off.pixels, isGreen, box)).toBe(area(box))

    const on = await paint(doc, ON)
    expect(count(on.pixels, isGreen)).toBe(0)
    expect(count(on.pixels, isInk, box)).toBeGreaterThan(50)
    expect(on.mathDiagnostics).toBeUndefined()
  }, PAINT_MS)

  it('keeps the whole shape as the picture when one of its equations is refused', async () => {
    const doc = await open('pptx', [equation('eq')], inChoice(choice => choice.replace('</a:p>', `</a:p><a:p><a14:m>${REFUSED}</a14:m></a:p>`)))
    expect(doc.slides[0].shapes[0].mathAlternate!.choice[0].textBody!.paragraphs).toHaveLength(2)
    const box = boxOf(doc.slides[0].shapes[0], 2)
    const on = await paint(doc, ON)
    expect(count(on.pixels, isGreen, box)).toBe(area(box))
    expect(on.mathDiagnostics).toEqual([{ unit: 0, kind: 'math-picture-fallback', message: "An equation could not be drawn as math and is shown as Office's saved picture" }])
  }, PAINT_MS)

  it('keeps the picture for vertical text and a font that failed to load', async () => {
    const vertical = await open('pptx', [equation('eq')], inChoice(choice => choice.replace('<a:bodyPr/>', '<a:bodyPr vert="vert"/>')))
    expect(vertical.slides[0].shapes[0].mathAlternate!.choice[0].textBody!.direction).toBe('vert')
    const box = boxOf(vertical.slides[0].shapes[0], 2)
    const upright = await paint(vertical, ON)
    expect(count(upright.pixels, isGreen, box)).toBe(area(box))
    expect(upright.mathDiagnostics?.map(d => d.unit)).toEqual([0])

    const plain = await open('pptx', [equation('eq')])
    const failed = await paint(plain, { ...ON, mathFont: offline })
    expect(count(failed.pixels, isGreen, box)).toBe(area(box))
    expect(failed.mathDiagnostics?.map(d => d.unit)).toEqual([0])
  }, PAINT_MS)

  it('applies the shape rotation to the equation', async () => {
    // Centred in its box, so the drawn line lies across the box's centre whichever way the box turns.
    const centred = (choice: string) => choice.replace('<a:bodyPr/>', '<a:bodyPr anchor="ctr"/>').replace('<a:p>', '<a:p><a:pPr algn="ctr"/>')
    const flat = await paint(await open('pptx', [equation('eq')], inChoice(centred)), ON)
    const doc = await open('pptx', [equation('eq')], inChoice(choice => centred(choice).replace('<a:xfrm>', '<a:xfrm rot="5400000">')))
    expect(doc.slides[0].shapes[0].mathAlternate!.choice[0].rotationDeg).toBe(90)
    const turned = await paint(doc, ON)
    expect(count(turned.pixels, isGreen)).toBe(0)

    const flatInk = bounds(flat.pixels, isInk)!, ink = bounds(turned.pixels, isInk)!
    // Unturned the equation is a wide line; turned a quarter it is a tall one, the same size across.
    expect(flatInk.x1 - flatInk.x0).toBeGreaterThan(flatInk.y1 - flatInk.y0)
    expect(ink.y1 - ink.y0).toBeGreaterThan(ink.x1 - ink.x0)
    expect(Math.abs((ink.y1 - ink.y0) - (flatInk.x1 - flatInk.x0))).toBeLessThanOrEqual(2)
    // Inside the turned bounds: the box swaps its width and height about its centre.
    const shape = boxOf(doc.slides[0].shapes[0])
    const cx = (shape.x0 + shape.x1) / 2, cy = (shape.y0 + shape.y1) / 2, hw = (shape.y1 - shape.y0) / 2, hh = (shape.x1 - shape.x0) / 2
    expect(ink.x0).toBeGreaterThanOrEqual(cx - hw)
    expect(ink.x1).toBeLessThanOrEqual(cx + hw)
    expect(ink.y0).toBeGreaterThanOrEqual(cy - hh)
    expect(ink.y1).toBeLessThanOrEqual(cy + hh)
  }, PAINT_MS)

  it('makes the equation text searchable', async () => {
    const doc = await open('pptx', [equation('eq')])
    const linear = doc.slides[0].shapes[0].mathAlternate!.choice[0].textBody!.paragraphs[0].runs[0].text
    expect(linear).toBe('E=mc^2')
    const textOf = async (options: PaintOptions) => {
      const pages = await getPaintables(doc, options)
      try { return (await buildTextIndex(pages)).pages[0].lines.map(line => line.text).join('\n') } finally { pages.dispose() }
    }
    const on = await textOf(ON)
    expect(on.split(linear).length - 1).toBe(1)
    // Without the flag the picture holds no text, as before.
    expect(await textOf(OFF)).toBe('')
  }, PAINT_MS)
})

describe('an Excel equation drawn natively', () => {
  it('draws the equation in an Excel drawing natively with the flag on', async () => {
    const doc = await open('xlsx', [equation('eq')])
    const picture = doc.sheets[0].drawings![0]
    const size = area(boxOf(picture, 2))
    const off = await paint(doc, OFF)
    expect(count(off.pixels, isGreen)).toBeGreaterThanOrEqual(size)

    const on = await paint(doc, ON)
    expect(count(on.pixels, isGreen)).toBe(0)
    expect(on.mathDiagnostics).toBeUndefined()
    // The equation's ink is where the picture was.
    const greenBox = bounds(off.pixels, isGreen)!
    expect(count(on.pixels, isInk, greenBox)).toBeGreaterThan(50)
  }, PAINT_MS)

  it('keeps the picture for a refused equation in an Excel drawing, with one diagnostic', async () => {
    const doc = await open('xlsx', [equation('eq')], inChoice(choice => choice.replace('</a:p>', `</a:p><a:p><a14:m>${REFUSED}</a14:m></a:p>`)))
    const off = await paint(doc, OFF)
    const on = await paint(doc, ON)
    expect(count(on.pixels, isGreen)).toBe(count(off.pixels, isGreen))
    expect(on.mathDiagnostics).toEqual([{ unit: 0, kind: 'math-picture-fallback', message: expect.any(String) }])
  }, PAINT_MS)

  it('places a group Choice where the anchor places its picture', async () => {
    // The Choice is a group whose own frame is half the anchor's size: the anchor decides, as for the picture.
    const grouped = (choice: string) => choice.replace(/(<xdr:sp>[\s\S]*<\/xdr:sp>)/, sp => {
      const ext = /<a:ext cx="(\d+)" cy="(\d+)"\/>/.exec(sp)!, cx = Number(ext[1]), cy = Number(ext[2])
      return `<xdr:grpSp><xdr:nvGrpSpPr><xdr:cNvPr id="90" name="group"/><xdr:cNvGrpSpPr/></xdr:nvGrpSpPr><xdr:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="${cx / 2}" cy="${cy / 2}"/><a:chOff x="0" y="0"/><a:chExt cx="${cx}" cy="${cy}"/></a:xfrm></xdr:grpSpPr>${sp}</xdr:grpSp>`
    })
    const doc = await open('xlsx', [equation('eq')], inChoice(grouped))
    const picture = doc.sheets[0].drawings![0]
    const [group] = picture.mathAlternate!.choice
    expect(group.children).toHaveLength(1)
    expect(group.group!.off).toEqual({ x: picture.xEmu, y: picture.yEmu })
    expect(group.group!.ext).toEqual({ width: picture.widthEmu, height: picture.heightEmu })

    const off = await paint(doc, OFF)
    const on = await paint(doc, ON)
    expect(count(on.pixels, isGreen)).toBe(0)
    expect(count(on.pixels, isInk, bounds(off.pixels, isGreen)!)).toBeGreaterThan(50)
  }, PAINT_MS)
})
