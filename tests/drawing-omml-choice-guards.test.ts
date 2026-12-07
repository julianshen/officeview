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
import { drawingPartContext } from '../src/drawing/parts'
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

describe('equation Choices kept beside their pictures are bounded by the drawing node budget', () => {
  /** `n` empty, invisible shapes after the Choice's equation box: they only cost drawing nodes. */
  const filler = (format: ChartDocFormat, n: number) => {
    let out = ''
    for (let k = 0; k < n; k++) out += format === 'pptx'
      ? `<p:sp><p:nvSpPr><p:cNvPr id="${10000 + k}" name="f"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="1" cy="1"/></a:xfrm></p:spPr></p:sp>`
      : `<xdr:sp><xdr:nvSpPr><xdr:cNvPr id="${10000 + k}" name="f"/><xdr:cNvSpPr/></xdr:nvSpPr><xdr:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="1" cy="1"/></a:xfrm></xdr:spPr></xdr:sp>`
    return out
  }
  /** Appends `n` filler shapes inside every equation Choice. */
  const padChoices = (format: ChartDocFormat, n: number) => (xml: string) => xml.replace(/<\/mc:Choice>/g, `${filler(format, n)}</mc:Choice>`)
  const retained = (shapes: readonly { children?: readonly unknown[] }[]): number =>
    shapes.reduce((n, shape) => n + 1 + retained((shape.children ?? []) as { children?: readonly unknown[] }[]), 0)
  const boxGreen = async (doc: PptxDocument | XlsxDocument, options: PaintOptions) => {
    const pages = await getPaintables(doc, options)
    try {
      const { widthPx, heightPx } = pages[0].spec
      const canvas = createCanvas(widthPx, heightPx)
      const ctx = canvas.getContext('2d') as unknown as CanvasRenderingContext2D
      pages[0].paint(ctx)
      const shapes = 'slides' in doc ? doc.slides[0].shapes : doc.sheets[0].drawings!
      const perBox = shapes.map(shape => {
        const x0 = Math.round(shape.xEmu / 9525) + 2, y0 = Math.round(shape.yEmu / 9525) + 2
        const x1 = Math.round((shape.xEmu + shape.widthEmu) / 9525) - 2, y1 = Math.round((shape.yEmu + shape.heightEmu) / 9525) - 2
        const d = ctx.getImageData(x0, y0, x1 - x0, y1 - y0).data
        let green = 0
        for (let i = 0; i < d.length; i += 4) if (Math.abs(d[i] - GREEN[0]) < 8 && Math.abs(d[i + 1] - GREEN[1]) < 8 && Math.abs(d[i + 2] - GREEN[2]) < 8) green++
        return { green, area: (x1 - x0) * (y1 - y0) }
      })
      return { perBox, mathDiagnostics: pages.mathDiagnostics }
    } finally { pages.dispose() }
  }

  it('pptx: several alternates whose Choices together exceed the budget: the later ones keep their pictures', async () => {
    const objects = [equation('a'), equation('b'), equation('c'), equation('d')]
    const doc = await open('pptx', objects, padChoices('pptx', 4000)) as PptxDocument
    const shapes = doc.slides[0].shapes
    expect(shapes).toHaveLength(4)
    // What the document keeps on the side stays within one drawing node budget.
    const kept = shapes.reduce((n, shape) => n + retained(shape.mathAlternate?.choice ?? []), 0)
    expect(kept).toBeLessThanOrEqual(10_000)
    const on = await boxGreen(doc, ON)
    // The first Choice is complete and drawn; the last could not be read in full and keeps its picture.
    expect(on.perBox[0].green).toBe(0)
    expect(on.perBox[3].green).toBe(on.perBox[3].area)
    const off = await boxGreen(await open('pptx', objects, padChoices('pptx', 4000)), OFF)
    expect(off.perBox.every(box => box.green === box.area)).toBe(true)
  }, PAINT_MS)

  for (const format of ['pptx', 'xlsx'] as const) {
    it(`${format}: a Choice cut short by the budget is never selected, though its equation was read`, async () => {
      const doc = await open(format, [equation('eq')], padChoices(format, 10_500))
      const on = await boxGreen(doc, ON)
      expect(on.perBox[0].green).toBe(on.perBox[0].area)
      expect(on.mathDiagnostics).toEqual([{ unit: 0, kind: 'math-picture-fallback', message: expect.any(String) }])
    }, PAINT_MS)
  }

  it('flag off: the document\'s own drawing budget and diagnostics are those of the same document without the filler', async () => {
    for (const format of ['pptx', 'xlsx'] as const) {
      const read = async (edit?: (xml: string) => string) => {
        let bytes = await buildChartDocument(format, [equation('a'), equation('b')])
        if (edit) {
          const zip = await JSZip.loadAsync(bytes)
          const part = format === 'pptx' ? 'ppt/slides/slide1.xml' : 'xl/drawings/drawing1.xml'
          zip.file(part, edit(await zip.file(part)!.async('string')))
          bytes = await zip.generateAsync({ type: 'uint8array' })
        }
        const pkg = await OfficePackage.load(bytes)
        await (format === 'pptx' ? parsePptx(pkg) : parseXlsx(pkg))
        const context = drawingPartContext(pkg)
        return { nodes: context.nodes, diagnostics: context.diagnostics }
      }
      expect(await read(padChoices(format, 6000))).toEqual(await read())
    }
  }, PAINT_MS)
})

describe('an equation alternate nested inside an equation Choice', () => {
  const ALTERNATE = /<mc:AlternateContent><mc:Choice Requires="a14">([\s\S]*?)<\/mc:Choice><mc:Fallback>([\s\S]*?)<\/mc:Fallback><\/mc:AlternateContent>/g
  const fillerOf = (format: ChartDocFormat, n: number) => {
    let out = ''
    for (let k = 0; k < n; k++) out += format === 'pptx'
      ? `<p:sp><p:nvSpPr><p:cNvPr id="${20000 + k}" name="f"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="1" cy="1"/></a:xfrm></p:spPr></p:sp>`
      : `<xdr:sp><xdr:nvSpPr><xdr:cNvPr id="${20000 + k}" name="f"/><xdr:cNvSpPr/></xdr:nvSpPr><xdr:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="1" cy="1"/></a:xfrm></xdr:spPr></xdr:sp>`
    return out
  }
  /** Each equation Choice also holds an equation alternate of its own, whose Choice is padded with `n` filler shapes. */
  const nest = (format: ChartDocFormat, n: number) => (xml: string) => xml.replace(ALTERNATE, (_all, choice: string, fallback: string) =>
    `<mc:AlternateContent><mc:Choice Requires="a14">${choice}<mc:AlternateContent><mc:Choice Requires="a14">${choice}${fillerOf(format, n)}</mc:Choice><mc:Fallback>${fallback}</mc:Fallback></mc:AlternateContent></mc:Choice><mc:Fallback>${fallback}</mc:Fallback></mc:AlternateContent>`)
  type Kept = { children?: readonly Kept[]; mathAlternate?: { choice: readonly Kept[] } }
  /** Every shape kept, inside groups and inside kept equation Choices at any depth. */
  const kept = (shapes: readonly Kept[]): number => shapes.reduce((n, shape) => n + 1 + kept(shape.children ?? []) + kept(shape.mathAlternate?.choice ?? []), 0)

  for (const format of ['pptx', 'xlsx'] as const) {
    it(`${format}: what nested Choices keep on the side stays within one drawing node budget, and the fallbacks are drawn`, async () => {
      const objects = [equation('a'), equation('b'), equation('c'), equation('d')]
      const doc = await open(format, objects, nest(format, 4000))
      const shapes = ('slides' in doc ? doc.slides[0].shapes : doc.sheets[0].drawings!) as unknown as Kept[]
      expect(kept(shapes) - shapes.length).toBeLessThanOrEqual(10_000)
      const on = await paint(doc, ON), off = await paint(await open(format, objects, nest(format, 4000)), OFF)
      expect(off.green).toBeGreaterThan(1000)
      expect(on.green).toBe(off.green)
    }, PAINT_MS)
  }
})

describe('an equation inside a Choice group the scene painter cannot place', () => {
  /** Wraps the Choice's equation box in a group whose child extent is zero: the painter skips the group and its children. */
  const inBrokenGroup = (format: ChartDocFormat) => (choice: string) => choice.replace(/<(p|xdr):sp>[\s\S]*<\/\1:sp>/, (shape: string, ns: string) => {
    const xfrm = /<a:xfrm>([\s\S]*?)<\/a:xfrm>/.exec(shape)![1]
    const nv = format === 'pptx' ? `<p:nvGrpSpPr><p:cNvPr id="50" name="g"/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>` : `<xdr:nvGrpSpPr><xdr:cNvPr id="50" name="g"/><xdr:cNvGrpSpPr/></xdr:nvGrpSpPr>`
    return `<${ns}:grpSp>${nv}<${ns}:grpSpPr><a:xfrm>${xfrm}<a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></${ns}:grpSpPr>${shape}</${ns}:grpSp>`
  })
  for (const format of ['pptx', 'xlsx'] as const) {
    it(`${format}: keeps the saved fallback, with one diagnostic`, async () => {
      const off = await paint(await open(format, [equation('eq')], inChoice(inBrokenGroup(format))), OFF)
      const on = await paint(await open(format, [equation('eq')], inChoice(inBrokenGroup(format))), ON)
      expect(off.green).toBeGreaterThan(1000)
      expect(on.green).toBe(off.green)
      expect(on.mathDiagnostics).toEqual([{ unit: 0, kind: 'math-picture-fallback', message: expect.any(String) }])
    }, PAINT_MS)
  }
})

describe('a Choice that holds a picture', () => {
  // The image walks index only the shapes that are drawn without officeMath: a picture in the Choice would draw without its image.
  /** A copy of the Fallback's picture placed in the Choice, after the equation box. */
  const withPicture = (xml: string) => {
    const picture = /<(p|xdr):pic>[\s\S]*?<\/\1:pic>/.exec(xml.replace(/<mc:Choice[^>]*>[\s\S]*?<\/mc:Choice>/, ''))![0].replace('id="2000"', 'id="60"')
    return inChoice(choice => choice.replace(/(<\/(p|xdr):sp>)/, `$1${picture}`))(xml)
  }
  /** The equation box itself filled with the Fallback's picture. */
  const pictureFilled = inChoice(choice => choice.replace('<a:prstGeom prst="rect"><a:avLst/></a:prstGeom>', '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:blipFill><a:blip r:embed="rImg1"/><a:stretch><a:fillRect/></a:stretch></a:blipFill>'))
  for (const format of ['pptx', 'xlsx'] as const) {
    for (const [name, edit] of [['a picture beside the equation box', withPicture], ['a picture-filled equation box', pictureFilled]] as const) {
      it(`${format}: ${name} keeps the saved fallback, with one diagnostic`, async () => {
        const doc = await open(format, [equation('eq')], edit)
        const [shape] = ('slides' in doc ? doc.slides[0].shapes : doc.sheets[0].drawings!) as { mathAlternate?: { choice: { image?: unknown }[] } }[]
        expect(shape.mathAlternate!.choice.some(s => s.image)).toBe(true)
        const off = await paint(await open(format, [equation('eq')], edit), OFF)
        const on = await paint(doc, ON)
        expect(off.green).toBeGreaterThan(1000)
        expect(on.green).toBe(off.green)
        expect(on.mathDiagnostics).toEqual([{ unit: 0, kind: 'math-picture-fallback', message: expect.any(String) }])
      }, PAINT_MS)
    }
  }
})
