// @vitest-environment node
import { createHash } from 'node:crypto'
import { readFileSync } from 'node:fs'
import { join } from 'node:path'
import JSZip from 'jszip'
import { describe, expect, it } from 'vitest'
import { OfficePackage } from '../src/core/zip'
import { drawingPartContext } from '../src/drawing/parts'
import { parsePptx } from '../src/pptx/parse'
import type { PptxShape } from '../src/pptx/types'
import { buildChartDocument, type ChartDocFormat, type ChartDocObject } from '../src/testdata/chart-gallery'
import { parseXlsx } from '../src/xlsx/parse'

/** A 1x1 PNG: the saved picture the equation alternates fall back to. */
const PNG = Uint8Array.from(Buffer.from('iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNkYPhfDwAChwGA60e6kgAAAABJRU5ErkJggg==', 'base64'))
const equation = (name: string, fallback = true): ChartDocObject => ({ name, choice: 'omml', fallback: fallback ? PNG : undefined })

async function open(format: ChartDocFormat, objects: ChartDocObject[], edit?: (xml: string) => string) {
  let bytes = await buildChartDocument(format, objects)
  if (edit) {
    const zip = await JSZip.loadAsync(bytes)
    const part = format === 'pptx' ? 'ppt/slides/slide1.xml' : 'xl/drawings/drawing1.xml'
    zip.file(part, edit(await zip.file(part)!.async('string')))
    bytes = await zip.generateAsync({ type: 'uint8array' })
  }
  const pkg = await OfficePackage.load(bytes)
  const doc = format === 'pptx' ? await parsePptx(pkg) : await parseXlsx(pkg)
  return { pkg, doc }
}
const pptx = async (objects: ChartDocObject[], edit?: (xml: string) => string) => { const { pkg, doc } = await open('pptx', objects, edit); return { pkg, doc: doc as Awaited<ReturnType<typeof parsePptx>> } }
const xlsx = async (objects: ChartDocObject[], edit?: (xml: string) => string) => { const { pkg, doc } = await open('xlsx', objects, edit); return { pkg, doc: doc as Awaited<ReturnType<typeof parseXlsx>> } }

/** Everything the parse produced and the drawing context it left behind, without the kept Choice (and the workbook's wall-clock reading and machine time zone). */
function digestWithoutAlternate(pkg: OfficePackage, doc: unknown): string {
  const context = drawingPartContext(pkg)
  const json = JSON.stringify({ doc, context: { nodes: context.nodes, diagnostics: context.diagnostics, coverage: context.coverage } },
    (key, value) => key === 'mathAlternate' || key === 'epochNowMs' || key === 'timeZone' ? undefined : value instanceof Uint8Array ? `bytes:${value.length}` : value)
  return createHash('sha256').update(json).digest('hex')
}
/** Digests of what the parsers produced for these documents before the Choice was kept (generated from the code at b5b96bfa; the workbook digests were regenerated at 16177958 once `timeZone` was left out, which changes nothing else since that output equalled b5b96bfa's under the local zone). */
const BEFORE = {
  pptxWithFallback: 'bafc0fa6f2f3c2d037e0519ef17f98fd4ad81929b96318b4ecc6b3ac9f175c31',
  pptxWithoutFallback: '23f52994c2d69146a4cd0d3c6b775f80ed6ed253c5699d54de8c6f3e9756b4ad',
  xlsxWithFallback: '9f9e312f3233eaf4d233b17b9eac6257dab03fb666466d096720100292aeb6db',
  xlsxWithoutFallback: '83c62c539f68961c0ef6f0380ffd981297d5ac3af7211338f2267413992a9c07',
}

const firstRun = (shape: PptxShape) => shape.textBody!.paragraphs[0].runs[0]

describe('the equation Choice kept beside the saved picture', () => {
  it('keeps the parsed Choice on the PowerPoint fallback picture', async () => {
    const { doc } = await pptx([equation('eq')])
    const [picture, ...rest] = doc.slides[0].shapes
    expect(rest).toEqual([])
    expect(picture.source).toMatchObject({ element: 'pic', representation: 'fallback', feature: 'OMML' })
    const alternate = picture.mathAlternate!
    expect(alternate.fallbackCount).toBe(1)
    expect(alternate.choice).toHaveLength(1)
    const box = alternate.choice[0]
    expect(box.source).toMatchObject({ element: 'sp', representation: 'choice' })
    expect(box.textBody!.paragraphs).toHaveLength(1)
    expect(firstRun(box).math?.name).toBe('oMathPara')
    expect(firstRun(box).text).toBe('E=mc^2')
  })

  it('keeps the parsed Choice on the Excel fallback picture', async () => {
    const { doc } = await xlsx([equation('eq')])
    const [picture, ...rest] = doc.sheets[0].drawings!
    expect(rest).toEqual([])
    expect(picture.source).toMatchObject({ element: 'pic', representation: 'fallback' })
    const alternate = picture.mathAlternate!
    expect(alternate.fallbackCount).toBe(1)
    expect(alternate.choice).toHaveLength(1)
    const box = alternate.choice[0]
    expect(box.source).toMatchObject({ element: 'sp', representation: 'choice' })
    expect(box.textBody!.paragraphs[0].runs[0].math?.name).toBe('oMathPara')
    expect(box.textBody!.paragraphs[0].runs[0].text).toBe('E=mc^2')
  })

  it('places the Excel Choice where the anchor places its picture', async () => {
    const { doc } = await xlsx([equation('eq')])
    const [picture] = doc.sheets[0].drawings!
    const [box] = picture.mathAlternate!.choice
    expect([box.xEmu, box.yEmu, box.widthEmu, box.heightEmu]).toEqual([picture.xEmu, picture.yEmu, picture.widthEmu, picture.heightEmu])
  })

  it('leaves everything else as it was', async () => {
    const withFallback = [equation('eq')], without = [equation('eq', false)]
    const results = {
      pptxWithFallback: await pptx(withFallback), pptxWithoutFallback: await pptx(without),
      xlsxWithFallback: await xlsx(withFallback), xlsxWithoutFallback: await xlsx(without),
    }
    for (const [name, { pkg, doc }] of Object.entries(results)) expect(digestWithoutAlternate(pkg, doc), name).toBe(BEFORE[name as keyof typeof BEFORE])
    // The Choice is read on the side: it adds no diagnostic, coverage entry or node charge of its own.
    for (const { pkg } of [results.pptxWithFallback, results.xlsxWithFallback]) {
      const context = drawingPartContext(pkg)
      expect(context.nodes).toBe(1)
      expect(context.diagnostics).toEqual([])
      expect(context.coverage).toEqual({ loaded: 0, repeated: 0, fallbacks: 0 })
    }
    expect(results.pptxWithFallback.doc.slides[0].diagnostics!.map(d => d.kind)).toEqual(['fallback-representation'])
    expect(results.pptxWithFallback.doc.drawingCoverage!.map(entry => entry.treePath)).toEqual(['spTree/AlternateContent[2]', 'spTree/AlternateContent[2]/fallback/pic[0]'])
    expect(results.xlsxWithFallback.doc.sheets[0].drawingCoverage!.map(entry => entry.treePath)).toEqual(['absoluteAnchor[0]/AlternateContent[0]/pic[0]'])
  })

  it('adds nothing without a Fallback', async () => {
    const p = await pptx([equation('eq', false)])
    expect(p.doc.slides[0].shapes).toEqual([])
    expect(p.doc.slides[0].diagnostics).toMatchObject([{ kind: 'missing-representation', feature: 'OMML' }])
    const x = await xlsx([equation('eq', false)])
    expect(x.doc.sheets[0].drawings).toBeUndefined()
  })

  it('adds nothing for a Choice that is not an equation', async () => {
    const p = await pptx([{ name: 'model', choice: 'model3D', fallback: PNG }])
    expect(p.doc.slides[0].shapes).toHaveLength(1)
    expect(p.doc.slides[0].shapes[0].mathAlternate).toBeUndefined()
    const x = await xlsx([{ name: 'model', choice: 'model3D', fallback: PNG }])
    expect(x.doc.sheets[0].drawings).toHaveLength(1)
    expect(x.doc.sheets[0].drawings![0].mathAlternate).toBeUndefined()
  })

  it('gives each equation alternate its own Choice, on its first picture only', async () => {
    // The first alternate's Fallback holds two pictures.
    const twice = (xml: string) => xml.replace(/<mc:Fallback>(<p:pic>.*?<\/p:pic>)<\/mc:Fallback>/s, (_, pic: string) => `<mc:Fallback>${pic}${pic.replace('id="2000"', 'id="2100"')}</mc:Fallback>`)
    const { doc } = await pptx([equation('first'), equation('second')], twice)
    const shapes = doc.slides[0].shapes
    expect(shapes.map(shape => shape.source?.name)).toEqual(['first fallback', 'first fallback', 'second fallback'])
    expect(shapes.map(shape => shape.mathAlternate?.fallbackCount)).toEqual([2, undefined, 1])
    expect(shapes[0].mathAlternate!.choice[0].source?.name).toBe('first')
    expect(shapes[2].mathAlternate!.choice[0].source?.name).toBe('second')
  })
})

describe('the Office-authored files', () => {
  const load = (name: string) => OfficePackage.load(new Uint8Array(readFileSync(join(process.cwd(), 'tests/fixtures/omml-office', name))))

  it('reads the Office-authored files', async () => {
    const slide = (await parsePptx(await load('slide-equations.pptx'))).slides[0].shapes
    const pictures = slide.filter(shape => shape.mathAlternate)
    expect(pictures).toHaveLength(3)
    for (const picture of pictures) {
      expect(picture.source).toMatchObject({ representation: 'fallback', feature: 'OMML' })
      expect(picture.mathAlternate!.choice).toHaveLength(1)
      expect(picture.mathAlternate!.choice[0].source).toMatchObject({ element: 'sp', representation: 'choice' })
    }
    expect(pictures.map(p => p.mathAlternate!.choice[0].source?.name)).toEqual(['boxA', 'boxB', 'boxC'])

    // Excel saves the linear text, not a picture, as the Fallback: the Choice is kept on each of those text shapes.
    const drawings = (await parseXlsx(await load('drawing-equations.xlsx'))).sheets[0].drawings ?? []
    const fallbacks = drawings.filter(shape => shape.mathAlternate)
    expect(fallbacks).toHaveLength(3)
    for (const shape of fallbacks) {
      expect(shape.source).toMatchObject({ representation: 'fallback' })
      expect(shape.textBody?.paragraphs.flatMap(p => p.runs).some(r => r.text.length > 0)).toBe(true)
      expect(shape.mathAlternate!.choice).toHaveLength(1)
      expect(shape.mathAlternate!.choice[0].textBody!.paragraphs.flatMap(p => p.runs).some(r => r.math)).toBe(true)
    }
    expect(fallbacks.map(s => s.mathAlternate!.choice[0].source?.name)).toEqual(['boxA', 'boxB', 'boxC'])
  })
})
