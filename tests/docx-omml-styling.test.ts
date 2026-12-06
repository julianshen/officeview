// @vitest-environment node
/**
 * Authored equation styling from the XML: Word keeps a math run's properties in a `w:rPr` inside `m:r` (and a
 * control's in `m:ctrlPr/w:rPr`), not on the paragraph. The equation takes its colour, size and super/subscript from
 * the first such `w:rPr` in document order, and only where it is drawn as math: its linear text is untouched.
 */
import { readFileSync } from 'node:fs'
import { join } from 'node:path'
import JSZip from 'jszip'
import { createCanvas } from 'canvas'
import { beforeAll, describe, expect, it } from 'vitest'
import type { MathFont } from '@officeview/omml'
import { OfficePackage } from '../src/core/zip'
import { createMeasurer, layoutDocx, type Segment } from '../src/docx/layout'
import { loadMathFont, mathContextOf } from '../src/docx/math-font'
import { parseDocx } from '../src/docx/parse'
import type { DocxDocument } from '../src/docx/types'
import { getPaintables } from '../src/render/paint'

const NS = 'xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math" xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"'
const TYPES = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>`
const ROOT_RELS = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>`
const wr = (t: string) => `<w:r><w:t xml:space="preserve">${t}</w:t></w:r>`

/** A run property set as Word writes it inside math: the Cambria Math font plus whatever is authored. */
const rPr = (props: string) => `<w:rPr><w:rFonts w:ascii="Cambria Math" w:hAnsi="Cambria Math"/>${props}</w:rPr>`
/** A math run with its m:rPr (math properties, same local name) and then its w:rPr, as Word orders them. */
const mr = (t: string, props?: string) => `<m:r><m:rPr><m:sty m:val="p"/></m:rPr>${props === undefined ? '' : rPr(props)}<m:t>${t}</m:t></m:r>`
/** a+b over c; `ctrl` styles the fraction's control properties, `run` every math run. */
const fraction = (o: { ctrl?: string; run?: string }) =>
  `<m:oMath><m:f><m:fPr>${o.ctrl === undefined ? '' : `<m:ctrlPr>${rPr(o.ctrl)}</m:ctrlPr>`}</m:fPr><m:num>${mr('a+b', o.run)}</m:num><m:den>${mr('c', o.run)}</m:den></m:f></m:oMath>`

async function load(body: string): Promise<DocxDocument> {
  const zip = new JSZip()
  zip.file('[Content_Types].xml', TYPES)
  zip.file('_rels/.rels', ROOT_RELS)
  zip.file('word/document.xml', `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:document ${NS}><w:body>${body}</w:body></w:document>`)
  return parseDocx(await OfficePackage.load(await zip.generateAsync({ type: 'uint8array' })))
}
const fontBytes = () => new Uint8Array(readFileSync(join(process.cwd(), 'packages/omml/fonts/STIXTwoMath-Regular.otf')))
const readFont = async () => fontBytes()
const measure = () => createMeasurer(createCanvas(10, 10).getContext('2d') as unknown as CanvasRenderingContext2D)
let font: MathFont
beforeAll(async () => { font = await loadMathFont(readFont) })

/** The equation's segment, laid out with the math drawn. */
async function equationSeg(equation: string): Promise<Segment> {
  const doc = await load(`<w:p>${wr('Ratio ')}${equation}</w:p>`)
  const seg = layoutDocx(doc, measure(), { math: mathContextOf(doc, font) })[0].lines.flatMap(line => line.segs).find(s => s.math)
  expect(seg).toBeDefined()
  return seg!
}

/** The fill styles of every `fill` call when the document's first page is painted (equations are drawn with fill). */
async function paintedFills(equation: string): Promise<string[]> {
  const doc = await load(`<w:p>${wr('Ratio ')}${equation}</w:p>`)
  const pages = await getPaintables(doc, { officeMath: true, mathFont: readFont })
  const base = createCanvas(816, 1056).getContext('2d') as unknown as CanvasRenderingContext2D
  const fills: string[] = []
  const ctx = new Proxy(base as unknown as object, {
    get(target, prop) {
      const value = (target as Record<string | symbol, unknown>)[prop]
      if (typeof value !== 'function') return value
      return (...args: unknown[]) => {
        if (prop === 'fill') fills.push(String((target as CanvasRenderingContext2D).fillStyle))
        return (value as (...a: unknown[]) => unknown).apply(target, args)
      }
    },
    set(target, prop, value) { (target as Record<string | symbol, unknown>)[prop] = value; return true },
  }) as unknown as CanvasRenderingContext2D
  pages[0].paint(ctx)
  pages.dispose()
  return fills
}

describe('authored equation styling from the XML', () => {
  it('a red m:r w:rPr paints the equation red', async () => {
    const fills = await paintedFills(fraction({ run: '<w:color w:val="FF0000"/>' }))
    expect(fills.length).toBeGreaterThan(0)
    expect(fills.every(fill => fill === '#ff0000')).toBe(true)
  })

  it('an m:r w:sz sets the equation size: 20 pt is twice 10 pt', async () => {
    const big = await equationSeg(fraction({ run: '<w:sz w:val="40"/>' }))
    const small = await equationSeg(fraction({ run: '<w:sz w:val="20"/>' }))
    expect(big.math!.width / small.math!.width).toBeCloseTo(2, 6)
    expect(big.style.fontSizePt).toBe(20)
  })

  it('a superscript w:vertAlign scales the equation by 0.7', async () => {
    const raised = await equationSeg(fraction({ run: '<w:sz w:val="40"/><w:vertAlign w:val="superscript"/>' }))
    const plain = await equationSeg(fraction({ run: '<w:sz w:val="40"/>' }))
    expect(raised.math!.width / plain.math!.width).toBeCloseTo(0.7, 6)
  })

  it('a subscript at 6 pt stays 6 pt (the floor)', async () => {
    const lowered = await equationSeg(fraction({ run: '<w:sz w:val="12"/><w:vertAlign w:val="subscript"/>' }))
    const plain = await equationSeg(fraction({ run: '<w:sz w:val="12"/>' }))
    expect(lowered.math!.width).toBeCloseTo(plain.math!.width, 6)
    expect(lowered.style.fontSizePt).toBe(6)
  })

  it('control properties alone (red, 20 pt, superscript in m:ctrlPr) style the equation: red, at 14 pt', async () => {
    const probe = fraction({ ctrl: '<w:color w:val="FF0000"/><w:sz w:val="40"/><w:vertAlign w:val="superscript"/>' })
    const fills = await paintedFills(probe)
    expect(fills.length).toBeGreaterThan(0)
    expect(fills.every(fill => fill === '#ff0000')).toBe(true)
    const styled = await equationSeg(probe)
    const at14 = await equationSeg(fraction({ run: '<w:sz w:val="28"/>' }))
    expect(styled.style.fontSizePt).toBeCloseTo(14, 6)
    expect(styled.math!.width).toBeCloseTo(at14.math!.width, 6)
  })

  it('the equation\'s linear text keeps the paragraph\'s properties (flag off is stage 0)', async () => {
    const doc = await load(`<w:p>${wr('Ratio ')}${fraction({ run: '<w:color w:val="FF0000"/><w:sz w:val="40"/>' })}</w:p>`)
    const run = doc.sections[0].blocks!.flatMap(b => (b.kind === 'p' ? b.paragraph.runs : [])).find(r => r.math)!
    expect(run.color).toBeUndefined()
    expect(run.fontSizePt).toBeUndefined()
    const seg = layoutDocx(doc, measure())[0].lines.flatMap(line => line.segs).find(s => s.run === run)!
    expect(seg.math).toBeUndefined()
    expect(seg.style.fontSizePt).toBe(doc.defaultFontSizePt)
  })
})
