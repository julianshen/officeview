// @vitest-environment node
/**
 * With `officeMath`, a Word equation drawn as paths records (search, copy, screen readers) and announces to a paint
 * observer only what is drawn: a hidden n-ary limit (`m:subHide`, `m:supHide`) or radical degree (`m:degHide`) is not
 * served. Without the flag, or when the package refuses the equation and Word's linear text is shown in its place,
 * the recorded text is that linear text, hidden parts included. (Word's linear text already drops a hidden radical
 * degree; the radical here guards that the drawn reading does too.)
 */
import { readFileSync } from 'node:fs'
import { join } from 'node:path'
import JSZip from 'jszip'
import { createCanvas } from 'canvas'
import { beforeAll, describe, expect, it } from 'vitest'
import type { MathFont } from '@officeview/omml'
import { buildTextIndex, findMatches } from '../src/core/search'
import { PAINT_MATH, type PaintMathLine } from '../src/core/text-recording'
import { parseXmlOrdered } from '../src/core/xml'
import { OfficePackage } from '../src/core/zip'
import { createMeasurer, layoutDocx, renderPages, type PageLayout } from '../src/docx/layout'
import { loadMathFont, mathContextOf } from '../src/docx/math-font'
import { ommlLinearText } from '../src/docx/math-text'
import { parseDocx } from '../src/docx/parse'
import type { DocxDocument } from '../src/docx/types'

const M_NS = 'http://schemas.openxmlformats.org/officeDocument/2006/math'
const NS = `xmlns:m="${M_NS}" xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"`
const TYPES = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>`
const ROOT_RELS = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>`
const mr = (t: string) => `<m:r><m:t>${t}</m:t></m:r>`
const wr = (t: string) => `<w:r><w:t xml:space="preserve">${t}</w:t></w:r>`

/** ∑ over k with a hidden lower limit HIDLIM and a shown upper limit n. */
const NARY = `<m:nary><m:naryPr><m:chr m:val="∑"/><m:subHide m:val="1"/></m:naryPr><m:sub>${mr('HIDLIM')}</m:sub><m:sup>${mr('n')}</m:sup><m:e>${mr('VISK')}</m:e></m:nary>`
/** A square root of VISQ whose degree HIDDEG is hidden. */
const RAD = `<m:rad><m:radPr><m:degHide m:val="1"/></m:radPr><m:deg>${mr('HIDDEG')}</m:deg><m:e>${mr('VISQ')}</m:e></m:rad>`
/** An n-ary whose upper limit HIDSUP is hidden (`m:supHide` on, no val). */
const NARY_SUP = `<m:nary><m:naryPr><m:chr m:val="∫"/><m:supHide/></m:naryPr><m:sub>${mr('a')}</m:sub><m:sup>${mr('HIDSUP')}</m:sup><m:e>${mr('VISF')}</m:e></m:nary>`
/** A matrix one row past the package's limit (100 rows): the package refuses the equation holding it. */
const REFUSED = `<m:m>${`<m:mr><m:e>${mr('x')}</m:e></m:mr>`.repeat(101)}</m:m>`
const HIDDEN = ['HIDLIM', 'HIDDEG', 'HIDSUP']

async function load(body: string): Promise<DocxDocument> {
  const zip = new JSZip()
  zip.file('[Content_Types].xml', TYPES)
  zip.file('_rels/.rels', ROOT_RELS)
  zip.file('word/document.xml', `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:document ${NS}><w:body>${body}<w:sectPr><w:pgSz w:w="12240" w:h="15840"/></w:sectPr></w:body></w:document>`)
  return parseDocx(await OfficePackage.load(await zip.generateAsync({ type: 'uint8array' })))
}
const measure = () => createMeasurer(createCanvas(10, 10).getContext('2d') as unknown as CanvasRenderingContext2D)
const stage0 = (xml: string) => ommlLinearText(parseXmlOrdered(`<m:oMath xmlns:m="${M_NS}">${xml}</m:oMath>`))

let font: MathFont
beforeAll(async () => { font = await loadMathFont(async () => new Uint8Array(readFileSync(join(process.cwd(), 'packages/omml/fonts/STIXTwoMath-Regular.otf')))) })

function laid(doc: DocxDocument, officeMath: boolean): PageLayout[] {
  return layoutDocx(doc, measure(), officeMath ? { math: mathContextOf(doc, font) } : {})
}
/** The page's recorded text, line by line, as search and copy index it. */
async function recorded(pages: PageLayout[]): Promise<string[]> {
  const index = await buildTextIndex(pages.map(page => ({ spec: { widthPx: page.widthPx, heightPx: page.heightPx }, paint: (c: CanvasRenderingContext2D) => renderPages([page], c) })))
  return index.pages.flatMap(page => page.lines.map(line => line.text))
}
/** The text each drawn equation line announced to a paint observer. */
function announced(pages: PageLayout[]): string[] {
  const ctx = createCanvas(2000, 2000).getContext('2d') as unknown as CanvasRenderingContext2D & Record<symbol, unknown>
  const lines: string[] = []
  ctx[PAINT_MATH] = (line: PaintMathLine, draw: () => void) => { lines.push(line.text); draw() }
  renderPages(pages, ctx)
  return lines
}

describe('a Word equation drawn as paths records only what is drawn', () => {
  it('an inline n-ary with a hidden lower limit and a radical with a hidden degree', async () => {
    const doc = await load(`<w:p>${wr('Sum ')}<m:oMath>${NARY}</m:oMath>${wr(' root ')}<m:oMath>${RAD}</m:oMath>${wr(' int ')}<m:oMath>${NARY_SUP}</m:oMath></w:p>`)
    const pages = laid(doc, true)
    expect(pages[0].diagnostics ?? []).not.toContain('math-linear-fallback')
    const text = (await recorded(pages)).join('\n')
    for (const hidden of HIDDEN) expect(text).not.toContain(hidden)
    expect(text).toContain('∑^n VISK')
    expect(text).toContain('√(VISQ)')
    expect(text).toContain('∫_a VISF')
    const index = await buildTextIndex(pages.map(page => ({ spec: { widthPx: page.widthPx, heightPx: page.heightPx }, paint: (c: CanvasRenderingContext2D) => renderPages([page], c) })))
    expect(findMatches(index, 'HIDLIM').length).toBe(0)
    expect(findMatches(index, 'VISK').length).toBe(1)
    const told = announced(pages)
    expect(told).toEqual(['∑^n VISK', '√(VISQ)', '∫_a VISF'])
  })

  it('a display oMathPara of two equations records each, per equation, without its hidden parts', async () => {
    const doc = await load(`<w:p><m:oMathPara><m:oMath>${NARY}</m:oMath><m:oMath>${RAD}</m:oMath></m:oMathPara></w:p>`)
    const pages = laid(doc, true)
    expect(pages[0].diagnostics ?? []).not.toContain('math-linear-fallback')
    const lines = await recorded(pages)
    expect(lines.join('\n')).not.toMatch(/HIDLIM|HIDDEG/)
    expect(lines).toContain('∑^n VISK')
    expect(lines).toContain('√(VISQ)')
    expect(announced(pages)).toEqual(['∑^n VISK', '√(VISQ)'])
  })
})

describe('Word linear text is recorded unchanged where it is what is shown', () => {
  it('officeMath off: the stage 0 linear text, hidden parts included', async () => {
    const doc = await load(`<w:p>${wr('Sum ')}<m:oMath>${NARY}</m:oMath>${wr(' root ')}<m:oMath>${RAD}</m:oMath></w:p>`)
    const text = (await recorded(laid(doc, false))).join('\n')
    expect(text).toBe(`Sum ${stage0(NARY)} root ${stage0(RAD)}`)
    expect(text).toContain('HIDLIM')
  })

  it('officeMath on but the equation refused (math-linear-fallback): its linear text, hidden limit included', async () => {
    const doc = await load(`<w:p>${wr('Sum ')}<m:oMath>${NARY}${REFUSED}</m:oMath></w:p>`)
    const pages = laid(doc, true)
    expect(pages[0].diagnostics).toContain('math-linear-fallback')
    const text = (await recorded(pages)).join('\n')
    expect(stage0(NARY)).toBe('∑_(HIDLIM)^n VISK')
    expect(text).toContain('∑_(HIDLIM)^n')
    expect(announced(pages)).toEqual([])
  })
})

describe('a Word equation drawn as paths keeps the letters its author chose', () => {
  it('x∈ℝ records ℝ, not R', async () => {
    const doc = await load(`<w:p>${wr('Domain ')}<m:oMath>${mr('x∈ℝ')}</m:oMath></w:p>`)
    const pages = laid(doc, true)
    expect(pages[0].diagnostics ?? []).not.toContain('math-linear-fallback')
    expect((await recorded(pages)).join('\n')).toContain('x∈ℝ')
    expect(announced(pages)).toEqual(['x∈ℝ'])
  })
})
