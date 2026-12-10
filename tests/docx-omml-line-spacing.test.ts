// @vitest-environment node
import { readFileSync } from 'node:fs'
import { join } from 'node:path'
import JSZip from 'jszip'
import { createCanvas } from 'canvas'
import { beforeAll, describe, expect, it } from 'vitest'
import type { MathFont } from '@officeview/omml'
import { OfficePackage } from '../src/core/zip'
import { createMeasurer, layoutDocx, type LineBox } from '../src/docx/layout'
import { loadMathFont, mathContextOf } from '../src/docx/math-font'
import { parseDocx } from '../src/docx/parse'

const NS = 'xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math" xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"'
const TYPES = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>`
const ROOT_RELS = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>`
const wr = (t: string) => `<w:r><w:t xml:space="preserve">${t}</w:t></w:r>`
const mr = (t: string) => `<m:r><m:t>${t}</m:t></m:r>`
const SUM = `<m:oMath><m:nary><m:naryPr><m:chr m:val="∑"/></m:naryPr><m:sub>${mr('i=1')}</m:sub><m:sup>${mr('n')}</m:sup><m:e>${mr('i')}</m:e></m:nary></m:oMath>`
const INTEGRAL = `<m:oMath><m:nary><m:naryPr/><m:sub>${mr('0')}</m:sub><m:sup>${mr('1')}</m:sup><m:e>${mr('f(x)dx')}</m:e></m:nary></m:oMath>`

async function load(body: string) {
  const zip = new JSZip()
  zip.file('[Content_Types].xml', TYPES)
  zip.file('_rels/.rels', ROOT_RELS)
  zip.file('word/document.xml', `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:document ${NS}><w:body>${body}</w:body></w:document>`)
  return parseDocx(await OfficePackage.load(await zip.generateAsync({ type: 'uint8array' })))
}
const measure = () => createMeasurer(createCanvas(10, 10).getContext('2d') as unknown as CanvasRenderingContext2D)
let font: MathFont
beforeAll(async () => { font = await loadMathFont(async () => new Uint8Array(readFileSync(join(process.cwd(), 'packages/omml/fonts/STIXTwoMath-Regular.otf')))) })
async function linesOf(body: string): Promise<LineBox[]> {
  const doc = await load(body)
  return layoutDocx(doc, measure(), { math: mathContextOf(doc, font) })[0].lines
}
const mathOf = (line: LineBox) => line.segs.find(seg => seg.math)!.math!
const inkTop = (line: LineBox) => line.baselinePx! - mathOf(line).ascent
const inkBottom = (line: LineBox) => line.baselinePx! + mathOf(line).descent

describe('a line holding tall math keeps the text leading', () => {
  it('a sum with limits above an integral with limits: at least 1 px between their ink', async () => {
    const lines = await linesOf(`<w:p>${wr('Equation 4: ')}${SUM}</w:p><w:p>${wr('Equation 5: ')}${INTEGRAL}</w:p>`)
    expect(lines.length).toBe(2)
    expect(inkTop(lines[1]) - inkBottom(lines[0])).toBeGreaterThanOrEqual(1)
  })

  it('a sum with limits above a plain text line: the lower limit stays inside its own line', async () => {
    // Word keeps nothing clear below an equation's ink (docx-omml-line-word.test.ts): the next line's own leading
    // separates them.
    const lines = await linesOf(`<w:p>${wr('Equation 4: ')}${SUM}</w:p><w:p>${wr('next')}</w:p>`)
    expect(lines[1].yPx - inkBottom(lines[0])).toBeGreaterThanOrEqual(-1e-9)
  })

  it('an equation that fits the text line makes it the math font\'s line where that is taller, and no more', async () => {
    // Word counts the equation as a run in the math font: STIX Two Math's line gap + ascender (1.012 em) stands above
    // Calibri's (0.952 em); its descender (0.238 em) does not reach below Calibri's (0.269 em).
    const [plain] = await linesOf(`<w:p>${wr('Area x+1 m')}</w:p>`)
    const [withMath] = await linesOf(`<w:p>${wr('Area ')}<m:oMath>${mr('x+1')}</m:oMath>${wr(' m')}</w:p>`)
    const sizePx = withMath.segs[0].style.fontSizePt * (96 / 72)
    expect(withMath.heightPx - plain.heightPx).toBeCloseTo(((250 + 762) / 1000 - 1950 / 2048) * sizePx, 6)
  })

  it('exact line spacing keeps its height', async () => {
    const lines = await linesOf(`<w:p><w:pPr><w:spacing w:line="360" w:lineRule="exact"/></w:pPr>${wr('Equation 4: ')}${SUM}</w:p>`)
    expect(lines[0].heightPx).toBeCloseTo(360 / 15, 6)
  })
})

describe('a line holding only an equation follows the paragraph\'s line spacing', () => {
  const only = (spacing = '') => `<w:p>${spacing ? `<w:pPr><w:spacing ${spacing}/></w:pPr>` : ''}<m:oMath>${mr('x')}</m:oMath></w:p>`

  it('double spacing doubles the math font\'s line', async () => {
    const [single] = await linesOf(only())
    const [double] = await linesOf(only('w:line="480" w:lineRule="auto"'))
    expect(single.heightPx).toBeGreaterThan(0)
    expect(double.heightPx).toBeCloseTo(2 * single.heightPx, 6)
  })

  it('an atLeast minimum taller than the line is met', async () => {
    const [line] = await linesOf(only('w:line="720" w:lineRule="atLeast"'))
    expect(line.heightPx).toBeCloseTo(720 / 15, 6)
  })
})
