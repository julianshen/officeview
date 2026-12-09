// @vitest-environment node
/**
 * The height of a line holding an inline equation, as Word 16.115 sets it (Times New Roman 12 pt text, STIX Two Math,
 * PDF at 288 dpi): the equation counts as a run in the math font (its hhea gap + ascender above, descender below),
 * its ink adds the font's MathLeading above and nothing below. Each case is a reference line, the equation's line and
 * a reference line; the numbers are Word's baseline distances in pt.
 */
import { readFileSync } from 'node:fs'
import { join } from 'node:path'
import { createCanvas } from 'canvas'
import JSZip from 'jszip'
import { describe, expect, it } from 'vitest'
import { OfficePackage } from '../src/core/zip'
import { createMeasurer, layoutDocx } from '../src/docx/layout'
import { loadMathFont, mathContextOf } from '../src/docx/math-font'
import { parseDocx } from '../src/docx/parse'

const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main', M = 'http://schemas.openxmlformats.org/officeDocument/2006/math'
const RPR = '<w:rPr><w:rFonts w:ascii="Times New Roman" w:hAnsi="Times New Roman" w:cs="Times New Roman"/><w:sz w:val="24"/></w:rPr>'
const PPR = `<w:pPr><w:spacing w:before="0" w:after="0" w:line="240" w:lineRule="auto"/>${RPR}</w:pPr>`
const t = (s: string) => `<w:r>${RPR}<w:t xml:space="preserve">${s}</w:t></w:r>`
const mr = (s: string) => `<m:r>${RPR}<m:t>${s}</m:t></m:r>`
const p = (...xs: string[]) => `<w:p>${PPR}${xs.join('')}</w:p>`
const frac = (n: string, d: string) => `<m:f><m:num>${n}</m:num><m:den>${d}</m:den></m:f>`
const sup = (b: string, s: string) => `<m:sSup><m:e>${b}</m:e><m:sup>${s}</m:sup></m:sSup>`
const sub = (b: string, s: string) => `<m:sSub><m:e>${b}</m:e><m:sub>${s}</m:sub></m:sSub>`
const nary = (chr: string, lo: string, hi: string, e: string) => `<m:nary><m:naryPr><m:chr m:val="${chr}"/></m:naryPr><m:sub>${lo}</m:sub><m:sup>${hi}</m:sup><m:e>${e}</m:e></m:nary>`
const TYPES = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>`
const RELS = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>`

/** Baseline distances, in pt, from the reference line to the equation's line and from it to the next reference line. */
async function pitches(equation: string): Promise<[number, number]> {
  const body = p(t('H reference line')) + p(t('H '), `<m:oMath>${equation}</m:oMath>`, t(' H')) + p(t('H reference line'))
  const zip = new JSZip()
  zip.file('[Content_Types].xml', TYPES)
  zip.file('_rels/.rels', RELS)
  zip.file('word/document.xml', `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:document xmlns:w="${W}" xmlns:m="${M}"><w:body>${body}<w:sectPr><w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/></w:sectPr></w:body></w:document>`)
  const doc = await parseDocx(await OfficePackage.load(await zip.generateAsync({ type: 'uint8array' })))
  const font = await loadMathFont(async () => new Uint8Array(readFileSync(join(process.cwd(), 'packages/omml/fonts/STIXTwoMath-Regular.otf'))))
  const lines = layoutDocx(doc, createMeasurer(createCanvas(10, 10).getContext('2d') as unknown as CanvasRenderingContext2D), { math: mathContextOf(doc, font) })[0].lines
  const [a, b, c] = lines.map(line => line.baselinePx! * 0.75)
  return [b - a, c - b]
}
const near = (ours: number, word: number, tolerance = 0.35) => expect(Math.abs(ours - word), `ours ${ours.toFixed(2)} pt, Word ${word} pt`).toBeLessThan(tolerance)

describe('a line holding an inline equation, as Word sets it', () => {
  // The last number is the tolerance in pt where it is not 0.35: the integral's and the bare fraction's own ink differs
  // from Word's by up to half a point (the equation's geometry, not the line rule).
  const cases: Array<[string, string, number, number, number?]> = [
    ['a plain letter', mr('x'), 14.75, 14.0],
    ['a subscript', sub(mr('x'), mr('i')), 14.75, 14.0],
    ['a superscript', sup(mr('x'), mr('2')), 14.75, 14.0],
    ['a superscript on a capital', sup(mr('H'), mr('2')), 15.0, 14.0],
    ['an integral with limits', nary('∫', mr('0'), mr('1'), mr('x')), 16.0, 15.5, 0.55],
    ['a fraction', frac(mr('a'), mr('b')), 15.25, 18.25, 0.55],
    ['a fraction in parentheses', `<m:d><m:e>${frac(mr('a'), mr('b'))}</m:e></m:d>`, 16.0, 18.25],
    ['a capital under a bar', `<m:bar><m:barPr><m:pos m:val="top"/></m:barPr><m:e>${mr('H')}</m:e></m:bar>`, 16.0, 14.25],
    ['a limit', `<m:limLow><m:e>${mr('lim')}</m:e><m:lim>${mr('x→0')}</m:lim></m:limLow>`, 14.75, 19.25],
  ]
  for (const [name, equation, above, below, tolerance] of cases) {
    it(`${name}: ${above} pt down to it, ${below} pt on to the next line`, async () => {
      const [a, b] = await pitches(equation)
      near(a, above, tolerance)
      near(b, below, tolerance)
    }, 60_000)
  }
})
