// @vitest-environment node
/**
 * The height of a line holding an inline equation, as Word 16.115 sets it (Times New Roman 12 pt text, STIX Two Math,
 * PDF at 288 dpi): the equation counts as a run in the math font (its hhea gap + ascender above, descender below),
 * its ink adds the font's MathLeading above and nothing below. Each case is a reference line, the equation's line and
 * a reference line; the numbers are Word's baseline distances in pt.
 *
 * The fractions and the integral with limits were captured again on 2026-12-25, at 10, 12, 24 and 48 pt (Word for
 * Mac's PDF, positions read from the file, which rounds them to 0.24 pt, so a distance can be 0.24 pt off either way).
 * Two of their first 12 pt numbers (15.25 above the bare fraction, 15.5 below the integral) were up to 0.6 pt off (issue 163).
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
/** The same markup with every run at another text size. */
const atSize = (xml: string, pt: number) => xml.split('<w:sz w:val="24"/>').join(`<w:sz w:val="${pt * 2}"/>`)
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
async function pitches(equation: string, sizePt = 12): Promise<[number, number]> {
  const body = atSize(p(t('H reference line')) + p(t('H '), `<m:oMath>${equation}</m:oMath>`, t(' H')) + p(t('H reference line')), sizePt)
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
  const fraction = frac(mr('a'), mr('b')), inParens = `<m:d><m:e>${fraction}</m:e></m:d>`
  const integral = nary('∫', mr('0'), mr('1'), mr('x'))
  const cases: Array<[string, string, number, number]> = [
    ['a plain letter', mr('x'), 14.75, 14.0],
    ['a subscript', sub(mr('x'), mr('i')), 14.75, 14.0],
    ['a superscript', sup(mr('x'), mr('2')), 14.75, 14.0],
    ['a superscript on a capital', sup(mr('H'), mr('2')), 15.0, 14.0],
    ['an integral with limits', integral, 15.84, 15.84],
    ['a fraction', fraction, 15.84, 18.24],
    ['a fraction in parentheses', inParens, 16.0, 18.25],
    ['a capital under a bar', `<m:bar><m:barPr><m:pos m:val="top"/></m:barPr><m:e>${mr('H')}</m:e></m:bar>`, 16.0, 14.25],
    ['a limit', `<m:limLow><m:e>${mr('lim')}</m:e><m:lim>${mr('x→0')}</m:lim></m:limLow>`, 14.75, 19.25],
  ]
  for (const [name, equation, above, below] of cases) {
    it(`${name}: ${above} pt down to it, ${below} pt on to the next line`, async () => {
      const [a, b] = await pitches(equation)
      near(a, above)
      near(b, below)
    }, 60_000)
  }

  const sizes: Array<[string, string, number, number, number]> = [
    ['a fraction', fraction, 10, 12.96, 15.36],
    ['a fraction', fraction, 24, 31.44, 36.48],
    ['a fraction', fraction, 48, 62.88, 73.44],
    ['a fraction in parentheses', inParens, 10, 13.2, 15.36],
    ['a fraction in parentheses', inParens, 24, 32.16, 36.72],
    ['a fraction in parentheses', inParens, 48, 64.08, 73.44],
    ['an integral with limits', integral, 10, 13.44, 13.2],
    ['an integral with limits', integral, 24, 31.92, 31.68],
    ['an integral with limits', integral, 48, 63.84, 63.6],
  ]
  for (const [name, equation, size, above, below] of sizes) {
    it(`${name} at ${size} pt: ${above} pt down to it, ${below} pt on to the next line`, async () => {
      const [a, b] = await pitches(equation, size)
      // 0.35 pt, or 1% of the text size where that is more
      near(a, above, Math.max(0.35, size / 100))
      near(b, below, Math.max(0.35, size / 100))
    }, 60_000)
  }
})
