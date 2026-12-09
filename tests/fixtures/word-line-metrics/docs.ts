/**
 * The documents behind `measurements.json`: one case per page in Word, each starting at the 720-twip top margin.
 * Every line is capital H words, so a line's ink ends on its baseline. `scripts/word-line-metrics/capture.ts` builds
 * them into one .docx for Word; the fixture test lays out each case's body on its own.
 */
export interface LineCase {
  name: string
  font: string
  sizePt: number
  rule: 'auto' | 'atLeast' | 'exact'
  line: number
  /** The case's paragraphs (`w:p` elements), without a page break. */
  body: string
}

export const W_NS = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'
export const TOP_MARGIN_TWIPS = 720
const WORDS = Array.from({ length: 50 }, () => 'HHHH').join(' ')

const rPr = (font: string, sizePt: number) =>
  `<w:rPr><w:rFonts w:ascii="${font}" w:hAnsi="${font}" w:cs="${font}" w:eastAsia="${font}"/><w:sz w:val="${sizePt * 2}"/><w:szCs w:val="${sizePt * 2}"/></w:rPr>`
const pPr = (rule: LineCase['rule'], line: number, mark: string) =>
  `<w:pPr><w:spacing w:before="0" w:after="0" w:line="${line}" w:lineRule="${rule}"/>${mark}</w:pPr>`
const run = (font: string, sizePt: number, text: string) => `<w:r>${rPr(font, sizePt)}<w:t xml:space="preserve">${text}</w:t></w:r>`
const para = (font: string, sizePt: number, rule: LineCase['rule'], line: number, text: string) =>
  `<w:p>${pPr(rule, line, rPr(font, sizePt))}${run(font, sizePt, text)}</w:p>`

const simple = (name: string, font: string, rule: LineCase['rule'], line: number): LineCase =>
  ({ name, font, sizePt: 12, rule, line, body: para(font, 12, rule, line, WORDS) })

export const LINE_CASES: LineCase[] = [
  ...['Times New Roman', 'Arial', 'Calibri', 'Cambria', 'Georgia', 'Aptos', 'Courier New'].map(f =>
    simple(`single-${f.toLowerCase().replace(/ /g, '-')}`, f, 'auto', 240)),
  simple('auto-115', 'Calibri', 'auto', 276),
  simple('auto-150', 'Calibri', 'auto', 360),
  simple('auto-200', 'Calibri', 'auto', 480),
  simple('atleast-low', 'Calibri', 'atLeast', 200),
  simple('atleast-high', 'Calibri', 'atLeast', 480),
  {
    name: 'mixed', font: 'Times New Roman', sizePt: 12, rule: 'auto', line: 240,
    body: `<w:p>${pPr('auto', 240, rPr('Times New Roman', 12))}${run('Calibri', 12, 'HHHH ')}${run('Times New Roman', 12, WORDS)}</w:p>`,
  },
  {
    name: 'empty-mark', font: 'Times New Roman', sizePt: 12, rule: 'auto', line: 240,
    body: para('Times New Roman', 12, 'auto', 240, 'HHHH')
      + `<w:p>${pPr('auto', 240, rPr('Calibri', 20))}</w:p>`
      + para('Times New Roman', 12, 'auto', 240, 'HHHH'),
  },
]

const SECT = `<w:sectPr><w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="${TOP_MARGIN_TWIPS}" w:right="1440" w:bottom="720" w:left="1440" w:header="360" w:footer="360" w:gutter="0"/></w:sectPr>`

/** A document.xml holding the given cases, each after the first on a new page. */
export function documentXml(cases: LineCase[]): string {
  const body = cases.map((c, i) => i === 0 ? c.body : c.body.replace('<w:pPr>', '<w:pPr><w:pageBreakBefore/>')).join('')
  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:document xmlns:w="${W_NS}"><w:body>${body}${SECT}</w:body></w:document>`
}
