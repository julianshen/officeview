/**
 * Issue #259: five of Word's layout rules, each on unless the paragraph or its style turns it off. Chinese characters
 * measure one em and the rest half an em, so nothing depends on the fonts installed.
 */
import { describe, expect, it } from 'vitest'
import JSZip from 'jszip'
import { OfficePackage } from '../src/core/zip'
import { layoutDocx, type LineBox, type MeasureFn, type PageLayout } from '../src/docx/layout'
import { parseDocx } from '../src/docx/parse'
import { autoSpaceBetween, breaksBetween, endsWithHangingMark } from '../src/docx/east-asian'
import { lineMetrics, singleLineHeightPx } from '../src/docx/line-metrics'

const measure = ((text: string, style: { fontSizePt: number }) =>
  [...text].reduce((w, ch) => w + (ch >= '\u2e80' ? 1 : 0.5), 0) * style.fontSizePt * 96 / 72) as MeasureFn

const NS = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"'
const REL = 'http://schemas.openxmlformats.org/package/2006/relationships'
const OFFICE = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
/** A 12 pt paragraph; `pPr` is its paragraph properties, `font` its East Asian font. */
const p = (text: string, pPr = '', font = 'PMingLiU') =>
  `<w:p><w:pPr>${pPr}</w:pPr><w:r><w:rPr><w:rFonts w:ascii="Times New Roman" w:hAnsi="Times New Roman" w:eastAsia="${font}"/><w:sz w:val="24"/></w:rPr><w:t xml:space="preserve">${text}</w:t></w:r></w:p>`

/** Room for `em` characters of 12 pt across and `heightPt` down, inside margins of an inch. */
async function lay(body: string, em: number, heightPt = 600, styles?: string): Promise<PageLayout[]> {
  const zip = new JSZip()
  zip.file('[Content_Types].xml', `<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>`)
  zip.file('_rels/.rels', `<Relationships xmlns="${REL}"><Relationship Id="rId1" Type="${OFFICE}/officeDocument" Target="word/document.xml"/></Relationships>`)
  if (styles) {
    zip.file('word/_rels/document.xml.rels', `<Relationships xmlns="${REL}"><Relationship Id="rId1" Type="${OFFICE}/styles" Target="styles.xml"/></Relationships>`)
    zip.file('word/styles.xml', `<w:styles ${NS}>${styles}</w:styles>`)
  }
  zip.file('word/document.xml', `<w:document ${NS}><w:body>${body}<w:sectPr><w:pgSz w:w="${em * 240 + 2880}" w:h="${heightPt * 20 + 2880}"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="0" w:footer="0" w:gutter="0"/></w:sectPr></w:body></w:document>`)
  return layoutDocx(await parseDocx(await OfficePackage.load(await zip.generateAsync({ type: 'uint8array' }))), measure)
}
const text = (line: LineBox) => line.segs.map(s => s.text).join('')
const pt = (px: number) => +(px * 0.75).toFixed(2)
const lines = (pages: PageLayout[]) => pages.flatMap(page => page.lines.map(l => `${text(l)}|${pt(l.widthPx)}`))
const off = (name: string) => `<w:${name} w:val="0"/>`
const on = (name: string) => `<w:${name}/>`

describe('1. w:kinsoku: a line of Chinese text ends between characters', () => {
  const sentence = '春天的早上我們在河邊散步看見許多小鳥。'
  it('breaks at the margin, and the closing mark stays with the character before it', async () => {
    for (const pPr of ['', on('kinsoku')]) expect(lines(await lay(p(sentence, pPr), 10))).toEqual(['春天的早上我們在河邊|120', '散步看見許多小鳥。|108'])
  })

  it('a mark that may not start a line takes the character before it along; one that may not end a line goes to the next', async () => {
    // no hanging, so the rule alone decides
    const plain = off('overflowPunct')
    expect(lines(await lay(p('春天的早上我們在河邊。天氣很好。', plain), 10))).toEqual(['春天的早上我們在河|108', '邊。天氣很好。|84'])
    expect(lines(await lay(p('春天的早上我們在河「邊」好。', plain), 10))).toEqual(['春天的早上我們在河|108', '「邊」好。|60'])
  })

  it('off: the marks break like any other character', async () => {
    const pPr = off('kinsoku') + off('overflowPunct')
    expect(lines(await lay(p('春天的早上我們在河邊。天氣很好。', pPr), 10))).toEqual(['春天的早上我們在河邊|120', '。天氣很好。|72'])
    expect(lines(await lay(p('春天的早上我們在河「邊」好。', pPr), 10))).toEqual(['春天的早上我們在河「|120', '邊」好。|48'])
  })

  it('Latin words still break only at spaces, and Korean is left as it was', async () => {
    expect(lines(await lay(p('abcdefghijklmnopqrstuvwxyz'), 5))).toEqual(['abcdefghijklmnopqrstuvwxyz|156'])
    expect(lines(await lay(p('한국어한국어한국어한국어'), 5))).toEqual(['한국어한국어한국어한국어|144'])
  })

  it('a line of Chinese is one painted piece whose range covers its text, and a character outside the BMP is not split', async () => {
    const [first, second] = (await lay(p('春天的早上我們在河邊散步看見許多小鳥。'), 10))[0].lines
    expect(first.segs.map(s => [s.text, s.logical?.start, s.logical?.end])).toEqual([['春天的早上我們在河邊', 0, 10]])
    expect(second.segs.map(s => [s.text, s.logical?.start, s.logical?.end])).toEqual([['散步看見許多小鳥。', 10, 19]])
    const rare = (await lay(p('春天的早上我們在河\u{20000}\u{20001}好'), 10))[0].lines
    expect(rare.map(text)).toEqual(['春天的早上我們在河\u{20000}', '\u{20001}好'])
  })

  it('breakable between East Asian text and anything else, either way round', () => {
    expect([breaksBetween(0x6625, 0x5929, true), breaksBetween(0x6625, 0x41, true), breaksBetween(0x41, 0x6625, true), breaksBetween(0x41, 0x42, true)]).toEqual([true, true, true, false])
    expect([breaksBetween(0x6625, 0x3002, true), breaksBetween(0x300c, 0x6625, true), breaksBetween(0x6625, 0x2c, true)]).toEqual([false, false, false])
    expect([breaksBetween(0x6625, 0x3002, false), breaksBetween(0x300c, 0x6625, false)]).toEqual([true, true])
  })
})

describe('2. East Asian fonts: a single line is 1.3 × (ascender + descender)', () => {
  const style = (fontFamily: string, fontSizePt = 12) => ({ fontFamily, fontSizePt, bold: false, italic: false })
  it('PMingLiU 12 pt is 15.6 pt, Microsoft JhengHei 14 pt 24.2 pt, under every name of the font', () => {
    expect(pt(singleLineHeightPx(style('PMingLiU')))).toBe(15.6)
    expect(pt(singleLineHeightPx(style('新細明體')))).toBe(15.6)
    expect(pt(singleLineHeightPx(style('Microsoft JhengHei', 14)))).toBeCloseTo(24.21, 2)
    for (const name of ['MingLiU', 'SimSun', 'Microsoft YaHei', 'MS Gothic', 'MS Mincho']) {
      const m = lineMetrics(style(name))
      expect((m.gap + m.ascent + m.descent) / (m.ascent + m.descent - m.gap), name).toBeCloseTo(1.3, 6)
    }
  })

  it('half of the extra is above the text, and a Latin font keeps its own line gap', () => {
    const m = lineMetrics(style('PMingLiU'))
    // 12 pt = 16 px: ascender 820/1024, descender 204/1024, extra 0.3 em split evenly
    expect([m.gap, m.ascent, m.descent].map(v => +v.toFixed(3))).toEqual([2.4, 12.813, 5.588])
    expect(pt(singleLineHeightPx(style('Times New Roman')))).toBeCloseTo(13.8, 1)
  })

  it('the pitch of laid-out lines: 15.6 pt single, 23.4 pt at 1.5 lines', async () => {
    const pitch = async (pPr: string) => { const l = (await lay(p('春天', pPr) + p('夏天', pPr), 10))[0].lines; return pt(l[1].yPx - l[0].yPx) }
    expect(await pitch('')).toBe(15.6)
    expect(await pitch('<w:spacing w:line="360" w:lineRule="auto"/>')).toBe(23.4)
  })
})

describe('3. w:overflowPunct: one closing mark may stand past the right margin', () => {
  const sample = '春天的早上我們在河邊。天氣很好。'
  it('on and not set: the mark hangs', async () => {
    for (const pPr of ['', on('overflowPunct')]) expect(lines(await lay(p(sample, pPr), 10))).toEqual(['春天的早上我們在河邊。|132', '天氣很好。|60'])
  })

  it('off: the mark takes the character before it to the next line', async () => {
    expect(lines(await lay(p(sample, off('overflowPunct')), 10))).toEqual(['春天的早上我們在河|108', '邊。天氣很好。|84'])
  })

  it('only one mark hangs, and only an East Asian one', async () => {
    expect(lines(await lay(p('春天的早上我們在河邊。」好'), 10))).toEqual(['春天的早上我們在河|108', '邊。」好|48'])
    expect(lines(await lay(p('春天的早上我們在河邊.好'), 10))).toEqual(['春天的早上我們在河|108', '邊.好|30'])
    expect([endsWithHangingMark('邊。'), endsWithHangingMark('邊.'), endsWithHangingMark('')]).toEqual([true, false, false])
  })

  it('a mark in a run of its own hangs too', async () => {
    const run = (t: string) => `<w:r><w:rPr><w:rFonts w:eastAsia="PMingLiU"/><w:sz w:val="24"/></w:rPr><w:t>${t}</w:t></w:r>`
    expect(lines(await lay(`<w:p>${run('春天的早上我們在河邊')}${run('。')}${run('天氣很好。')}</w:p>`, 10))).toEqual(['春天的早上我們在河邊。|132', '天氣很好。|60'])
  })

  it('right-aligned and centred lines set the text before the mark to the margin', async () => {
    // the line box is 132 pt in a 120 pt column: flush right leaves the mark outside the margin
    const right = (await lay(p(sample, '<w:jc w:val="right"/>'), 10))[0].lines[0]
    expect([pt(right.widthPx), pt(right.contentWidthPx), pt(right.hangPx ?? 0), right.align]).toEqual([132, 120, 12, 'right'])
    // a line that fits has nothing hanging
    expect((await lay(p('天氣很好。', '<w:jc w:val="right"/>'), 10))[0].lines[0].hangPx).toBeUndefined()
    // justified: the text reaches the margin and the mark stands after it
    const justified = (await lay(p('春天 的早上我們在河邊。天氣很好。', '<w:jc w:val="both"/>'), 10.5))[0].lines[0]
    expect([pt(justified.widthPx), pt(justified.hangPx ?? 0), pt(justified.segs.at(-1)!.penOffset! + justified.segs.at(-1)!.widthPx)]).toEqual([138, 12, 138])
  })
})

describe('4. w:autoSpaceDE and w:autoSpaceDN: a quarter em between Chinese and Latin letters or digits', () => {
  const pens = async (sample: string, pPr = '', em = 20) => (await lay(p(sample, pPr), em))[0].lines.map(l => l.segs.map(s => [s.text, pt(s.penOffset ?? 0)]))
  it('on and not set: 3 pt at 12 pt on each side of the word and of the number', async () => {
    for (const pPr of ['', on('autoSpaceDE') + on('autoSpaceDN')]) expect(await pens('共有Apple和12個', pPr)).toEqual([[['共有', 0], ['Apple', 27], ['和', 60], ['12', 75], ['個', 90]]])
  })

  it('each setting alone, and both off', async () => {
    expect(await pens('共有Apple和12個', off('autoSpaceDN'))).toEqual([[['共有', 0], ['Apple', 27], ['和', 60], ['12', 72], ['個', 84]]])
    expect(await pens('共有Apple和12個', off('autoSpaceDE'))).toEqual([[['共有', 0], ['Apple', 24], ['和', 54], ['12', 69], ['個', 84]]])
    expect(await pens('共有Apple和12個', off('autoSpaceDE') + off('autoSpaceDN'))).toEqual([[['共有', 0], ['Apple', 24], ['和', 54], ['12', 66], ['個', 78]]])
  })

  it('none beside a space or a mark, and none at the start of a line', async () => {
    expect(await pens('共有 Apple，和（12）個')).toEqual([[['共有', 0], [' ', 24], ['Apple，', 30], ['和', 72], ['（12）', 84], ['個', 120]]])
    // "Apple" does not fit after 共有 with its gap (24 + 3 + 30 > 54), and starts the next line at the margin
    expect(await pens('共有Apple和', '', 4.5)).toEqual([[['共有', 0]], [['Apple', 0], ['和', 33]]])
    expect([autoSpaceBetween(0x6709, 0x41, true, true), autoSpaceBetween(0x32, 0x500b, true, true), autoSpaceBetween(0x6709, 0x28, true, true), autoSpaceBetween(0x41, 0x42, true, true), autoSpaceBetween(0x6709, 0x41, false, true), autoSpaceBetween(0x6709, 0x31, true, false)]).toEqual([true, true, false, false, false, false])
  })
})

describe('5. w:widowControl: no first or last line alone on a page', () => {
  // Latin words, one to a line, five lines to a page
  const words = (n: number, pPr = '') => p(Array.from({ length: n }, (_, i) => `word${n}${i}`).join(' '), pPr, 'Times New Roman')
  const paging = async (body: string, styles?: string) => (await lay(body, 4, 5.5 * 13.8, styles)).map(page => page.lines.map(l => text(l).trim()))
  const one = words(1)

  it('on and not set: the first line does not end a page alone', async () => {
    for (const pPr of ['', on('widowControl')]) expect(await paging(one + one + one + one + words(4, pPr))).toEqual([['word10', 'word10', 'word10', 'word10'], ['word40', 'word41', 'word42', 'word43']])
  })

  it('on and not set: the last line does not start a page alone', async () => {
    for (const pPr of ['', on('widowControl')]) expect(await paging(one + words(5, pPr))).toEqual([['word10', 'word50', 'word51', 'word52'], ['word53', 'word54']])
  })

  it('three lines stay together, two lines move together', async () => {
    expect(await paging(one + one + one + words(3))).toEqual([['word10', 'word10', 'word10'], ['word30', 'word31', 'word32']])
    expect(await paging(one + one + one + one + words(2))).toEqual([['word10', 'word10', 'word10', 'word10'], ['word20', 'word21']])
  })

  it('off: the page is cut wherever it is full', async () => {
    expect(await paging(one + one + one + one + words(4, off('widowControl')))).toEqual([['word10', 'word10', 'word10', 'word10', 'word40'], ['word41', 'word42', 'word43']])
    expect(await paging(one + words(5, off('widowControl')))).toEqual([['word10', 'word50', 'word51', 'word52', 'word53'], ['word54']])
  })

  it('a paragraph taller than a page still fills the pages, and one that fits is left alone', async () => {
    expect(await paging(words(12))).toEqual([['word120', 'word121', 'word122', 'word123', 'word124'], ['word125', 'word126', 'word127', 'word128', 'word129'], ['word1210', 'word1211']])
    expect(await paging(one + words(4))).toEqual([['word10', 'word40', 'word41', 'word42', 'word43']])
  })
})

describe('the settings come from the paragraph, its style or the document defaults', () => {
  const sample = '春天的早上我們在河邊。天氣很好。'
  const style = (pPr: string) => `<w:style w:type="paragraph" w:styleId="S"><w:name w:val="S"/><w:pPr>${pPr}</w:pPr></w:style>`
  const hung = ['春天的早上我們在河邊。|132', '天氣很好。|60'], pulled = ['春天的早上我們在河|108', '邊。天氣很好。|84']

  it('a style turns a rule off, and the paragraph turns it back on', async () => {
    expect(lines(await lay(p(sample, '<w:pStyle w:val="S"/>'), 10, 600, style(off('overflowPunct'))))).toEqual(pulled)
    expect(lines(await lay(p(sample, '<w:pStyle w:val="S"/>' + on('overflowPunct')), 10, 600, style(off('overflowPunct'))))).toEqual(hung)
    expect(lines(await lay(p(sample, '<w:pStyle w:val="S"/>'), 10, 600, style('')))).toEqual(hung)
  })

  it('the document defaults turn a rule off', async () => {
    const defaults = `<w:docDefaults><w:pPrDefault><w:pPr>${off('overflowPunct')}</w:pPr></w:pPrDefault></w:docDefaults>`
    expect(lines(await lay(p(sample), 10, 600, defaults))).toEqual(pulled)
  })
})
