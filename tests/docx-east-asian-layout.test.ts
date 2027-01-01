/**
 * Issue #259: five of Word's layout rules, each on unless the paragraph or its style turns it off. Chinese characters
 * measure one em and the rest half an em, so nothing depends on the fonts installed.
 */
import { describe, expect, it } from 'vitest'
import JSZip from 'jszip'
import { OfficePackage } from '../src/core/zip'
import { createMeasurer, layoutDocx, type LineBox, type MeasureFn, type PageLayout } from '../src/docx/layout'
import { parseDocx } from '../src/docx/parse'
import { parseRtf } from '../src/rtf/parse'
import type { DocxDocument } from '../src/docx/types'
import { autoSpaceBetween, breaksBetween, eastAsianUnits, endsWithHangingMark, scriptStretches, unsqueezed } from '../src/docx/east-asian'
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
async function lay(body: string, em: number, heightPt = 600, styles?: string, edit?: (doc: DocxDocument) => void, settings?: string): Promise<PageLayout[]> {
  const zip = new JSZip()
  zip.file('[Content_Types].xml', `<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>`)
  zip.file('_rels/.rels', `<Relationships xmlns="${REL}"><Relationship Id="rId1" Type="${OFFICE}/officeDocument" Target="word/document.xml"/></Relationships>`)
  if (styles) {
    zip.file('word/_rels/document.xml.rels', `<Relationships xmlns="${REL}"><Relationship Id="rId1" Type="${OFFICE}/styles" Target="styles.xml"/></Relationships>`)
    zip.file('word/styles.xml', `<w:styles ${NS}>${styles}</w:styles>`)
  }
  if (settings) zip.file('word/settings.xml', `<w:settings ${NS}>${settings}</w:settings>`)
  zip.file('word/document.xml', `<w:document ${NS}><w:body>${body}<w:sectPr><w:pgSz w:w="${em * 240 + 2880}" w:h="${heightPt * 20 + 2880}"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="0" w:footer="0" w:gutter="0"/></w:sectPr></w:body></w:document>`)
  const doc = await parseDocx(await OfficePackage.load(await zip.generateAsync({ type: 'uint8array' })))
  edit?.(doc)
  return layoutDocx(doc, measure)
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
    // Word's list holds marks that Latin text shares: they hang after an East Asian character, not after a Latin one
    expect(lines(await lay(p('春天的早上我們在河邊.好'), 10))).toEqual(['春天的早上我們在河邊.|126', '好|12'])
    expect(lines(await lay(p('abcdefghijklmnopqr st.uv'), 10))).toEqual(['abcdefghijklmnopqr |114', 'st.uv|30'])
    expect(['邊。', '邊.', '邊”', 'b.', '.', '', '邊「', '\u{20000}.'].map(endsWithHangingMark)).toEqual([true, true, true, false, false, false, false, true])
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
    expect(await pens('共有 Apple，和（12）個')).toEqual([[['共有', 0], [' ', 24], ['Apple', 30], ['，和（', 60], ['12', 96], ['）個', 108]]])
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

describe('review of #260', () => {
  const sentence = '春天的早上我們在河邊散步看見許多小鳥。'
  it('the first line has the room its indent leaves: two characters less with a first-line indent, two more with a hanging one', async () => {
    expect(lines(await lay(p(sentence, '<w:ind w:firstLine="480"/>'), 10))).toEqual(['春天的早上我們在|96', '河邊散步看見許多小鳥。|132'])
    const hanging = (await lay(p(sentence, '<w:ind w:left="480" w:hanging="480"/>'), 10))[0].lines
    expect(hanging.map(l => [text(l), pt(l.xPx), pt(l.widthPx)])).toEqual([['春天的早上我們在河邊', 72, 120], ['散步看見許多小鳥。', 96, 108]])
    // no line passes the right margin (72 + 120 pt), a hanging mark aside
    for (const l of [...(await lay(p(sentence, '<w:ind w:firstLine="480"/>'), 10))[0].lines, ...hanging]) expect(pt(l.xPx + l.widthPx - (l.hangPx ?? 0))).toBeLessThanOrEqual(192)
  })

  it('Latin text with a first-line indent wraps inside the margin too', async () => {
    const first = (await lay(p('aaaa bbbb cccc dddd eeee', '<w:ind w:firstLine="480"/>', 'Times New Roman'), 10))[0].lines
    expect(first.map(l => [text(l).trim(), pt(l.xPx)])).toEqual([['aaaa bbbb cccc', 96], ['dddd eeee', 72]])
  })

  it('a variation selector, a voicing mark and an emoji selector stay with their character, in one piece', async () => {
    const name = '東京都葛\u{e0100}飾区'
    expect((await lay(p(name), 20))[0].lines[0].segs.map(s => s.text)).toEqual([name])
    // where the line is full after 葛, the selector goes with it
    // (the test measurer gives the selector an em) where the line is full after it, the selector stays with 葛
    expect((await lay(p('春天的早上我們在葛\u{e0100}飾区'), 10))[0].lines.map(text)).toEqual(['春天的早上我們在葛\u{e0100}', '飾区'])
    expect((await lay(p('春天的早上我們在河葛\u{e0100}飾区'), 10))[0].lines.map(text)).toEqual(['春天的早上我們在河', '葛\u{e0100}飾区'])
    expect([breaksBetween(0x845b, 0xe0100, true), breaksBetween(0x304b, 0x3099, true), breaksBetween(0x3297, 0xfe0f, true), breaksBetween(0xe0100, 0x98fe, true)]).toEqual([false, false, false, true])
    expect(eastAsianUnits('か\u3099葛\u{e0100}区')).toEqual(['か\u3099', '葛\u{e0100}', '区'])
  })

  it('the gap is recorded on the piece after it, so a highlight or an underline on both sides runs across it', async () => {
    const segs = (await lay(p('共有Apple和12個'), 20))[0].lines[0].segs
    expect(segs.map(s => [s.text, pt(s.gapBeforePx ?? 0)])).toEqual([['共有', 0], ['Apple', 3], ['和', 3], ['12', 3], ['個', 3]])
    // each piece starts where the one before ends plus its gap: nothing between them is left uncovered
    segs.slice(1).forEach((s, i) => expect(s.penOffset! - s.gapBeforePx!).toBeCloseTo(segs[i].penOffset! + segs[i].widthPx, 6))
  })

  it('other sizes: a line of Chinese is still one piece', async () => {
    for (const size of [11, 13, 14, 16, 10.5]) {
      const body = `<w:p><w:r><w:rPr><w:rFonts w:eastAsia="PMingLiU"/><w:sz w:val="${size * 2}"/></w:rPr><w:t xml:space="preserve">abc ${'春天的早上我們在河邊散步看見許多小鳥也有魚'}</w:t></w:r></w:p>`
      const first = (await lay(body, 60))[0].lines[0]
      expect(first.segs.map(s => s.text), `${size} pt`).toEqual(['abc', ' ', '春天的早上我們在河邊散步看見許多小鳥也有魚'])
    }
  })

  it('a row of marks that may not start a line is cut where the line is full, starting on the line it is on', async () => {
    const rows = (await lay(p(`項目${'．'.repeat(16)}`), 10))[0].lines
    expect(rows.map(l => [text(l), pt(l.widthPx)])).toEqual([['項目．．．．．．．．', 120], ['．．．．．．．．', 96]])
  })

  it('a double dash may be split over two lines', async () => {
    expect(lines(await lay(p('春天的早上我們在河——好', off('overflowPunct')), 9.5))).toEqual(['春天的早上我們在河—|114', '—好|18'])
    expect([breaksBetween(0x2014, 0x2014, true), breaksBetween(0x6cb3, 0x2014, true)]).toEqual([true, false])
  })

  it('every setting is read from a style and from the document defaults', async () => {
    const style = (pPr: string) => `<w:style w:type="paragraph" w:styleId="S"><w:name w:val="S"/><w:pPr>${pPr}</w:pPr></w:style>`
    const defaults = (pPr: string) => `<w:docDefaults><w:pPrDefault><w:pPr>${pPr}</w:pPr></w:pPrDefault></w:docDefaults>`
    const styled = '<w:pStyle w:val="S"/>'
    const mark = '春天的早上我們在河邊。天氣很好。', kin = ['春天的早上我們在河邊|120', '。天氣很好。|72']
    for (const [pPr, sheet] of [[styled, style(off('kinsoku') + off('overflowPunct'))], ['', defaults(off('kinsoku') + off('overflowPunct'))]]) expect(lines(await lay(p(mark, pPr), 10, 600, sheet))).toEqual(kin)
    const spaced = async (pPr: string, sheet: string) => (await lay(p('共有Apple和12個', pPr), 20, 600, sheet))[0].lines[0].segs.map(s => pt(s.penOffset ?? 0))
    for (const [pPr, wrap] of [[styled, style], ['', defaults]] as const) {
      expect(await spaced(pPr, wrap(off('autoSpaceDE')))).toEqual([0, 24, 54, 69, 84])
      expect(await spaced(pPr, wrap(off('autoSpaceDN')))).toEqual([0, 27, 60, 72, 84])
    }
    const words = (n: number, pPr = '') => p(Array.from({ length: n }, (_, i) => `word${n}${i}`).join(' '), pPr, 'Times New Roman')
    for (const [pPr, sheet] of [[styled, style(off('widowControl'))], ['', defaults(off('widowControl'))]]) {
      const pages = (await lay(words(1) + words(5, pPr), 4, 5.5 * 13.8, sheet)).map(page => page.lines.length)
      expect(pages).toEqual([5, 1])
    }
  })

  it('a paragraph that widow control moves takes its floating picture to the new page, and wraps beside it there', async () => {
    const words = (n: number) => p(Array.from({ length: n }, (_, i) => `word${n}${i}`).join(' '), '', 'Times New Roman')
    // a 12 pt square picture at the left of its paragraph, text wrapping to its right
    const float = (doc: DocxDocument) => {
      const para = doc.sections[0].paragraphs.at(-1)!
      para.images.push({ data: new Uint8Array(), widthEmu: 152400, heightEmu: 152400, floating: { behindDoc: false, relativeHeight: 1, wrap: 'square', distEmu: { left: 0, right: 0, top: 0, bottom: 0 }, posH: { relativeFrom: 'column', offsetEmu: 0 }, posV: { relativeFrom: 'paragraph', offsetEmu: 0 } } })
    }
    const pages = await lay(words(1) + words(1) + words(1) + words(1) + words(2), 6, 5.5 * 13.8, undefined, float)
    expect(pages.map(page => [page.lines.length, page.images.length])).toEqual([[4, 0], [2, 1]])
    const [image] = pages[1].images, [first] = pages[1].lines
    // the picture is at the top of page 2 with the paragraph, and the first line starts to its right
    expect([pt(image.yPx), pt(first.yPx), pt(image.xPx)]).toEqual([72, 72, 72])
    expect(first.xPx).toBeGreaterThanOrEqual(image.xPx + image.widthPx)
    // with widow control off the picture and the first line stay on page 1, as before
    const kept = await lay(words(1) + words(1) + words(1) + words(1) + p('word20 word21', off('widowControl'), 'Times New Roman'), 6, 5.5 * 13.8, undefined, float)
    expect(kept.map(page => [page.lines.length, page.images.length])).toEqual([[5, 1], [1, 0]])
  })

  it('a line whose footnote has no room counts as not fitting: the first line goes with it', async () => {
    const words = (n: number, pPr = '') => p(Array.from({ length: n }, (_, i) => `word${n}${i}`).join(' '), pPr, 'Times New Roman')
    // the second line of the last paragraph refers to a note: both lines fit the page, the note does not
    const note = (pPr: string) => async () => (await lay(words(1) + words(1) + words(1) + words(2, pPr), 6, 5.2 * 13.8, undefined, doc => {
      const para = doc.sections[0].paragraphs.at(-1)!
      para.runs.push({ ...para.runs[0], text: '1', footnoteReference: { id: 2 } })
      const body = { ...para, runs: [{ ...para.runs[0], text: 'note' }], images: [] }
      doc.footnotes = [{ id: 2, paragraphs: [body], blocks: [{ kind: 'p', paragraph: body }] }]
    })).map(page => page.lines.length)
    expect(await note('')()).toEqual([3, 2])
    expect(await note(off('widowControl'))()).toEqual([4, 1])
  })

  it('a no-break space or a word joiner beside East Asian text keeps its neighbours on one line', async () => {
    expect((await lay(p('春天的早上我們在河甲\u00a0乙'), 10))[0].lines.map(text)).toEqual(['春天的早上我們在河', '甲\u00a0乙'])
    expect([0xa0, 0x202f, 0x2060, 0xfeff].flatMap(glue => [breaksBetween(0x7532, glue, true), breaksBetween(glue, 0x4e59, true)])).toEqual(Array(8).fill(false))
  })

  it('a paragraph that starts a page keeps its floating picture there: widow control leaves no page with the picture alone', async () => {
    const body = p(Array.from({ length: 3 }, (_, i) => `word3${i}`).join(' '), '', 'Times New Roman')
    const pages = await lay(body, 6, 2.5 * 13.8, undefined, doc => {
      doc.sections[0].paragraphs[0].images.push({ data: new Uint8Array(), widthEmu: 152400, heightEmu: 152400, floating: { behindDoc: true, relativeHeight: 1, wrap: 'none', posH: { relativeFrom: 'column', offsetEmu: 0 }, posV: { relativeFrom: 'paragraph', offsetEmu: 0 } } })
    })
    // (three lines cannot keep two together on both pages: the last two go on, the first stays with the picture)
    expect(pages.map(page => [page.lines.length, page.images.length])).toEqual([[1, 1], [2, 0]])
  })

  it('a paragraph moved away from an earlier paragraph\'s floating picture is laid out again at the full width', async () => {
    const one = (word: string) => p(word, '', 'Times New Roman')
    // a picture 48 pt wide and 70 pt tall on the first paragraph narrows the lines beside it; the last paragraph
    // would leave its first line alone at the foot of the page, so it moves, and the picture stays
    const pages = await lay(one('a') + one('b') + one('c') + one('d') + one('aaaa bbbb cccc dddd'), 6, 5.5 * 13.8, undefined, doc => {
      doc.sections[0].paragraphs[0].images.push({ data: new Uint8Array(), widthEmu: 609600, heightEmu: 889000, floating: { behindDoc: false, relativeHeight: 1, wrap: 'square', wrapText: 'left', distEmu: { left: 0, right: 0, top: 0, bottom: 0 }, posH: { relativeFrom: 'column', offsetEmu: 304800 }, posV: { relativeFrom: 'paragraph', offsetEmu: 0 } } })
    })
    expect(pages.map(page => page.images.length)).toEqual([1, 0])
    expect(pages[1].lines.map(l => [text(l).trim(), pt(l.xPx)])).toEqual([['aaaa bbbb', 72], ['cccc dddd', 72]])
  })

  it('RTF: \\nowidctlpar turns widow control off, \\widctlpar on', () => {
    const paras = parseRtf('{\\rtf1\\ansi \\pard\\nowidctlpar one\\par \\pard\\widctlpar two\\par \\pard three\\par}').sections[0].paragraphs
    expect(paras.map(para => para.widowControl)).toEqual([false, true, undefined])
  })
})

describe('a run that names a font for each script (w:rFonts)', () => {
  it('sets Latin letters and digits in the Latin font, and marks with the text around them', async () => {
    expect((await lay(p('共12項……ABC'), 20))[0].lines[0].segs.map(s => [s.text, s.style.fontFamily])).toEqual([['共', 'PMingLiU'], ['12', 'Times New Roman'], ['項……', 'PMingLiU'], ['ABC', 'Times New Roman']])
    expect(scriptStretches('“你好”A葛\u{e0100}“')).toEqual([{ text: '“你好”', eastAsian: true }, { text: 'A', eastAsian: false }, { text: '葛\u{e0100}“', eastAsian: true }])
  })

  it('Korean takes the East Asian font too, and a word of both scripts still ends no line inside', async () => {
    expect(scriptStretches('한글ABC')).toEqual([{ text: '한글', eastAsian: true }, { text: 'ABC', eastAsian: false }])
    const pages = await lay(p('우리 한글ABC', '', 'Batang'), 4)
    expect(pages[0].lines.map(l => l.segs.filter(s => s.text.trim()).map(s => [s.text, s.style.fontFamily]))).toEqual([[['우리', 'Batang']], [['한글', 'Batang'], ['ABC', 'Times New Roman']]])
  })

  it('a word of both scripts wider than its column stays whole and passes the margin, as a word of one font does', async () => {
    const shown = async (body: string) => (await lay(p(body, '', 'Batang'), 4)).flatMap(page => page.lines.map(l => text(l).trim()))
    expect(await shown('한글ABCDEFG')).toEqual(['한글ABCDEFG'])
    expect(await shown('한글\u00a0ABCDEFG')).toEqual(['한글\u00a0ABCDEFG'])
    expect(await shown('우리 한글ABCDEFG')).toEqual(['우리', '한글ABCDEFG'])
    expect(await shown('ABCDEFG한글')).toEqual(['ABCDEFG한글'])
  })

  it('leaves a run of one font, or without an East Asian one, in one piece', async () => {
    const body = '<w:p><w:r><w:rPr><w:rFonts w:ascii="PMingLiU" w:hAnsi="PMingLiU" w:eastAsia="PMingLiU"/><w:sz w:val="24"/></w:rPr><w:t>共A，項</w:t></w:r></w:p>'
    expect((await lay(body, 20))[0].lines[0].segs.every(s => s.style.fontFamily === 'PMingLiU')).toBe(true)
  })

  it('w:kinsoku holds between two runs, and between two fonts of one run', async () => {
    const no = off('overflowPunct') + off('autoSpaceDE')
    const bold = (text: string) => `<w:r><w:rPr><w:b/><w:sz w:val="24"/></w:rPr><w:t>${text}</w:t></w:r>`
    const two = `<w:p><w:pPr>${no}</w:pPr>${bold('一二三')}<w:r><w:rPr><w:sz w:val="24"/></w:rPr><w:t>四</w:t></w:r>${bold('，五')}</w:p>`
    const pages = await lay(two, 4)
    expect(lines(pages)).toEqual(['一二三|36', '四，五|36'])
    expect(pages[0].lines[1].segs.map(s => [s.text, s.run.bold, s.logical!.start, s.logical!.end, s.logical!.line])).toEqual([['四', undefined, 3, 4, 1], ['，五', true, 4, 6, 1]])
    expect(lines(await lay(p('一二三ABC，四', no), 5))).toEqual(['一二三|36', 'ABC，四|42'])
    expect(lines(await lay(p('一二三「ABC', no), 5))).toEqual(['一二三|36', '「ABC|30'])
  })

  it('no gap stands beside the number of a note', async () => {
    const edit = (doc: DocxDocument) => { doc.sections[0].paragraphs[0].runs[1].footnoteReference = { id: 1 } as never }
    const run = (text: string) => `<w:r><w:rPr><w:sz w:val="24"/></w:rPr><w:t>${text}</w:t></w:r>`
    expect((await lay(`<w:p>${run('中')}${run('1')}${run('文')}</w:p>`, 20, 600, undefined, edit))[0].lines[0].segs.map(s => pt(s.penOffset ?? 0))).toEqual([0, 12, 18])
  })
})

it('the space a line-spacing multiple adds below a line may pass the bottom of the page', async () => {
  const body = Array.from({ length: 4 }, () => p('春天', '<w:spacing w:line="480" w:lineRule="auto"/>')).join('')
  // PMingLiU 12 pt at two lines is 31.2 pt, half of it below the text: the text of three lines ends at 78 pt
  const onPages = async (heightPt: number) => (await lay(body, 10, heightPt)).map(page => page.lines.length)
  expect(await onPages(94)).toEqual([3, 1])
  expect(await onPages(79)).toEqual([3, 1])
  expect(await onPages(77)).toEqual([2, 2])
})

describe('w:jc both: a line of Chinese text stretches between its characters', () => {
  const both = '<w:jc w:val="both"/>'
  const placed = (line: LineBox) => line.segs.map(s => [s.text, pt(s.penOffset ?? 0)])
  const end = (line: LineBox) => { const last = line.segs[line.segs.length - 1]; return pt(last.penOffset! + last.widthPx) }

  it('to the margin, but not on the last line', async () => {
    const [first, last] = (await lay(p('一二三四，五六', both + off('overflowPunct')), 4))[0].lines
    expect([placed(first), placed(last)]).toEqual([[['一', 0], ['二', 18], ['三', 36]], [['四，五六', 0]]])
    expect(first.segs.map(s => [s.logical!.start, s.logical!.end])).toEqual([[0, 1], [1, 2], [2, 3]])
  })

  it('the gap beside Latin text is kept, and Latin words stay whole', async () => {
    const [line] = (await lay(p('一二AB三四五六七', both), 6))[0].lines
    expect(line.segs.map(s => s.text)).toEqual(['一', '二', 'AB', '三', '四'])
    expect(end(line)).toBe(72)
    const extra = pt(line.segs[1].gapBeforePx!)
    expect(line.segs.slice(2).map(s => pt(s.gapBeforePx!))).toEqual([extra + 3, extra + 3, extra])
    line.segs.slice(1).forEach((s, i) => expect(s.penOffset! - s.gapBeforePx!).toBeCloseTo(line.segs[i].penOffset! + line.segs[i].widthPx, 6))
  })

  it('with a mark past the margin the text before it ends there, also where the paragraph ends', async () => {
    for (const sample of ['一二三四，五六', '一二三四，']) {
      const [line] = (await lay(p(sample, both), 4.5))[0].lines
      expect(placed(line)).toEqual([['一', 0], ['二', 14], ['三', 28], ['四', 42], ['，', 54]])
    }
  })

  it('stretches at a space too, and leaves out the space the line ends with', async () => {
    const [line] = (await lay(p('一 二三 四五六七', both), 4.5))[0].lines
    expect(line.segs[line.segs.length - 1].text).not.toBe(' ')
    expect(end(line)).toBe(54)
  })

  it('a line of Latin text stretches at its spaces, as before', async () => {
    const [line] = (await lay(p('ab cd ef gh', both), 4.5))[0].lines
    expect(line.segs.map(s => s.text)).toEqual(['ab', ' ', 'cd', ' ', 'ef', ' '])
    expect(line.segs.some(s => s.gapBeforePx !== undefined)).toBe(false)
  })
})

describe('what a line of mixed text keeps together, and how far it stretches', () => {
  const both = '<w:jc w:val="both"/>'
  const ends = (page: PageLayout) => page.lines.map(l => pt(l.segs.at(-1)!.penOffset! + l.segs.at(-1)!.widthPx))

  it('a quote stays with the Latin word inside it, though they are set in two fonts', async () => {
    const texts = async (body: string, em: number) => (await lay(p(body), em)).flatMap(page => page.lines.map(text))
    expect(await texts('一二三“ABC”四五', 4.5)).toEqual(['一二三', '“ABC”四五'])
    expect(await texts('一二“ABC”四五', 4)).toEqual(['一二', '“ABC”四', '五'])
  })

  it('a word wider than the line is not pulled back over what stands before it', async () => {
    for (const body of ['（Supercalifragilistic 中文', 'https://example.com/a/long/address」，中文']) {
      for (const line of (await lay(p(body, both, 'Times New Roman'), 5))[0].lines) {
        const pens = line.segs.map(s => s.penOffset!)
        expect(pens[0]).toBe(0)
        line.segs.slice(1).forEach((s, i) => expect(s.penOffset!).toBeGreaterThanOrEqual(line.segs[i].penOffset! + line.segs[i].widthPx - 0.01))
      }
    }
  })

  it('a picture after a space stays inside the margin', async () => {
    const picture = (doc: DocxDocument) => {
      const para = doc.sections[0].paragraphs[0], image = { data: new Uint8Array(), widthEmu: 12700 * 48, heightEmu: 12700 * 12 }
      para.images.push(image)
      para.inline = [{ kind: 'text', run: para.runs[0] }, { kind: 'image', image }, { kind: 'text', run: { ...para.runs[0], text: '六七八九十六七八九十' } }]
    }
    const [page] = await lay(p('一二三四五 ', both), 10, 600, undefined, picture)
    expect(pt(page.images[0].xPx + page.images[0].widthPx)).toBeCloseTo(72 + 120, 1)
  })

  it('a tab that ends the line stays, with its place in the text', async () => {
    const tab = '<w:p><w:pPr><w:jc w:val="both"/></w:pPr><w:r><w:rPr><w:rFonts w:ascii="Times New Roman" w:eastAsia="PMingLiU"/><w:sz w:val="24"/></w:rPr><w:t>姓名</w:t><w:tab/><w:br/><w:t>地址</w:t></w:r></w:p>'
    const [first] = (await lay(tab, 10))[0].lines
    expect(text(first)).toBe('姓名 ')
    expect(first.segs.at(-1)!.logical).toMatchObject({ start: 2, end: 3 })
  })

  it('a line ended by a line break stretches, unless the document says not to (w:doNotExpandShiftReturn)', async () => {
    const broken = '<w:p><w:pPr><w:jc w:val="both"/></w:pPr><w:r><w:rPr><w:rFonts w:ascii="Times New Roman" w:eastAsia="PMingLiU"/><w:sz w:val="24"/></w:rPr><w:t>地址</w:t><w:br/><w:t>電話</w:t></w:r></w:p>'
    const shown = async (settings?: string) => ends((await lay(broken, 10, 600, undefined, undefined, settings))[0])
    expect(await shown()).toEqual([120, 24])
    expect(await shown('<w:compat><w:doNotExpandShiftReturn/></w:compat>')).toEqual([24, 24])
    expect(await shown('<w:compat><w:doNotExpandShiftReturn w:val="0"/></w:compat>')).toEqual([120, 24])
  })

  it('a line ended by a line break is not stretched under w:doNotExpandShiftReturn, also with a mark past the margin', async () => {
    const hung = '<w:p><w:pPr><w:jc w:val="both"/></w:pPr><w:r><w:rPr><w:rFonts w:ascii="Times New Roman" w:eastAsia="PMingLiU"/><w:sz w:val="24"/></w:rPr><w:t>一二三四，</w:t><w:br/><w:t>五六</w:t></w:r></w:p>'
    const shown = async (settings?: string) => ends((await lay(hung, 4.5, 600, undefined, undefined, settings))[0])
    // stretched, the text ends at the margin (54 pt) and the mark follows it; unstretched, the mark follows the text where it ends
    expect(await shown()).toEqual([66, 24])
    expect(await shown('<w:compat><w:doNotExpandShiftReturn/></w:compat>')).toEqual([60, 24])
  })
})

describe('two full-width marks side by side keep their full widths', () => {
  it('a zero-width space parts them, and only them', () => {
    expect(unsqueezed('他說：「好」，然後（走了）。')).toBe('他說：\u200b「好」\u200b，然後（走了）\u200b。')
    expect(unsqueezed('「「好」」')).toBe('「\u200b「好」\u200b」')
    for (const plain of ['', '。', '好。好', 'a, b. (c)', '春天，早上']) expect(unsqueezed(plain)).toBe(plain)
  })

  it('a canvas that sets such a pair closer measures a word as the sum of its characters', () => {
    // as Chromium and Skia do with Noto CJK: half an em less for two marks with nothing between them
    const mark = /[」，「。（）：]/
    const ctx = {
      font: '',
      measureText: (text: string) => ({ width: [...text].reduce((w, ch, i, all) => w + (ch === '\u200b' ? 0 : mark.test(ch) && i > 0 && mark.test(all[i - 1]) ? 10 : 20), 0) })
    } as unknown as CanvasRenderingContext2D
    const measurer = createMeasurer(ctx), style = { fontFamily: 'Noto Sans CJK TC', fontSizePt: 15 } as Parameters<MeasureFn>[1]
    for (const word of ['好」，', '，「好', '走了）。', '：「「好」」。'])
      expect(measurer(word, style), word).toBe([...word].reduce((sum, ch) => sum + measurer(ch, style), 0))
  })
})
