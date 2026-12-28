import { describe, expect, it } from 'vitest'
import JSZip from 'jszip'
import { OfficePackage } from '../src/core/zip'
import { parseDocx } from '../src/docx/parse'
import { layoutDocx, type LineBox, type MeasureFn } from '../src/docx/layout'

const W = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"'
/** Latin characters are half an em wide, all others one em; every font measures alike, so only the font names tell. */
const measure: MeasureFn = (text, style) => [...text].reduce((w, ch) => w + (ch < '\u2e80' ? 0.5 : 1), 0) * style.fontSizePt * 96 / 72
const level = (body: string, fmt = 'bullet', text = '•', ilvl = 0) =>
  `<w:lvl w:ilvl="${ilvl}"><w:start w:val="1"/><w:numFmt w:val="${fmt}"/><w:lvlText w:val="${text}"/>${body}</w:lvl>`
const HANGING = '<w:lvlJc w:val="left"/><w:pPr><w:ind w:left="480" w:hanging="480"/></w:pPr>'
const FONTS = '<w:rFonts w:ascii="Latin" w:hAnsi="LatinHigh" w:eastAsia="Kai"/>'
const item = (text: string, { pPr = '', rPr = '', ilvl = 0, style = '' } = {}) =>
  `<w:p><w:pPr>${style && `<w:pStyle w:val="${style}"/>`}<w:numPr><w:ilvl w:val="${ilvl}"/><w:numId w:val="1"/></w:numPr>${pPr}</w:pPr>${text ? `<w:r>${rPr ? `<w:rPr>${rPr}</w:rPr>` : ''}<w:t>${text}</w:t></w:r>` : ''}</w:p>`

async function open(body: string, levels: string, { styles = '', settings = '' } = {}) {
  const zip = new JSZip()
  zip.file('word/document.xml', `<w:document ${W}><w:body>${body}<w:sectPr><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440"/></w:sectPr></w:body></w:document>`)
  zip.file('word/styles.xml', `<w:styles ${W}><w:docDefaults><w:rPrDefault><w:rPr>${FONTS}<w:sz w:val="24"/></w:rPr></w:rPrDefault></w:docDefaults><w:style w:type="paragraph" w:default="1" w:styleId="Normal"/>${styles}</w:styles>`)
  zip.file('word/numbering.xml', `<w:numbering ${W}><w:abstractNum w:abstractNumId="0">${levels}</w:abstractNum><w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num></w:numbering>`)
  if (settings) zip.file('word/settings.xml', `<w:settings ${W}>${settings}</w:settings>`)
  const doc = await parseDocx(await OfficePackage.load(await zip.generateAsync({ type: 'uint8array' })))
  return { doc, lines: layoutDocx(doc, measure).flatMap(page => page.lines) }
}
/** Points from the left margin (72 pt): the marker's left edge and the text's. */
const place = (line: LineBox) => [line.marker ? (line.xPx - line.marker.widthPx) * 0.75 - 72 : undefined, line.xPx * 0.75 - 72].map(x => x === undefined ? x : Math.round(x * 100) / 100)
const fonts = (line: LineBox) => line.marker!.pieces!.map(piece => [piece.text, piece.style.fontFamily])

describe('where a list marker and its text stand', () => {
  it('sets the marker at the hanging edge and the text at the left indent, whatever the text looks like', async () => {
    const { lines } = await open(item('中文') + item('latin') + item('mix 中文') + item('', {}) + item('中', { rPr: '<w:b/><w:sz w:val="48"/><w:color w:val="FF0000"/>' }), level(HANGING))
    expect(lines.map(place)).toEqual(Array(5).fill([0, 24]))
    for (const line of lines) {
      expect(fonts(line)).toEqual([['•', 'LatinHigh']])
      expect(line.marker!.pieces![0].style).toMatchObject({ fontSizePt: 12, bold: false })
      expect(line.marker!.color).toBeUndefined()
    }
  })

  it('starts wrapped lines at the left indent, and gives every line its full width', async () => {
    const { lines } = await open(item('字'.repeat(80)), level(HANGING))
    expect(lines.map(place)).toEqual([[0, 24], [undefined, 24], [undefined, 24]])
    expect(new Set(lines.map(line => Math.round(line.contentWidthPx * 100))).size).toBe(1)
    expect(lines[0].segs.map(seg => seg.text).join('').length).toBe(Math.floor((11906 - 2880 - 480) / 240))
  })

  it('goes to the next default tab stop when the marker reaches past the left indent', async () => {
    const long = level(HANGING, 'decimal', '第%1條之一')
    expect((await open(item('字'.repeat(50)), long)).lines.map(place)).toEqual([[0, 72], [undefined, 24]])
    expect(place((await open(item('字'), long, { settings: '<w:defaultTabStop w:val="480"/>' })).lines[0])).toEqual([0, 72])
    expect(place((await open(item('字'), level(HANGING, 'decimal', '第%1條'), { settings: '<w:defaultTabStop w:val="480"/>' })).lines[0])).toEqual([0, 48])
    // the first line holds what is left beside the longer start
    const [first] = (await open(item('字'.repeat(50)), long)).lines
    expect(first.xPx + first.contentWidthPx).toBeCloseTo((11906 - 1440) / 15, 3)
  })

  it('follows the marker with a space or nothing where the level says so', async () => {
    expect(place((await open(item('字'), level(`<w:suff w:val="space"/>${HANGING}`))).lines[0])).toEqual([0, 12])
    expect(place((await open(item('字'), level(`<w:suff w:val="nothing"/>${HANGING}`))).lines[0])).toEqual([0, 6])
  })

  it('sets a right or centred marker by its right edge or its middle', async () => {
    const at = async (jc: string) => place((await open(item('字'), level(`<w:lvlJc w:val="${jc}"/><w:pPr><w:ind w:left="960" w:hanging="480"/></w:pPr>`, 'decimal', '%1.'))).lines[0])
    expect(await at('left')).toEqual([24, 48])
    expect(await at('right')).toEqual([12, 48])
    expect(await at('center')).toEqual([18, 48])
  })

  it('moves the marker with centred text', async () => {
    const [line] = (await open(item('字', { pPr: '<w:jc w:val="center"/>' }), level(HANGING))).lines
    expect(line.align).toBe('center')
    expect(place(line)).toEqual([0, 24]) // before the shift, which the marker and the text share when drawn
  })

  it('lets the paragraph change the indents its level gives, and the level those of the style', async () => {
    const styles = '<w:style w:type="paragraph" w:styleId="L"><w:pPr><w:ind w:left="1440"/></w:pPr></w:style>'
    expect(place((await open(item('字', { style: 'L' }), level(HANGING), { styles })).lines[0])).toEqual([0, 24])
    expect(place((await open(item('字', { style: 'L', pPr: '<w:ind w:left="720"/>' }), level(HANGING), { styles })).lines[0])).toEqual([12, 36])
    expect(place((await open(item('字', { pPr: '<w:ind w:left="720" w:hanging="240"/>' }), level(HANGING))).lines[0])).toEqual([24, 36])
  })
})

describe('indents in character units', () => {
  const styles = '<w:style w:type="paragraph" w:styleId="L"><w:pPr><w:ind w:leftChars="200" w:left="480"/></w:pPr></w:style>'
  const levels = level(HANGING, 'decimal', '%1.') + level('<w:pPr><w:ind w:left="960" w:hanging="480"/></w:pPr>', 'decimal', '%1.%2', 1)
  // Word for Mac 27.2 shows both levels at 24 pt and 48 pt from the margin
  it('a style in character units outweighs the levels, whose hanging part is added to it', async () => {
    const { lines } = await open(item('字', { style: 'L' }) + item('字', { style: 'L', ilvl: 1 }), levels, { styles })
    expect(lines.map(place)).toEqual([[24, 48], [24, 48]])
  })
  it('zero character units in the paragraph give the word back to the levels', async () => {
    const pPr = '<w:ind w:leftChars="0"/>'
    const { lines } = await open(item('字', { style: 'L', pPr }) + item('字', { style: 'L', ilvl: 1, pPr }), levels, { styles })
    expect(lines.map(place)).toEqual([[0, 24], [24, 48]])
  })
  it('are read beside the twips Word writes with them, or on their own', async () => {
    const p = (ind: string) => `<w:p><w:pPr><w:ind ${ind}/></w:pPr><w:r><w:t>${'字'.repeat(50)}</w:t></w:r></w:p>`
    const x = async (ind: string) => (await open(p(ind), levels)).lines.slice(0, 2).map(line => place(line)[1])
    expect(await x('w:leftChars="100" w:left="600" w:hangingChars="150" w:hanging="360"')).toEqual([12, 30])
    expect(await x('w:leftChars="100" w:hangingChars="150"')).toEqual([12, 30])
    expect(await x('w:firstLineChars="200" w:firstLine="480"')).toEqual([24, 0])
    expect(await x('w:left="480" w:hanging="480"')).toEqual([0, 24])
  })
})

describe('what a list marker looks like', () => {
  it("takes the paragraph mark's formatting, with the level's own over it", async () => {
    const pPr = '<w:rPr><w:b/><w:sz w:val="32"/><w:color w:val="00AA00"/></w:rPr>'
    const plain = (await open(item('字', { pPr }), level(HANGING))).lines[0].marker!
    expect(plain.pieces![0].style).toMatchObject({ bold: true, fontSizePt: 16, fontFamily: 'LatinHigh' })
    expect(plain.color).toBe('00AA00')
    const own = (await open(item('字', { pPr }), level(`${HANGING}<w:rPr><w:rFonts w:ascii="Mono" w:hAnsi="Mono"/><w:b w:val="0"/><w:color w:val="0000FF"/></w:rPr>`))).lines[0].marker!
    expect(own.pieces![0].style).toMatchObject({ bold: false, fontSizePt: 16, fontFamily: 'Mono' })
    expect(own.color).toBe('0000FF')
  })

  it('sets each character in the font of its script', async () => {
    const { lines } = await open(item('字'), level(HANGING, 'decimal', '第%1條'))
    expect(fonts(lines[0])).toEqual([['第', 'Kai'], ['1', 'Latin'], ['條', 'Kai']])
    expect(fonts((await open(item('字'), level(HANGING, 'decimal', '제%1조'))).lines[0])).toEqual([['제', 'Kai'], ['1', 'Latin'], ['조', 'Kai']])
    const hinted = await open(item('字'), level(`${HANGING}<w:rPr><w:rFonts w:hint="eastAsia"/></w:rPr>`))
    expect(fonts(hinted.lines[0])).toEqual([['•', 'Kai']])
  })

  it('sets complex-script characters in the complex-script font, and the number beside them in the Latin one', async () => {
    const { lines } = await open(item('字'), level(`${HANGING}<w:rPr><w:rFonts w:cs="Mangal"/></w:rPr>`, 'decimal', 'अनुच्छेद %1'))
    expect(fonts(lines[0])).toEqual([['अनुच्छेद', 'Mangal'], [' 1', 'Latin']])
    const hebrew = await open(item('字'), level(`${HANGING}<w:rPr><w:rFonts w:cs="David"/></w:rPr>`, 'decimal', 'סעיף %1'))
    expect(fonts(hebrew.lines[0])).toEqual([['סעיף', 'David'], [' 1', 'Latin']])
    // without a complex-script font the marker is set as before
    expect(fonts((await open(item('字'), level(HANGING, 'decimal', 'अनुच्छेद %1'))).lines[0])).toEqual([['अनुच्छेद', 'LatinHigh'], [' 1', 'Latin']])
  })

  it('keeps the fonts of the other scripts when the paragraph mark names one', async () => {
    const mark = (fonts: string) => ({ pPr: `<w:rPr><w:rFonts ${fonts}/></w:rPr>` })
    const latin = await open(item('字', mark('w:ascii="LatinOverride"')), level(HANGING, 'decimal', '第%1條'))
    expect(fonts(latin.lines[0])).toEqual([['第', 'Kai'], ['1', 'LatinOverride'], ['條', 'Kai']])
    const eastAsian = await open(item('字', mark('w:eastAsia="Ming"')), level(HANGING, 'decimal', '第%1條'))
    expect(fonts(eastAsian.lines[0])).toEqual([['第', 'Ming'], ['1', 'Latin'], ['條', 'Ming']])
  })

  it("shows Word's symbol font bullets as the characters they look like", async () => {
    const bullet = async (font: string, code: string) => (await open(item('字'), level(`${HANGING}<w:rPr><w:rFonts w:ascii="${font}" w:hAnsi="${font}" w:hint="default"/></w:rPr>`, 'bullet', code))).lines[0]
    expect(fonts(await bullet('Symbol', '\uf0b7'))).toEqual([['•', 'LatinHigh']])
    expect(fonts(await bullet('Wingdings', '\uf06c'))).toEqual([['●', 'LatinHigh']])
    expect(fonts(await bullet('Courier New', 'o'))).toEqual([['o', 'Courier New']])
  })
})

describe('the line a list marker stands on', () => {
  const BIG = `${HANGING}<w:rPr><w:sz w:val="96"/></w:rPr>`
  const shape = (line: LineBox) => [line.heightPx, line.baselinePx! - line.yPx].map(n => Math.round(n * 100) / 100)
  const words = 'aaaa bbbb cccc dddd eeee ffff gggg hhhh iiii jjjj kkkk llll mmmm nnnn oooo pppp qqqq rrrr ssss tttt uuuu vvvv wwww xxxx yyyy zzzz'

  it('is as tall as a line holding text of the marker’s size, and only the first line', async () => {
    const { lines } = await open(item(words), level(BIG, 'decimal', '%1.'))
    expect(lines.length).toBeGreaterThan(1)
    const plain = (await open(item(words), level(HANGING, 'decimal', '%1.'))).lines
    // a line of 12 pt text that also holds a 48 pt character
    const mixed = (await open(`<w:p><w:r><w:rPr><w:sz w:val="96"/></w:rPr><w:t>1</w:t></w:r><w:r><w:t>a</w:t></w:r></w:p>`, level(HANGING))).lines[0]
    expect(shape(lines[0])).toEqual(shape(mixed))
    expect(lines[0].heightPx).toBeGreaterThan(plain[0].heightPx)
    expect(shape(lines[1])).toEqual(shape(plain[1]))
    // an item without text is as tall as its marker too
    expect((await open(item(''), level(BIG, 'decimal', '%1.'))).lines[0].heightPx).toBe(lines[0].heightPx)
    // and with a marker of its own size, as tall as an empty paragraph
    expect((await open(item(''), level(HANGING, 'decimal', '%1.'))).lines[0].heightPx).toBe((await open('<w:p/>', level(HANGING))).lines[0].heightPx)
  })

  it('is not changed by a marker of the text’s size in another font', async () => {
    const calibri = '<w:rFonts w:ascii="Calibri" w:hAnsi="Calibri"/>', other = `${HANGING}<w:rPr><w:rFonts w:ascii="Mono" w:hAnsi="Mono"/></w:rPr>`
    const known = (await open(item(words, { rPr: calibri }), level(other, 'decimal', '%1.'))).lines[0]
    expect(shape(known)).toEqual(shape((await open(item(words, { rPr: calibri }), level(HANGING, 'decimal', '%1.'))).lines[0]))
    const unknown = (await open(item(words), level(`${HANGING}<w:rPr>${calibri}</w:rPr>`, 'decimal', '%1.'))).lines[0]
    expect(shape(unknown)).toEqual(shape((await open(item(words), level(HANGING, 'decimal', '%1.'))).lines[0]))
  })

  it('follows the spacing rules of measured text when only the larger marker has a measured font', async () => {
    const calibri = '<w:rFonts w:ascii="Calibri" w:hAnsi="Calibri"/>'
    for (const spacing of ['<w:spacing w:line="480" w:lineRule="auto"/>', '<w:spacing w:line="1200" w:lineRule="atLeast"/>']) {
      const marked = (await open(item('a', { pPr: spacing }), level(`${HANGING}<w:rPr>${calibri}<w:sz w:val="96"/></w:rPr>`, 'decimal', '%1'))).lines[0]
      const mixed = (await open(`<w:p><w:pPr>${spacing}</w:pPr><w:r><w:rPr>${calibri}<w:sz w:val="96"/></w:rPr><w:t>1</w:t></w:r><w:r><w:t>a</w:t></w:r></w:p>`, level(HANGING))).lines[0]
      expect(shape(marked)).toEqual(shape(mixed))
    }
  })

  it('keeps its height and baseline under exact line spacing', async () => {
    const exact = { pPr: '<w:spacing w:line="240" w:lineRule="exact"/>' }
    const big = (await open(item(words, exact), level(BIG, 'decimal', '%1.'))).lines[0]
    const plain = (await open(item(words, exact), level(HANGING, 'decimal', '%1.'))).lines[0]
    expect(shape(big)).toEqual(shape(plain))
  })
})

describe('where no marker is drawn', () => {
  it('the first line of an item in a rotated cell starts with the others, not where its marker would', async () => {
    const cell = (body: string) => `<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="3000"/></w:tblGrid><w:tr><w:trPr><w:trHeight w:val="1800" w:hRule="exact"/></w:trPr><w:tc><w:tcPr><w:textDirection w:val="btLr"/></w:tcPr>${body}</w:tc></w:tr></w:tbl>`
    const { lines } = await open(cell(item('aaaaaaaaaa bbbbbbbbbb cccccccccc')), level(HANGING, 'decimal', '%1.'))
    const starts = lines.filter(line => line.segs.some(seg => seg.text.trim())).map(line => Math.round(line.segs[0].transform!.f))
    expect(starts.length).toBeGreaterThan(1)
    expect(new Set(starts).size).toBe(1)
  })
})
