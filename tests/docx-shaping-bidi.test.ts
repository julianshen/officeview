// @vitest-environment node
import { readFileSync } from 'node:fs'
import { describe, expect, it } from 'vitest'
import { createCanvas } from 'canvas'
import JSZip from 'jszip'
import { OfficePackage } from '../src/core/zip'
import { parseDocx } from '../src/docx/parse'
import { createMeasurer, layoutDocx, renderPages } from '../src/docx/layout'
import { shapedFor, withShaper } from '../src/docx/shaped-measure'
import { loadShaper } from '../src/core/shaping'
import { visualOrder } from '../src/core/shaping/bidi-order'

const W = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"'
const font = (file: string) => new Uint8Array(readFileSync(new URL(`../fontpack/${file}`, import.meta.url)))
// Liberation Sans has Latin and Hebrew.
const options = { fonts: [{ family: 'Liberation Sans', data: font('LiberationSans-Regular.ttf') }] }

async function docx(body: string) {
  const zip = new JSZip()
  zip.file('[Content_Types].xml', '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="xml" ContentType="application/xml"/><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>')
  zip.file('_rels/.rels', '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>')
  zip.file('word/document.xml', `<w:document ${W}><w:body>${body}<w:sectPr><w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440"/></w:sectPr></w:body></w:document>`)
  return parseDocx(await OfficePackage.load(await zip.generateAsync({ type: 'uint8array' })))
}
const para = (text: string, pPr = '') => `<w:p><w:pPr>${pPr}</w:pPr><w:r><w:rPr><w:rFonts w:ascii="Liberation Sans" w:hAnsi="Liberation Sans" w:cs="Liberation Sans"/><w:sz w:val="24"/></w:rPr><w:t xml:space="preserve">${text}</w:t></w:r></w:p>`
const measurer = () => createMeasurer(createCanvas(4, 4).getContext('2d') as unknown as CanvasRenderingContext2D)
const ALEF = 'אבג', DALET = 'דהו'

/** The line's words, left to right as placed. */
async function placed(body: string, shaped = true) {
  const { shaper } = await loadShaper(options)
  const measure = shaped ? withShaper(measurer(), shaper) : measurer()
  const doc = await docx(body)
  const line = layoutDocx(doc, measure)[0].lines[0]
  const words = line.segs.filter(seg => seg.text.trim()).sort((a, b) => a.penOffset! - b.penOffset!)
  return { doc, line, words, order: words.map(seg => seg.text), shaper: shaper! }
}

describe('lines ordered by the bidi algorithm when shaped', () => {
  it('orders by level: the highest stretches are reversed first', () => {
    const order = (levels: number[]) => visualOrder(levels.map((level, i) => ({ level, i }))).map(item => item.i)
    expect(order([0, 0, 0])).toEqual([0, 1, 2])
    expect(order([1, 1, 1])).toEqual([2, 1, 0])
    expect(order([0, 1, 1, 0])).toEqual([0, 2, 1, 3])
    // Left-to-right words inside a right-to-left line keep their own order.
    expect(order([1, 2, 2, 2, 1])).toEqual([4, 1, 2, 3, 0])
  })

  it('places right-to-left words right to left inside a left-to-right paragraph', async () => {
    const { order, words } = await placed(para(`abc ${ALEF} ${DALET} xyz`))
    expect(order).toEqual(['abc', DALET, ALEF, 'xyz'])
    // No gap or overlap: each word starts where the one before it (and its space) ends.
    for (let i = 1; i < words.length; i++) expect(words[i].penOffset!).toBeGreaterThan(words[i - 1].penOffset! + words[i - 1].widthPx - 0.01)
  })

  it('keeps left-to-right words in their own order inside a right-to-left paragraph', async () => {
    const { order, line, doc } = await placed(para(`${ALEF} hello world ${DALET}`, '<w:bidi/>'))
    expect(order).toEqual([DALET, 'hello', 'world', ALEF])
    expect(line.bidi).toBe(true)
    expect(doc.sections[0].paragraphs[0].diagnostics ?? []).toEqual([])
  })

  it('still packs a right-to-left line against its right edge', async () => {
    const { line, words } = await placed(para(`${ALEF} ${DALET}`, '<w:bidi/>'))
    const last = words[words.length - 1]
    expect(words.map(seg => seg.text)).toEqual([DALET, ALEF])
    expect(last.penOffset! + last.widthPx).toBeCloseTo(line.widthPx, 6)
    expect(words[0].penOffset!).toBeCloseTo(0, 6)
  })

  it('measures each piece with the levels it is drawn with', async () => {
    const { words, shaper } = await placed(para(`${ALEF} hello ${DALET}`, '<w:bidi/>'))
    const latin = words.find(seg => seg.text === 'hello')!
    // Embedded left-to-right text in a right-to-left paragraph is level 2.
    expect([...latin.style.levels!]).toEqual([2, 2, 2, 2, 2])
    expect(latin.widthPx).toBeCloseTo(shapedFor(shaper, latin.text, latin.style, 'rtl')!.width, 9)
    const hebrew = words.find(seg => seg.text === ALEF)!
    expect([...hebrew.style.levels!]).toEqual([1, 1, 1])
    // A word that is all left to right in a left-to-right paragraph carries nothing.
    const mixed = await placed(para(`abc ${ALEF}`))
    expect(mixed.words.find(seg => seg.text === 'abc')!.style.levels).toBeUndefined()
  })

  it('splits a word at its level boundaries so the line orders across it', async () => {
    // The Hebrew run spans a space and the start of the last word: it reverses as a whole, the space staying inside.
    const { line } = await placed(para(`${ALEF} ${DALET}abc`))
    const visual = line.segs.slice().sort((a, b) => a.penOffset! - b.penOffset!)
    expect(visual.map(seg => seg.text)).toEqual([DALET, ' ', ALEF, 'abc'])
    expect(visual.map(seg => [seg.logical!.start, seg.logical!.end])).toEqual([[4, 7], [3, 4], [0, 3], [7, 10]])
    expect(visual[0].penOffset).toBeCloseTo(0, 6)
    for (let i = 1; i < visual.length; i++) expect(visual[i].penOffset!).toBeCloseTo(visual[i - 1].penOffset! + visual[i - 1].widthPx, 6)
    // Brackets around left-to-right text in a right-to-left paragraph take the paragraph's level and swap sides.
    const brackets = await placed(para(`${ALEF} (hello) ${DALET}`, '<w:bidi/>'))
    expect(brackets.order).toEqual([DALET, ')', 'hello', '(', ALEF])
  })

  it('wraps a mixed word by the widths of the pieces it is placed as', async () => {
    const { shaper } = await loadShaper(options)
    const shaped = withShaper(measurer(), shaper)
    // A measurer whose whole-word answer is far wider than its pieces', as when a font covers only part of the word.
    const word = `${DALET}abc`, calls: string[] = []
    const measure = Object.assign((text: string, style: Parameters<typeof shaped>[1]) => { calls.push(text); return text === word ? 5000 : shaped(text, style) }, shaped)
    // The word follows other text, so the fit check runs: by its pieces it fits on the first line.
    const lines = layoutDocx(await docx(para(`xyz ${word}`)), measure)[0].lines
    expect(lines).toHaveLength(1)
    expect(lines[0].segs.map(seg => seg.text)).toEqual(['xyz', ' ', DALET, 'abc'])
    expect(calls).not.toContain(word)
    expect(lines[0].segs[3].penOffset).toBeCloseTo(lines[0].segs[2].penOffset! + lines[0].segs[2].widthPx, 9)
  })

  it('orders a word\'s pieces inside the word on a line that holds a picture', async () => {
    const { shaper } = await loadShaper(options)
    // Hebrew, digits, Hebrew in a left-to-right paragraph: levels 1, 2, 1, so the two Hebrew pieces swap.
    const doc = await docx(para(`xyz ${ALEF}123${DALET}`))
    const paragraph = doc.sections[0].paragraphs[0]
    paragraph.images = [{ data: new Uint8Array(0), widthEmu: 914400, heightEmu: 914400 }]
    const line = layoutDocx(doc, withShaper(measurer(), shaper))[0].lines[0]
    const visual = line.segs.filter(seg => seg.text.trim()).sort((a, b) => a.penOffset! - b.penOffset!)
    expect(visual.map(seg => seg.text)).toEqual(['xyz', DALET, '123', ALEF])
    // The word keeps its own span: its pieces start where the word started and abut.
    const first = line.segs.find(seg => seg.text === ALEF)!, firstVisual = visual[1]
    expect(firstVisual.penOffset).toBeLessThan(first.penOffset!)
    for (let i = 2; i < visual.length; i++) expect(visual[i].penOffset!).toBeCloseTo(visual[i - 1].penOffset! + visual[i - 1].widthPx, 6)
  })

  it('reports segment reversal only for the placement a layout used', async () => {
    const { shaper } = await loadShaper(options)
    const doc = await docx(para(`${ALEF} hello world ${DALET}`, '<w:bidi/>'))
    const paragraph = doc.sections[0].paragraphs[0]
    layoutDocx(doc, measurer())
    expect(paragraph.diagnostics?.map(d => d.feature)).toEqual(['bidi-mixed-run-order'])
    // The same document laid out with a shaper is ordered, so the earlier report is withdrawn.
    layoutDocx(doc, withShaper(measurer(), shaper))
    expect(paragraph.diagnostics ?? []).toEqual([])
  })

  it('orders a right-to-left line that holds a picture, keeping left-to-right words in order', async () => {
    const { shaper } = await loadShaper(options)
    const doc = await docx(para(`${ALEF} abc def ${ALEF}123${DALET}`, '<w:bidi/>'))
    const paragraph = doc.sections[0].paragraphs[0]
    paragraph.images = [{ data: new Uint8Array(0), widthEmu: 914400, heightEmu: 914400 }]
    const line = layoutDocx(doc, withShaper(measurer(), shaper))[0].lines[0]
    const visual = line.segs.filter(seg => seg.text.trim()).sort((a, b) => a.penOffset! - b.penOffset!).map(seg => seg.text)
    expect(visual).toEqual([DALET, '123', ALEF, 'abc', 'def', ALEF])
    expect(paragraph.diagnostics ?? []).toEqual([])
  })

  it('a shaper without levels still shapes; its lines are placed as without one', async () => {
    const { shaper } = await loadShaper(options)
    const { levels: _levels, ...old } = shaper!
    const measure = withShaper(measurer(), old)
    expect(measure.levels).toBeUndefined()
    const line = layoutDocx(await docx(para(`${ALEF} hello world ${DALET}`, '<w:bidi/>')), measure)[0].lines[0]
    expect(line.segs.filter(seg => seg.text.trim()).sort((a, b) => a.penOffset! - b.penOffset!).map(seg => seg.text)).toEqual([DALET, 'world', 'hello', ALEF])
  })

  it('puts a space that ends the line inside a word at the line\'s end', async () => {
    // An en space is not a break for the tokenizer, so it is measured with the Hebrew word before it. Followed by more
    // Hebrew it resolves to level 1, but where the line wraps after it, it takes the paragraph's level (rule L1): it
    // must end up after both Hebrew words, not between them.
    const word = `${DALET}\u2002`, tail = Array.from({ length: 30 }, () => DALET).join(' ')
    const { shaper } = await loadShaper(options)
    const measure = withShaper(measurer(), shaper)
    // Grow the text before the words until the en space is the last thing on its line.
    let found: ReturnType<typeof layoutDocx>[number]['lines'][number] | undefined
    for (let n = 1; n < 120 && !found; n++) {
      const lines = layoutDocx(await docx(para(`${'x '.repeat(n)}${ALEF} ${word} ${tail}`)), measure)[0].lines
      found = lines.find(line => line.segs.at(-1)!.text === '\u2002' || line.segs.at(-1)!.text === word)
    }
    expect(found).toBeDefined()
    const visual = found!.segs.slice().sort((a, b) => a.penOffset! - b.penOffset!).map(seg => seg.text)
    expect(visual.slice(-4)).toEqual([DALET, ' ', ALEF, '\u2002'])
    const space = found!.segs.find(seg => seg.text === '\u2002')!, hebrew = found!.segs.filter(seg => seg.text === DALET).at(-1)!
    expect(space.style.levels).toBeUndefined()
    expect([...hebrew.style.levels!]).toEqual([1, 1, 1])
    expect([hebrew.logical!.end - hebrew.logical!.start, space.logical!.end - space.logical!.start]).toEqual([3, 1])
    expect(space.penOffset! + space.widthPx).toBeCloseTo(found!.widthPx, 6)
  })

  it('draws a piece the shaper cannot set by the canvas in the piece\'s own direction', async () => {
    const { shaper } = await loadShaper(options)
    // A shaper that resolves levels but has no font for anything: every piece falls back to the canvas.
    const bare = { ...shaper!, covers: () => false, shape: () => undefined, fontBox: () => undefined }
    const canvas = createCanvas(816, 1056), ctx = canvas.getContext('2d') as unknown as CanvasRenderingContext2D
    const pages = layoutDocx(await docx(para(`${ALEF}(123) abc`)), withShaper(measurer(), bare))
    expect(pages[0].lines[0].segs.map(seg => seg.text)).toEqual([`${ALEF}(`, '123', ')', ' ', 'abc'])
    const drawn: [string, string][] = []
    const fillText = ctx.fillText.bind(ctx)
    ctx.fillText = (...args: Parameters<typeof fillText>) => { drawn.push([args[0], ctx.direction]); fillText(...args) }
    renderPages(pages, ctx, [], { shaper: bare })
    expect(drawn).toEqual([[`${ALEF}(`, 'rtl'], ['123', 'ltr'], [')', 'rtl'], [' ', 'ltr'], ['abc', 'ltr']])
    expect(ctx.direction).toBe('ltr')
  })

  it('leaves text with nothing right to left alone', async () => {
    const shaped = await placed(para('one two three'))
    expect(shaped.order).toEqual(['one', 'two', 'three'])
    expect(shaped.words.every(seg => seg.style.levels === undefined)).toBe(true)
  })

  it('without a shaper a right-to-left paragraph is only reversed, and says so', async () => {
    const { order, doc } = await placed(para(`${ALEF} hello world ${DALET}`, '<w:bidi/>'), false)
    expect(order).toEqual([DALET, 'world', 'hello', ALEF])
    expect(doc.sections[0].paragraphs[0].diagnostics?.[0]?.feature).toBe('bidi-mixed-run-order')
  })
})
