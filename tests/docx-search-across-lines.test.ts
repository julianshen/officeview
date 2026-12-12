// @vitest-environment node
import { readFileSync } from 'node:fs'
import { join } from 'node:path'
import JSZip from 'jszip'
import { createCanvas } from 'canvas'
import { describe, expect, it } from 'vitest'
import type { MathFont } from '@officeview/omml'
import { buildTextIndex, findMatches, type SearchMatch, type TextIndex } from '../src/core/search'
import { textForRange } from '../src/core/selection'
import { parseXmlOrdered } from '../src/core/xml'
import { OfficePackage } from '../src/core/zip'
import { createMeasurer, layoutDocx, renderPages, type LineBox, type MeasureFn, type PageLayout, type RunStyle } from '../src/docx/layout'
import { loadMathFont, mathContextOf } from '../src/docx/math-font'
import { parseDocx, parseParagraph } from '../src/docx/parse'
import type { DocxDocument, DocxParagraph } from '../src/docx/types'
import { FLOAT_CASES, floatWrapDocx } from './fixtures/word-float-wrap/docs'

const NS = 'xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math" xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"'
const TYPES = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>`
const ROOT_RELS = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>`
const FONT = '<w:rFonts w:ascii="Times New Roman" w:hAnsi="Times New Roman" w:cs="Times New Roman"/><w:sz w:val="24"/>'
const STYLE: RunStyle = { fontFamily: 'Times New Roman', fontSizePt: 12, bold: false, italic: false }
const r = (t: string, rpr = '') => `<w:r><w:rPr>${FONT}${rpr}</w:rPr><w:t xml:space="preserve">${t}</w:t></w:r>`
const p = (runs: string, ppr = '') => `<w:p><w:pPr><w:spacing w:before="0" w:after="0"/>${ppr}</w:pPr>${runs}</w:p>`
const mr = (t: string) => `<m:r><m:t>${t}</m:t></m:r>`
/** πr², linear text `πr^2`. */
const AREA = `<m:oMath>${mr('π')}<m:sSup><m:e>${mr('r')}</m:e><m:sup>${mr('2')}</m:sup></m:sSup></m:oMath>`
/** Numbered words: prefix001 prefix002 ... */
const words = (prefix: string, count: number, sep = ' ') => Array.from({ length: count }, (_, i) => `${prefix}${String(i + 1).padStart(3, '0')}`).join(sep)

/** A Letter-high page whose text column is `columnPx` wide (1 inch margins). */
async function load(body: string, columnPx = 624): Promise<DocxDocument> {
  const pageTwips = Math.round(columnPx * 15) + 2880
  const sect = `<w:sectPr><w:pgSz w:w="${pageTwips}" w:h="15840"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/></w:sectPr>`
  const zip = new JSZip()
  zip.file('[Content_Types].xml', TYPES)
  zip.file('_rels/.rels', ROOT_RELS)
  zip.file('word/document.xml', `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:document ${NS}><w:body>${body}${sect}</w:body></w:document>`)
  return parseDocx(await OfficePackage.load(await zip.generateAsync({ type: 'uint8array' })))
}
const para = (body: string): DocxParagraph => parseParagraph(parseXmlOrdered(`<w:p ${NS}>${body}</w:p>`))
const measure = (): MeasureFn => createMeasurer(createCanvas(10, 10).getContext('2d') as unknown as CanvasRenderingContext2D)
const indexOf = (pages: PageLayout[]): Promise<TextIndex> =>
  buildTextIndex(pages.map(page => ({ spec: { widthPx: page.widthPx, heightPx: page.heightPx }, paint: c => renderPages([page], c) })))
const distinct = (values: number[]) => [...new Set(values.map(v => Math.round(v * 100) / 100))]
const lineWords = (line: LineBox) => line.segs.map(seg => seg.text).filter(text => text.trim().length > 0)

/**
 * Two words on either side of a wrap: the last word of one laid-out line and the first of the next line of the same
 * paragraph, which must be consecutive words of `all` (so the wrap is between them, not a paragraph end).
 */
function wrapPair(lines: LineBox[], all: string[]): [string, string] {
  for (let i = 0; i + 1 < lines.length; i++) {
    const a = lineWords(lines[i]), b = lineWords(lines[i + 1])
    if (!a.length || !b.length) continue
    const at = all.indexOf(a[a.length - 1])
    if (at >= 0 && all[at + 1] === b[0]) return [a[a.length - 1], b[0]]
  }
  throw new Error('no wrap between consecutive words')
}
/** The same, read from the index's lines (for content laid out at paint time, like headers). */
function wrapPairInIndex(index: TextIndex, all: string[]): [string, string] {
  for (const page of index.pages) {
    const lines = [...page.lines].sort((a, b) => a.y - b.y)
    for (let i = 0; i + 1 < lines.length; i++) {
      const a = lines[i].text.trim().split(/\s+/), b = lines[i + 1].text.trim().split(/\s+/)
      const at = all.indexOf(a[a.length - 1])
      if (at >= 0 && all[at + 1] === b[0]) return [a[a.length - 1], b[0]]
    }
  }
  throw new Error('no wrap between consecutive words in the index')
}

/** Every recorded segment's range names exactly its own text in the paragraph source. */
function expectOffsets(lines: LineBox[]): void {
  for (const line of lines) {
    for (const seg of line.segs) {
      if (!seg.text) continue
      expect(seg.logical, `segment ${JSON.stringify(seg.text)} has a range`).toBeDefined()
      const { source, start, end } = seg.logical!
      const expected = seg.softHyphen ? seg.text.slice(0, -1) : seg.text
      const actual = source.text.slice(start, end)
      expect(actual === expected || (actual === '\t' && seg.text === ' ')).toBe(true)
    }
  }
}

const rectYs = (match: SearchMatch) => distinct(match.rects.map(rect => rect.y))

describe('Word paragraphs record source ranges', () => {
  it('a phrase across a wrap is found once with rects on both lines', async () => {
    const all = words('w', 40).split(' ')
    const doc = await load(p(r(all.join(' '))), 300)
    const pages = layoutDocx(doc, measure())
    const [a, b] = wrapPair(pages[0].lines, all)
    expectOffsets(pages[0].lines)
    const index = await indexOf(pages)
    const found = findMatches(index, `${a} ${b}`)
    expect(found).toHaveLength(1)
    expect(rectYs(found[0])).toHaveLength(2)
  })

  it('row pieces beside a centred float', async () => {
    const doc = await parseDocx(await OfficePackage.load(await floatWrapDocx([FLOAT_CASES.find(c => c.name === 'square-middle')!])))
    const pages = layoutDocx(doc, measure())
    const lines = pages[0].lines
    // a row cut in two by the picture: two lines at one height, left piece first
    const row = lines.findIndex((line, i) => i + 1 < lines.length && Math.abs(lines[i + 1].yPx - line.yPx) < 0.01 && lines[i + 1].xPx > line.xPx)
    expect(row).toBeGreaterThanOrEqual(0)
    const left = lineWords(lines[row]), right = lineWords(lines[row + 1])
    const a = left[left.length - 1], b = right[0]
    expect(Number(b.slice(1))).toBe(Number(a.slice(1)) + 1)
    expectOffsets(lines)
    const found = findMatches(await indexOf(pages), `${a} ${b}`)
    expect(found).toHaveLength(1)
    expect(distinct(found[0].rects.map(rect => rect.y))).toHaveLength(1)
    // highlighted in both pieces, with the picture's gap between them
    const sorted = [...found[0].rects].sort((x, y) => x.x - y.x)
    const gaps = sorted.slice(1).map((rect, i) => rect.x - (sorted[i].x + sorted[i].width))
    expect(Math.max(...gaps)).toBeGreaterThan(100)
  })

  it('soft hyphen: the whole word is found and the painted hyphen is not in the source', async () => {
    const m = measure()
    // the column fits "aa hyphen-" but not "aa hyphenation": the word breaks at its soft hyphen
    const column = (m('aa hyphen-', STYLE) + m('aa hyphenation', STYLE)) / 2
    const doc = await load(p(`<w:r><w:rPr>${FONT}</w:rPr><w:t xml:space="preserve">aa hyphen</w:t><w:softHyphen/><w:t>ation bb</w:t></w:r>`), column)
    const pages = layoutDocx(doc, m)
    const lines = pages[0].lines
    expect(lines.length).toBeGreaterThanOrEqual(2)
    expect(lines[0].segs.map(seg => seg.text)).toContain('hyphen-')
    expectOffsets(lines)
    const index = await indexOf(pages)
    expect(findMatches(index, 'hyphenation')).toHaveLength(1)
    const page = index.pages[0]
    const last = page.lines.length - 1
    const copied = textForRange(index, { start: { pageIndex: 0, lineIndex: 0, charIndex: 0 }, end: { pageIndex: 0, lineIndex: last, charIndex: page.lines[last].text.length } })
    expect(copied).toContain('hyphenation')
    expect(copied).not.toContain('-')
  })

  it('tab and manual line break are boundaries', async () => {
    for (const between of [`<w:r><w:rPr>${FONT}</w:rPr><w:tab/></w:r>`, `<w:r><w:rPr>${FONT}</w:rPr><w:br/></w:r>`]) {
      const doc = await load(p(`${r('a')}${between}${r('b')}`))
      const pages = layoutDocx(doc, measure())
      expectOffsets(pages[0].lines)
      const index = await indexOf(pages)
      expect(findMatches(index, 'a b')).toHaveLength(0)
      expect(findMatches(index, 'a')).toHaveLength(1)
      expect(findMatches(index, 'b')).toHaveLength(1)
    }
  })

  it('right-to-left paragraph wrap', async () => {
    const letters = 'אבגדהוזחטיכלמנסעפצקרשת'
    const all = Array.from({ length: 40 }, (_, i) => `${letters[i % 22]}${letters[(i * 7 + 3) % 22]}${letters[Math.floor(i / 22)]}ם`)
    const doc = await load(p(r(all.join(' '), '<w:rtl/>'), '<w:bidi/>'), 200)
    const pages = layoutDocx(doc, measure())
    expect(pages[0].lines[0].bidi).toBe(true)
    const [a, b] = wrapPair(pages[0].lines, all)
    expectOffsets(pages[0].lines)
    const found = findMatches(await indexOf(pages), `${a} ${b}`)
    expect(found).toHaveLength(1)
    expect(rectYs(found[0])).toHaveLength(2)
  })

  it('superscript highlight sits where it is painted', async () => {
    // a 17 pt superscript draws at about 12 pt (0.7), raised 0.35 of that above the 12 pt text's baseline
    const doc = await load(p(`${r('base ')}<w:r><w:rPr>${FONT.replace('w:val="24"', 'w:val="34"')}<w:vertAlign w:val="superscript"/></w:rPr><w:t>sup</w:t></w:r>`))
    const pages = layoutDocx(doc, measure())
    expectOffsets(pages[0].lines)
    const index = await indexOf(pages)
    const base = findMatches(index, 'base')[0].rects[0]
    const sup = findMatches(index, 'sup')[0].rects[0]
    expect(base.y - sup.y).toBeGreaterThan(2)
    const line = pages[0].lines[0]
    const seg = line.segs.find(s => s.text === 'sup')!
    const painted = line.baselinePx! - seg.style.fontSizePt * 0.35
    expect(sup.y + sup.height).toBeCloseTo(painted + seg.style.fontSizePt * (96 / 72) * 0.25, 3)
  })

  it('equation text is found once and a phrase can run into it', async () => {
    const font: MathFont = await loadMathFont(async () => new Uint8Array(readFileSync(join(process.cwd(), 'packages/omml/fonts/STIXTwoMath-Regular.otf'))))
    const doc = await load(p(`${r('Area ')}${AREA}${r(' m')}`))
    const pages = layoutDocx(doc, measure(), { math: mathContextOf(doc, font) })
    expect(pages[0].lines[0].segs.some(seg => seg.math)).toBe(true)
    expectOffsets(pages[0].lines)
    const index = await indexOf(pages)
    expect(findMatches(index, 'πr^2')).toHaveLength(1)
    expect(findMatches(index, 'Area πr^2')).toHaveLength(1)
  })

  it('hyperlink text joins phrases', async () => {
    const m = measure()
    const column = (m('see the', STYLE) + m('see the guide', STYLE)) / 2
    const doc = await load(p(`${r('see ')}<w:hyperlink w:anchor="x">${r('the guide')}</w:hyperlink>${r(' here')}`), column)
    const pages = layoutDocx(doc, m)
    const lines = pages[0].lines
    expect(lineWords(lines[0])).toEqual(['see', 'the'])
    expect(lineWords(lines[1])[0]).toBe('guide')
    expectOffsets(lines)
    const found = findMatches(await indexOf(pages), 'the guide here')
    expect(found).toHaveLength(1)
    expect(rectYs(found[0]).length).toBeGreaterThanOrEqual(2)
  })

  it('table cell, header and footnote wrap', async () => {
    const cell = words('c', 30).split(' '), head = words('h', 60).split(' '), note = words('f', 25).split(' ')
    const doc = await load(
      `<w:tbl><w:tblGrid><w:gridCol w:w="2000"/></w:tblGrid><w:tr><w:tc><w:tcPr><w:tcW w:w="2000" w:type="dxa"/></w:tcPr>${p(r(cell.join(' ')))}</w:tc></w:tr></w:tbl>`
      + p(`${r('Body')}<w:r><w:rPr>${FONT}</w:rPr><w:footnoteReference w:id="1"/></w:r>`))
    const noteParagraph = para(r(note.join(' ')))
    // Footnote space is estimated at one line per paragraph: a short second paragraph makes room for the wrapped first.
    const spare = para(r('end'))
    doc.footnotes = [{ id: 1, paragraphs: [noteParagraph, spare], blocks: [{ kind: 'p', paragraph: noteParagraph }, { kind: 'p', paragraph: spare }] }]
    doc.sections[0].headerBlocks = [{ kind: 'p', paragraph: para(r(head.join(' '))) }]
    const pages = layoutDocx(doc, measure())
    const cellPair = wrapPair(pages[0].lines, cell)
    const notePair = wrapPair(pages[0].footnotes!.lines, note)
    expectOffsets(pages[0].lines)
    expectOffsets(pages[0].footnotes!.lines)
    const index = await indexOf(pages)
    const headPair = wrapPairInIndex(index, head)
    for (const [a, b] of [cellPair, notePair, headPair]) {
      const found = findMatches(index, `${a} ${b}`)
      expect(found, `${a} ${b}`).toHaveLength(1)
      expect(rectYs(found[0])).toHaveLength(2)
    }
  })

  it('justified wrap', async () => {
    const all = words('w', 40).split(' ')
    const doc = await load(p(r(all.join(' ')), '<w:jc w:val="both"/>'), 300)
    const pages = layoutDocx(doc, measure())
    const lines = pages[0].lines
    const [a, b] = wrapPair(lines, all)
    expectOffsets(lines)
    const before = all[all.indexOf(a) - 1]
    const found = findMatches(await indexOf(pages), `${before} ${a} ${b}`)
    expect(found).toHaveLength(1)
    expect(rectYs(found[0])).toHaveLength(2)
    // On the stretched line the highlight runs unbroken over the widened space between `before` and `a`.
    const first = found[0].rects.filter(rect => Math.abs(rect.y - found[0].rects[0].y) < 0.01).sort((x, y) => x.x - y.x)
    expect(first.length).toBeGreaterThanOrEqual(2)
    const space = lines.flatMap(line => line.segs).find(seg => seg.text === ' ' && seg.logical && seg.logical.start === all.join(' ').indexOf(` ${a} `))!
    expect(space).toBeDefined()
    for (let i = 0; i + 1 < first.length; i++) expect(first[i + 1].x - (first[i].x + first[i].width)).toBeLessThan(0.5)
    expect(first[first.length - 1].x + first[first.length - 1].width - first[0].x).toBeGreaterThan(
      measure()(`${before} ${a}`, STYLE) + 1)
  })

  it('several spaces at a wrap', async () => {
    const all = words('w', 40).split(' ')
    const text = all.join('   ')
    const doc = await load(p(r(text)), 300)
    const pages = layoutDocx(doc, measure())
    const lines = pages[0].lines
    const [a, b] = wrapPair(lines, all)
    expectOffsets(lines)
    // the second line's first word keeps its own offset: dropped spaces leave a gap, nothing shifts
    const bSeg = lines.flatMap(line => line.segs).find(seg => seg.text === b)!
    expect(bSeg.logical!.start).toBe(text.indexOf(b))
    const index = await indexOf(pages)
    expect(findMatches(index, `${a}   ${b}`)).toHaveLength(1)
    const last = all[all.length - 1]
    expect(findMatches(index, last)).toHaveLength(1)
  })

  it('list item wrap', async () => {
    const all = words('w', 40).split(' ')
    const doc = await load(p(r(all.join(' '))), 300)
    const paragraph = (doc.sections[0].blocks![0] as { paragraph: DocxParagraph }).paragraph
    paragraph.listMarker = '1.'
    const pages = layoutDocx(doc, measure())
    const lines = pages[0].lines
    expect(lines[0].marker?.text).toBe('1.')
    const [a, b] = wrapPair(lines, all)
    expectOffsets(lines)
    const index = await indexOf(pages)
    expect(findMatches(index, '1.')).toHaveLength(1)
    const found = findMatches(index, `${all[0]} ${all[1]}`)
    expect(found).toHaveLength(1)
    const markerX = lines[0].xPx - lines[0].marker!.widthPx
    expect(found[0].rects.every(rect => rect.x >= lines[0].xPx - 0.5)).toBe(true)
    expect(found[0].rects.every(rect => rect.x + rect.width <= markerX || rect.x >= lines[0].xPx - 0.5)).toBe(true)
    const across = findMatches(index, `${a} ${b}`)
    expect(across).toHaveLength(1)
    expect(rectYs(across[0])).toHaveLength(2)
  })

  it('paint is unchanged on a plain context', async () => {
    const m = measure()
    const column = (m('aa hyphen-', STYLE) + m('aa hyphenation', STYLE)) / 2
    const doc = await load(
      p(`<w:r><w:rPr>${FONT}</w:rPr><w:t xml:space="preserve">aa hyphen</w:t><w:softHyphen/><w:t>ation bb</w:t></w:r>`)
      + p(`${r('base ')}${r('sup', '<w:vertAlign w:val="superscript"/>')}${r('a')}<w:r><w:rPr>${FONT}</w:rPr><w:tab/></w:r>${r('b')}`)
      + p(r(words('w', 30))), column)
    const pages = layoutDocx(doc, m)
    const base = createCanvas(816, 1056).getContext('2d') as unknown as CanvasRenderingContext2D
    const fills: unknown[][] = []
    const ctx = new Proxy(base as unknown as object, {
      get(target, prop) {
        const value = (target as Record<string | symbol, unknown>)[prop]
        if (typeof value !== 'function') return value
        return (...args: unknown[]) => {
          if (prop === 'fillText') fills.push(args)
          return (value as (...a: unknown[]) => unknown).apply(target, args)
        }
      },
      set(target, prop, value) { (target as Record<string | symbol, unknown>)[prop] = value; return true },
    }) as unknown as CanvasRenderingContext2D
    renderPages(pages, ctx)
    const segs = pages.flatMap(page => page.lines.flatMap(line => line.segs)).filter(seg => !seg.math)
    expect(segs.some(seg => seg.text === 'hyphen-')).toBe(true)
    expect(fills.map(args => args[0])).toEqual(segs.map(seg => seg.text))
  })
})
