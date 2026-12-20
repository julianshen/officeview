// @vitest-environment node
import JSZip from 'jszip'
import { createCanvas } from 'canvas'
import { describe, expect, it } from 'vitest'
import { buildTextIndex, findMatches, type TextIndex } from '../src/core/search'
import { parseXmlOrdered } from '../src/core/xml'
import { OfficePackage } from '../src/core/zip'
import { createMeasurer, layoutDocx, renderPages, type LineBox, type MeasureFn, type PageLayout } from '../src/docx/layout'
import { parseDocx, parseParagraph } from '../src/docx/parse'
import type { DocxDocument, DocxParagraph } from '../src/docx/types'

const NS = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"'
const PIC_NS = `${NS} xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"`
const TYPES = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>`
const ROOT_RELS = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>`
const FONT = '<w:rFonts w:ascii="Times New Roman" w:hAnsi="Times New Roman" w:cs="Times New Roman"/><w:sz w:val="24"/>'
const r = (t: string) => `<w:r><w:rPr>${FONT}</w:rPr><w:t xml:space="preserve">${t}</w:t></w:r>`
const ref = (id: number) => `<w:r><w:rPr>${FONT}</w:rPr><w:footnoteReference w:id="${id}"/></w:r>`
const p = (runs: string) => `<w:p><w:pPr><w:spacing w:before="0" w:after="0"/></w:pPr>${runs}</w:p>`
const words = (prefix: string, count: number) => Array.from({ length: count }, (_, i) => `${prefix}${String(i + 1).padStart(3, '0')}`)

const REL_HEAD = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">`

/**
 * A Letter-high page (no header/footer) whose text column is `columnPx` wide. `footnotes` is the body of
 * word/footnotes.xml; `files` adds package parts (pictures, their relationships).
 */
async function load(body: string, columnPx = 624, footnotes?: string, files: Record<string, string | Uint8Array> = {}): Promise<DocxDocument> {
  const pageTwips = Math.round(columnPx * 15) + 2880
  const sect = `<w:sectPr><w:pgSz w:w="${pageTwips}" w:h="15840"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/></w:sectPr>`
  const zip = new JSZip()
  zip.file('[Content_Types].xml', TYPES)
  zip.file('_rels/.rels', ROOT_RELS)
  zip.file('word/document.xml', `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:document ${NS}><w:body>${body}${sect}</w:body></w:document>`)
  if (footnotes !== undefined) {
    zip.file('word/_rels/document.xml.rels', `${REL_HEAD}<Relationship Id="rIdFn" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/footnotes" Target="footnotes.xml"/></Relationships>`)
    zip.file('word/footnotes.xml', `<w:footnotes ${PIC_NS}>${footnotes}</w:footnotes>`)
  }
  for (const [path, data] of Object.entries(files)) zip.file(path, data)
  return parseDocx(await OfficePackage.load(await zip.generateAsync({ type: 'uint8array' })))
}
const para = (body: string): DocxParagraph => parseParagraph(parseXmlOrdered(`<w:p ${NS}>${body}</w:p>`))
const measure = (): MeasureFn => createMeasurer(createCanvas(10, 10).getContext('2d') as unknown as CanvasRenderingContext2D)
const lineWords = (lines: LineBox[]) => lines.flatMap(line => line.segs.map(seg => seg.text)).join(' ').split(/\s+/).filter(Boolean)
const note = (id: number, ...paragraphs: DocxParagraph[]) =>
  ({ id, paragraphs, blocks: paragraphs.map(paragraph => ({ kind: 'p' as const, paragraph })) })

describe('footnotes at their measured height', () => {
  it('a wrapped footnote on a half-empty page shows every line', async () => {
    const text = words('f', 40)
    const doc = await load(p(r('Body text') + ref(1)), 300)
    const noteParagraph = para(r(text.join(' ')))
    doc.footnotes = [note(1, noteParagraph)]
    const pages = layoutDocx(doc, measure())
    const lines = pages[0].footnotes!.lines
    expect(lines.length).toBeGreaterThanOrEqual(3)
    expect(lineWords(lines)).toEqual(text)
    expect(pages[0].diagnostics ?? []).not.toContain('footnote-overflow')
    const last = lines[lines.length - 1]
    expect(last.yPx + last.heightPx).toBeLessThanOrEqual(pages[0].heightPx - 96 + 1e-6)
  })
})

/** Body paragraphs b001..; `refs` puts footnote references on paragraphs; a page break precedes paragraph `breakBefore`. */
function body(count: number, refs: Record<number, number> = {}, breakBefore?: number): string {
  return words('b', count).map((w, i) => {
    const ppr = `<w:pPr><w:spacing w:before="0" w:after="0"/>${i === breakBefore ? '<w:pageBreakBefore/>' : ''}</w:pPr>`
    return `<w:p>${ppr}${r(w)}${refs[i] !== undefined ? ref(refs[i]) : ''}</w:p>`
  }).join('')
}
const FILLERS = 90
/** Index of the last filler paragraph on page 1 whose bottom leaves `room` px above the note-area bottom (after the 12 px gap). */
async function fillerEndingWithRoom(room: number): Promise<number> {
  const pages = layoutDocx(await load(body(FILLERS)), measure())
  const bottom = pages[0].heightPx - 96
  const lines = pages[0].lines
  let k = -1
  lines.forEach((line, i) => { if (line.yPx + line.heightPx + 12 <= bottom - room) k = i })
  return k
}
const noteText = words('f', 120)
/** Body paragraphs on page 2, few enough to leave its note area room for the continued lines. */
const AFTER = 10
/** Page 1 ends `room` px short of its note bottom with a reference to note 1 (120 words); page 2 carries on. */
async function continued(room = 45, extra: { secondNote?: boolean } = {}) {
  const k = await fillerEndingWithRoom(room)
  const refs: Record<number, number> = { [k]: 1 }
  if (extra.secondNote) refs[k + 3] = 2
  const doc = await load(body(k + 1 + AFTER, refs, k + 1))
  doc.footnotes = [note(1, para(r(noteText.join(' ')))), ...(extra.secondNote ? [note(2, para(r('second note')))] : [])]
  return { doc, pages: layoutDocx(doc, measure()), k }
}
const indexOf = (pages: PageLayout[]): Promise<TextIndex> =>
  buildTextIndex(pages.map(page => ({ spec: { widthPx: page.widthPx, heightPx: page.heightPx }, paint: c => renderPages([page], c) })))

describe('footnotes continue onto the next page', () => {
  it('a footnote on a full page continues at the top of the next page', async () => {
    const { pages } = await continued()
    const first = pages[0].footnotes!.lines, second = pages[1].footnotes!.lines
    expect(first.length).toBeGreaterThan(0)
    expect(second.length).toBeGreaterThan(0)
    expect([...lineWords(first), ...lineWords(second)]).toEqual(noteText)
    for (const page of pages.slice(0, 2)) {
      expect(page.diagnostics ?? []).not.toContain('footnote-overflow')
      const last = page.footnotes!.lines.at(-1)!
      expect(last.yPx + last.heightPx).toBeLessThanOrEqual(page.heightPx - 96 + 1e-6)
    }
    expect(pages[0].footnotes!.separator!.widthPx).toBe(144)
    expect(pages[1].footnotes!.separator!.widthPx).toBeCloseTo(624)
  })

  it("the next page's own footnote follows the continued lines", async () => {
    const { pages } = await continued(45, { secondNote: true })
    const lines = pages[1].footnotes!.lines
    const words2 = lineWords(lines)
    expect(words2.slice(-2)).toEqual(['second', 'note'])
    expect([...lineWords(pages[0].footnotes!.lines), ...words2.slice(0, -2)]).toEqual(noteText)
    const own = lines.findIndex(line => line.segs.some(seg => seg.text.includes('second')))
    for (const line of lines.slice(0, own)) expect(line.yPx).toBeLessThan(lines[own].yPx)
  })

  it('a footnote that starts with a table and has no room moves wholly to the next page', async () => {
    const k = await fillerEndingWithRoom(0)
    const row = (i: number) => `<w:tr><w:tc><w:tcPr><w:tcW w:w="2000" w:type="dxa"/></w:tcPr>${p(r(`row${i}`))}</w:tc></w:tr>`
    const table = `<w:tbl><w:tblGrid><w:gridCol w:w="2000"/></w:tblGrid>${[1, 2].map(row).join('')}</w:tbl>`
    const doc = await load(body(k + 1 + AFTER, { [k]: 1 }, k + 1), 624, `<w:footnote w:id="1">${table}${p(r('after table'))}</w:footnote>`)
    const pages = layoutDocx(doc, measure())
    expect(pages[0].footnotes).toBeUndefined()
    expect(lineWords(pages[1].footnotes!.lines)).toEqual(['row1', 'row2', 'after', 'table'])
    // moved, not continued: the ordinary short separator
    expect(pages[1].footnotes!.separator!.widthPx).toBe(144)
    for (const page of pages) expect(page.diagnostics ?? []).not.toContain('footnote-overflow')
  })

  it('a short footnote on each full page stays on its own page', async () => {
    const perPage = (await layoutDocx(await load(body(FILLERS)), measure()))[0].lines.length
    // the last body line of each of 6 full pages references a one-word note
    const refs: Record<number, number> = {}
    for (let i = 0; i < 6; i++) refs[(i + 1) * perPage - 1] = i + 1
    const doc = await load(body(perPage * 6 + 2, refs))
    doc.footnotes = Array.from({ length: 6 }, (_, i) => note(i + 1, para(r(`note${i + 1}`))))
    const pages = layoutDocx(doc, measure())
    for (let i = 0; i < 6; i++) {
      const own = pages.findIndex(page => page.lines.some(line => line.segs.some(seg => seg.run.footnoteReference?.id === i + 1)))
      expect(lineWords(pages[own].footnotes?.lines ?? []), `note${i + 1}`).toContain(`note${i + 1}`)
    }
    for (const page of pages) expect(page.diagnostics ?? []).not.toContain('footnote-overflow')
  })

  it('a continuation off the last body page gets pages of its own', async () => {
    const k = await fillerEndingWithRoom(45)
    const doc = await load(body(k + 1, { [k]: 1 }))
    doc.footnotes = [note(1, para(r(noteText.join(' '))))]
    const pages = layoutDocx(doc, measure())
    expect(pages).toHaveLength(2)
    expect(pages[0].lines).toHaveLength(k + 1)
    expect(pages[1].lines).toHaveLength(0)
    const first = pages[0].footnotes!.lines, second = pages[1].footnotes!.lines
    expect(first.length).toBeGreaterThan(0)
    expect(second.length).toBeGreaterThan(0)
    expect([...lineWords(first), ...lineWords(second)]).toEqual(noteText)
    for (const page of pages) {
      expect(page.diagnostics ?? []).not.toContain('footnote-overflow')
      const last = page.footnotes!.lines.at(-1)!
      expect(last.yPx + last.heightPx).toBeLessThanOrEqual(page.heightPx - 96 + 1e-6)
    }
  })

  it('a picture on a continued line paints on the next page', async () => {
    const k = await fillerEndingWithRoom(45)
    const png = new Uint8Array([0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a])
    const picPara = `<w:p><w:r><w:drawing><wp:inline><wp:extent cx="914400" cy="609600"/><wp:docPr id="1" name="pic"/><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:pic><pic:nvPicPr><pic:cNvPr id="1" name="pic"/><pic:cNvPicPr/></pic:nvPicPr><pic:blipFill><a:blip r:embed="rImg1"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill><pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="914400" cy="609600"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr></pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing></w:r></w:p>`
    const doc = await load(body(k + 1 + AFTER, { [k]: 1 }, k + 1), 624,
      `<w:footnote w:id="1">${p(r(noteText.join(' ')))}${picPara}</w:footnote>`,
      { 'word/_rels/footnotes.xml.rels': `${REL_HEAD}<Relationship Id="rImg1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/note.png"/></Relationships>`, 'word/media/note.png': png })
    const pages = layoutDocx(doc, measure())
    expect(pages[0].images).toHaveLength(0)
    expect(pages[1].images).toHaveLength(1)
    const image = pages[1].images[0]
    const area = pages[1].footnotes!.lines
    expect(image.yPx).toBeGreaterThanOrEqual(area[0].yPx - 1e-6)
    expect(image.yPx + image.heightPx).toBeLessThanOrEqual(pages[1].heightPx - 96 + 1e-6)
  })

  it('a footnote line taller than any note area is dropped and later notes still show', async () => {
    const k = await fillerEndingWithRoom(45)
    const png = new Uint8Array([0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a])
    // a 9.5 inch picture: taller than the note area of any Letter page
    const tall = `<w:p><w:r><w:drawing><wp:inline><wp:extent cx="914400" cy="8686800"/><wp:docPr id="1" name="pic"/><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:pic><pic:nvPicPr><pic:cNvPr id="1" name="pic"/><pic:cNvPicPr/></pic:nvPicPr><pic:blipFill><a:blip r:embed="rImg1"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill><pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="914400" cy="8686800"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr></pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing></w:r></w:p>`
    const doc = await load(body(k + 1 + AFTER, { [k]: 1, [k + 3]: 2 }, k + 1), 624,
      `<w:footnote w:id="1">${tall}</w:footnote><w:footnote w:id="2">${p(r('second note'))}</w:footnote>`,
      { 'word/_rels/footnotes.xml.rels': `${REL_HEAD}<Relationship Id="rImg1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/note.png"/></Relationships>`, 'word/media/note.png': png })
    const pages = layoutDocx(doc, measure())
    expect(pages[0].diagnostics ?? []).toContain('footnote-overflow')
    expect(lineWords(pages[1].footnotes!.lines)).toEqual(['second', 'note'])
    expect(pages.flatMap(page => page.images)).toHaveLength(0)
  })

  it('a note referenced on the first of many full body pages fits whole on that page', async () => {
    // eight full pages of body; the body leaves page 1 room for the whole note, so nothing continues
    const doc = await load(body(FILLERS * 4, { 0: 1 }))
    doc.footnotes = [note(1, para(r(noteText.join(' '))))]
    const pages = layoutDocx(doc, measure())
    expect(pages.length).toBeGreaterThan(6)
    expect(pages.some(page => (page.diagnostics ?? []).includes('footnote-overflow'))).toBe(false)
    expect(lineWords(pages[0].footnotes!.lines)).toEqual(noteText)
    expect(pages.slice(1).every(page => !page.footnotes)).toBe(true)
  })

  it('a footnote table that does not fit moves whole to the next page', async () => {
    const k = await fillerEndingWithRoom(45)
    const row = (i: number) => `<w:tr><w:tc><w:tcPr><w:tcW w:w="2000" w:type="dxa"/></w:tcPr>${p(r(`row${i}`))}</w:tc></w:tr>`
    const table = `<w:tbl><w:tblGrid><w:gridCol w:w="2000"/></w:tblGrid>${[1, 2, 3, 4, 5, 6].map(row).join('')}</w:tbl>`
    const doc = await load(body(k + 1 + AFTER, { [k]: 1 }, k + 1), 624, `<w:footnote w:id="1">${p(r(noteText.join(' ')))}${table}</w:footnote>`)
    const pages = layoutDocx(doc, measure())
    const rowsOn = (page: PageLayout) => (page.footnotes?.lines ?? []).filter(line => line.segs.some(seg => /row\d/.test(seg.text))).length
    expect(rowsOn(pages[0])).toBe(0)
    expect(rowsOn(pages[1])).toBe(6)
    const area = pages[1].footnotes!.lines
    const tables = pages[1].tables.filter(t => t.yPx >= area[0].yPx - 1e-6)
    expect(tables).toHaveLength(1)
    const rowLines = area.filter(line => line.segs.some(seg => /row\d/.test(seg.text)))
    expect(rowLines[0].yPx).toBeGreaterThanOrEqual(tables[0].yPx - 1e-6)
    for (const page of pages) expect(page.diagnostics ?? []).not.toContain('footnote-overflow')
  })

  it('body lines are unchanged by footnote continuation', async () => {
    const { pages, k } = await continued()
    const plain = layoutDocx(await load(body(k + 1 + AFTER, {}, k + 1)), measure())
    expect(pages.map(page => page.lines.map(line => line.yPx))).toEqual(plain.map(page => page.lines.map(line => line.yPx)))
  })

  it('find matches a phrase across the footnote continuation', async () => {
    const { pages } = await continued()
    const a = lineWords(pages[0].footnotes!.lines).at(-1)!, b = lineWords(pages[1].footnotes!.lines)[0]
    const found = findMatches(await indexOf(pages), `${a} ${b}`)
    expect(found).toHaveLength(1)
    expect(found[0].pages!.map(page => page.pageIndex)).toEqual([0, 1])
  })
})

describe('footnote tables on the last page', () => {
  it('a footnote table that does not fit below its reference moves with the line to the next page', async () => {
    const k = await fillerEndingWithRoom(120)
    const row = (i: number) => `<w:tr><w:tc><w:tcPr><w:tcW w:w="2000" w:type="dxa"/></w:tcPr>${p(r(`row${i}`))}</w:tc></w:tr>`
    const rows = Array.from({ length: 15 }, (_, i) => i + 1)
    const table = `<w:tbl><w:tblGrid><w:gridCol w:w="2000"/></w:tblGrid>${rows.map(row).join('')}</w:tbl>`
    const doc = await load(body(k + 1, { [k]: 1 }), 624, `<w:footnote w:id="1">${table}${p(r('after table'))}</w:footnote>`)
    const pages = layoutDocx(doc, measure())
    expect(pages).toHaveLength(2)
    // the reference line leaves page 1 with its note: page 1 keeps its body and has no note area
    expect(pages[0].footnotes).toBeUndefined()
    expect(pages[1].lines.some(line => line.segs.some(seg => seg.run.footnoteReference?.id === 1))).toBe(true)
    const area = pages[1].footnotes?.lines ?? []
    expect(lineWords(area).filter(word => /^row\d+$/.test(word))).toEqual(rows.map(i => `row${i}`))
    expect(lineWords(area).slice(-2)).toEqual(['after', 'table'])
    const tables = pages[1].tables.filter(t => t.yPx >= area[0].yPx - 1e-6)
    expect(tables).toHaveLength(1)
    expect(tables[0].yPx + tables[0].rows.reduce((h, row) => h + row.heightPx, 0)).toBeLessThanOrEqual(pages[1].heightPx - 96 + 1e-6)
    for (const page of pages) expect(page.diagnostics ?? []).not.toContain('footnote-overflow')
  })
})

describe('footnotes across sections of different page heights', () => {
  it('a picture too tall for a short page waits for a taller page', async () => {
    const png = new Uint8Array([0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a])
    // a 4 inch (384 px) picture: taller than a 400 px page's note area, shorter than a Letter page's
    const pic = `<w:p><w:r><w:drawing><wp:inline><wp:extent cx="914400" cy="3657600"/><wp:docPr id="1" name="pic"/><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:pic><pic:nvPicPr><pic:cNvPr id="1" name="pic"/><pic:cNvPicPr/></pic:nvPicPr><pic:blipFill><a:blip r:embed="rImg1"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill><pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="914400" cy="3657600"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr></pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing></w:r></w:p>`
    const shortSect = `<w:sectPr><w:pgSz w:w="12240" w:h="6000"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/></w:sectPr>`
    const first = `<w:p><w:pPr><w:spacing w:before="0" w:after="0"/>${shortSect}</w:pPr>${r('short page')}${ref(1)}</w:p>`
    const doc = await load(first + body(3), 624,
      `<w:footnote w:id="1">${pic}</w:footnote>`,
      { 'word/_rels/footnotes.xml.rels': `${REL_HEAD}<Relationship Id="rImg1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/note.png"/></Relationships>`, 'word/media/note.png': png })
    const pages = layoutDocx(doc, measure())
    expect(pages).toHaveLength(2)
    expect(pages[0].heightPx).toBeLessThan(pages[1].heightPx)
    expect(pages[0].images).toHaveLength(0)
    expect(pages[1].images).toHaveLength(1)
    const image = pages[1].images[0]
    expect(image.yPx + image.heightPx).toBeLessThanOrEqual(pages[1].heightPx - 96 + 1e-6)
    for (const page of pages) expect(page.diagnostics ?? []).not.toContain('footnote-overflow')
  })
})

describe('footnotes that can never be placed', () => {
  it('an own footnote too tall for any page leaves no room reserved for it', async () => {
    const png = new Uint8Array([0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a])
    // a 9.5 inch picture: taller than the note area of any Letter page
    const tall = `<w:p><w:r><w:drawing><wp:inline><wp:extent cx="914400" cy="8686800"/><wp:docPr id="1" name="pic"/><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:pic><pic:nvPicPr><pic:cNvPr id="1" name="pic"/><pic:cNvPicPr/></pic:nvPicPr><pic:blipFill><a:blip r:embed="rImg1"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill><pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="914400" cy="8686800"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr></pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing></w:r></w:p>`
    const k = await fillerEndingWithRoom(45)
    // page 2 is the last page; it references note 2 (the tall picture) and has room for the continued lines
    const doc = await load(body(k + 1 + AFTER, { [k]: 1, [k + 3]: 2 }, k + 1), 624,
      `<w:footnote w:id="1">${p(r(noteText.join(' ')))}</w:footnote><w:footnote w:id="2">${tall}</w:footnote>`,
      { 'word/_rels/footnotes.xml.rels': `${REL_HEAD}<Relationship Id="rImg1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/note.png"/></Relationships>`, 'word/media/note.png': png })
    const pages = layoutDocx(doc, measure())
    expect(pages).toHaveLength(2)
    expect([...lineWords(pages[0].footnotes!.lines), ...lineWords(pages[1].footnotes!.lines)]).toEqual(noteText)
    expect(pages[0].diagnostics ?? []).not.toContain('footnote-overflow')
    expect(pages[1].diagnostics ?? []).toContain('footnote-overflow')
    expect(pages.flatMap(page => page.images)).toHaveLength(0)
  })
})

describe('footnotes continued into a narrower column', () => {
  const landscape = `<w:sectPr><w:pgSz w:w="15840" w:h="12240" w:orient="landscape"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/></w:sectPr>`
  /** Landscape paragraphs l001.. (the last ends the landscape section, with a reference to note 1), then portrait ones. */
  const twoSections = (count: number, after: number) => words('l', count).map((w, i) => {
    const last = i === count - 1
    return `<w:p><w:pPr><w:spacing w:before="0" w:after="0"/>${last ? landscape : ''}</w:pPr>${r(w)}${last ? ref(1) : ''}</w:p>`
  }).join('') + body(after)

  it('the rest of a footnote is wrapped again in the next page’s column', async () => {
    // the landscape page ends 45 px short of its note bottom
    const probe = layoutDocx(await load(twoSections(60, 1)), measure())
    const bottom = probe[0].heightPx - 96
    let count = 0
    probe[0].lines.forEach((line, i) => { if (line.yPx + line.heightPx + 12 <= bottom - 45) count = i + 1 })
    const doc = await load(twoSections(count, AFTER), 624, `<w:footnote w:id="1">${p(r(noteText.join(' ')))}</w:footnote>`)
    const pages = layoutDocx(doc, measure())
    expect(pages[0].widthPx).toBeGreaterThan(pages[1].widthPx)
    const first = pages[0].footnotes!.lines, rest = pages[1].footnotes!.lines
    expect(first.length).toBeGreaterThan(0)
    expect([...lineWords(first), ...lineWords(rest)]).toEqual(noteText)
    const columnRight = pages[1].widthPx - 96
    for (const line of rest) {
      expect(line.xPx).toBeCloseTo(96)
      expect(line.xPx + line.segs.reduce((w, seg) => w + seg.widthPx, 0)).toBeLessThanOrEqual(columnRight + 1e-6)
    }
    expect(pages[1].footnotes!.separator!.widthPx).toBeCloseTo(columnRight - 96)
    for (const page of pages) expect(page.diagnostics ?? []).not.toContain('footnote-overflow')
    const a = lineWords(first).at(-1)!, b = lineWords(rest)[0]
    const found = findMatches(await indexOf(pages), `${a} ${b}`)
    expect(found).toHaveLength(1)
    expect(found[0].pages!.map(page => page.pageIndex)).toEqual([0, 1])
  })
  it('a footnote table carried into a narrower column is laid out again in it', async () => {
    const probe = layoutDocx(await load(twoSections(60, 1)), measure())
    const bottom = probe[0].heightPx - 96
    let count = 0
    probe[0].lines.forEach((line, i) => { if (line.yPx + line.heightPx + 12 <= bottom - 45) count = i + 1 })
    // an auto-width table (no grid) whose text wants more than the portrait column: it fills the column it is laid out in
    const row = (i: number) => `<w:tr><w:tc>${p(r(`row${i} ${words('w', 30).join(' ')}`))}</w:tc></w:tr>`
    const table = `<w:tbl>${[1, 2, 3].map(row).join('')}</w:tbl>`
    const doc = await load(twoSections(count, AFTER), 624, `<w:footnote w:id="1">${p(r(noteText.join(' ')))}${table}</w:footnote>`)
    const pages = layoutDocx(doc, measure())
    const area = pages[1].footnotes!.lines
    const tables = pages[1].tables.filter(t => t.yPx >= area[0].yPx - 1e-6)
    expect(tables).toHaveLength(1)
    expect(tables[0].xPx).toBeCloseTo(96)
    expect(tables[0].xPx + tables[0].widthPx).toBeLessThanOrEqual(pages[1].widthPx - 96 + 1e-6)
    expect(lineWords(area).filter(word => /^row\d$/.test(word))).toEqual(['row1', 'row2', 'row3'])
    for (const page of pages) expect(page.diagnostics ?? []).not.toContain('footnote-overflow')
  })
  it('a table cut only by the first page’s room is not reported when the next page shows all of it', async () => {
    const probe = layoutDocx(await load(twoSections(60, 1)), measure())
    const bottom = probe[0].heightPx - 96
    let count = 0
    probe[0].lines.forEach((line, i) => { if (line.yPx + line.heightPx + 12 <= bottom - 45) count = i + 1 })
    // a narrow 3-row table whose rows wrap word by word: taller than the landscape page's note area, not the portrait one's
    const row = (i: number) => `<w:tr><w:tc><w:tcPr><w:tcW w:w="2000" w:type="dxa"/></w:tcPr>${p(r(`row${i} ${words('w', 30).join(' ')}`))}</w:tc></w:tr>`
    const table = `<w:tbl><w:tblGrid><w:gridCol w:w="2000"/></w:tblGrid>${[1, 2, 3].map(row).join('')}</w:tbl>`
    const doc = await load(twoSections(count, AFTER), 624, `<w:footnote w:id="1">${p(r(noteText.join(' ')))}${table}</w:footnote>`)
    const pages = layoutDocx(doc, measure())
    expect(lineWords(pages[1].footnotes!.lines).filter(word => /^row\d$/.test(word))).toEqual(['row1', 'row2', 'row3'])
    for (const page of pages) expect(page.diagnostics ?? []).not.toContain('footnote-overflow')
  })
  const landscapeCount = async () => {
    const probe = layoutDocx(await load(twoSections(60, 1)), measure())
    const bottom = probe[0].heightPx - 96
    let count = 0
    probe[0].lines.forEach((line, i) => { if (line.yPx + line.heightPx + 12 <= bottom - 45) count = i + 1 })
    return count
  }
  it('a footnote continued after a line break adds no blank line in the next column', async () => {
    // one word per line, each ended by a line break: the continuation starts just after a break already shown
    const broken = words('b', 30)
    const runs = broken.map((w, i) => `<w:r><w:rPr>${FONT}</w:rPr><w:t>${w}</w:t>${i < broken.length - 1 ? '<w:br/>' : ''}</w:r>`).join('')
    const doc = await load(twoSections(await landscapeCount(), AFTER), 624, `<w:footnote w:id="1">${p(runs)}</w:footnote>`)
    const pages = layoutDocx(doc, measure())
    const first = pages[0].footnotes!.lines, rest = pages[1].footnotes!.lines
    expect(first.length).toBeGreaterThan(0)
    expect([...lineWords(first), ...lineWords(rest)]).toEqual(broken)
    for (const line of rest) expect(lineWords([line])).toHaveLength(1)
  })
  it('a footnote paragraph moved whole into the next column keeps its first-line indent', async () => {
    const indented = `<w:p><w:pPr><w:spacing w:before="0" w:after="0"/><w:ind w:firstLine="720"/></w:pPr>${r(words('g', 30).join(' '))}</w:p>`
    const doc = await load(twoSections(await landscapeCount(), AFTER), 624, `<w:footnote w:id="1">${p(r(noteText.join(' ')))}${indented}</w:footnote>`)
    const pages = layoutDocx(doc, measure())
    expect(lineWords(pages[0].footnotes!.lines)).not.toContain('g001')
    const rest = pages[1].footnotes!.lines
    const start = rest.findIndex(line => lineWords([line])[0] === 'g001')
    expect(start).toBeGreaterThan(0)
    expect(rest[start].xPx).toBeCloseTo(96 + 48)
    expect(rest[start + 1].xPx).toBeCloseTo(96)
  })
})

describe('a continued footnote and a footnote table on the last page', () => {
  const row = (i: number) => `<w:tr><w:tc><w:tcPr><w:tcW w:w="2000" w:type="dxa"/></w:tcPr>${p(r(`row${i}`))}</w:tc></w:tr>`
  const table = `<w:tbl><w:tblGrid><w:gridCol w:w="2000"/></w:tblGrid>${[1, 2, 3, 4, 5, 6].map(row).join('')}</w:tbl>`
  /** Page 1 continues note 1 onto page 2, the last page, which references note 2 (a 6-row table) and leaves `spare` px beyond the continued lines. */
  async function lastPageWithTable(spare: number, pageCount = 2) {
    const { pages: plain, k } = await continued()
    const continuedHeight = plain[1].footnotes!.lines.reduce((h, line) => h + line.heightPx, 0)
    const k2 = await fillerEndingWithRoom(continuedHeight + spare)
    const doc = await load(body(k + 1 + k2 + 1, { [k]: 1, [k + 1]: 2 }, k + 1), 624,
      `<w:footnote w:id="1">${p(r(noteText.join(' ')))}</w:footnote><w:footnote w:id="2">${table}</w:footnote>`)
    const pages = layoutDocx(doc, measure())
    expect(pages).toHaveLength(pageCount)
    return pages
  }
  const rowsOn = (page: PageLayout) => lineWords(page.footnotes?.lines ?? []).filter(word => /^row\d$/.test(word))
  const noteWords = (pages: PageLayout[]) => pages.flatMap(page => lineWords(page.footnotes?.lines ?? [])).filter(word => /^f\d+$/.test(word))

  it('with room for both, the table follows the continued lines', async () => {
    const pages = await lastPageWithTable(200)
    expect(noteWords(pages)).toEqual(noteText)
    expect(rowsOn(pages[1])).toEqual(['row1', 'row2', 'row3', 'row4', 'row5', 'row6'])
    for (const page of pages) expect(page.diagnostics ?? []).not.toContain('footnote-overflow')
  })
  it('without room for the whole table, the continued lines stay and the body moves on', async () => {
    const pages = await lastPageWithTable(40, 3)
    expect(noteWords(pages)).toEqual(noteText)
    expect(rowsOn(pages[1])).toEqual(['row1', 'row2', 'row3', 'row4', 'row5', 'row6'])
    expect(pages[1].lines.some(line => line.segs.some(seg => seg.run.footnoteReference?.id === 2))).toBe(true)
    expect(pages[2].footnotes).toBeUndefined()
    expect(pages[2].lines.length).toBeGreaterThan(0)
    for (const page of pages) expect(page.diagnostics ?? []).not.toContain('footnote-overflow')
    const area = pages[1].footnotes!.lines
    expect(lineWords(area)[0]).toBe(noteText[noteWords([pages[0]]).length])
    expect(area.at(-1)!.yPx + area.at(-1)!.heightPx).toBeLessThanOrEqual(pages[1].heightPx - 96 + 1e-6)
  })
})

describe('the body layout with and without footnote text', () => {
  /** What a body line paints and where, without the run objects (each parse makes its own). */
  const bodyOf = (pages: PageLayout[]) => pages.map(page => ({
    lines: page.lines.map(line => ({
      xPx: line.xPx, yPx: line.yPx, heightPx: line.heightPx, baselinePx: line.baselinePx,
      segs: line.segs.map(seg => ({ text: seg.text, widthPx: seg.widthPx, penOffset: seg.penOffset })),
    })),
    tables: page.tables.filter(t => !page.footnotes || t.yPx < page.footnotes.lines[0].yPx - 1e-6).length,
  }))
  it('every body line is the same whether or not the referenced footnotes have text', async () => {
    const { pages, k } = await continued(45, { secondNote: true })
    // the same body, references included, in a document whose footnotes part is missing
    const bare = layoutDocx(await load(body(k + 1 + AFTER, { [k]: 1, [k + 3]: 2 }, k + 1)), measure())
    expect(pages.some(page => page.footnotes)).toBe(true)
    expect(bare.every(page => !page.footnotes)).toBe(true)
    expect(bodyOf(pages)).toEqual(bodyOf(bare))
  })
})

describe('footnotes and endnotes on the same last page', () => {
  const endRef = (id: number) => `<w:r><w:rPr>${FONT}</w:rPr><w:endnoteReference w:id="${id}"/></w:r>`
  const bottomOf = (lines: LineBox[]) => Math.max(...lines.map(line => line.yPx + line.heightPx))
  it('the endnotes end above the footnote area', async () => {
    const doc = await load(p(r('Body one') + ref(1)) + p(r('Body two') + endRef(1)))
    doc.footnotes = [note(1, para(r('foot one')), para(r('foot two')))]
    doc.endnotes = [note(1, para(r('end one')), para(r('end two')))]
    const page = layoutDocx(doc, measure())[0]
    expect(lineWords(page.footnotes!.lines)).toEqual(['foot', 'one', 'foot', 'two'])
    expect(lineWords(page.endnotes!.lines)).toEqual(['end', 'one', 'end', 'two'])
    expect(bottomOf(page.endnotes!.lines)).toBeLessThanOrEqual(page.footnotes!.separator!.yPx - 6 + 1e-6)
    expect(bottomOf(page.footnotes!.lines)).toBeLessThanOrEqual(page.heightPx - 96 + 1e-6)
    expect(page.diagnostics ?? []).toEqual([])
  })
  it('endnotes with no footnote on the page stay at the page bottom, as before', async () => {
    const doc = await load(p(r('Body one')) + p(r('Body two') + endRef(1)))
    doc.endnotes = [note(1, para(r('end one')), para(r('end two')))]
    const page = layoutDocx(doc, measure())[0]
    expect(bottomOf(page.endnotes!.lines)).toBeGreaterThan(page.heightPx - 96 - 12)
  })
})

describe('endnotes with little or no room above the footnotes', () => {
  const endRef = (id: number) => `<w:r><w:rPr>${FONT}</w:rPr><w:endnoteReference w:id="${id}"/></w:r>`
  const bottomOf = (lines: LineBox[]) => Math.max(...lines.map(line => line.yPx + line.heightPx))
  it('endnote lines that do not fit above the footnotes continue on the next page', async () => {
    // the body ends 90 px above the note bottom: two footnote lines fit, eight endnote lines above them do not; the
    // rest go on to the next page (item 1 of the parked footnote items, owner 2026-12-18)
    const k = await fillerEndingWithRoom(90)
    const doc = await load(body(k, { 0: 1 }) + p(r('last') + endRef(1)))
    doc.footnotes = [note(1, para(r('foot one')), para(r('foot two')))]
    doc.endnotes = [note(1, ...words('e', 8).map(w => para(r(w))))]
    const pages = layoutDocx(doc, measure())
    expect(pages).toHaveLength(2)
    const page = pages[0]
    expect(lineWords(page.footnotes!.lines)).toEqual(['foot', 'one', 'foot', 'two'])
    const shown = lineWords(page.endnotes?.lines ?? [])
    expect(shown.length).toBeLessThan(8)
    expect([...shown, ...lineWords(pages[1].endnotes?.lines ?? [])]).toEqual(words('e', 8))
    if (page.endnotes) expect(bottomOf(page.endnotes.lines)).toBeLessThanOrEqual(page.footnotes!.separator!.yPx - 6 + 1e-6)
    for (const each of pages) expect(each.diagnostics ?? []).not.toContain('endnote-overflow')
    expect(page.diagnostics ?? []).not.toContain('footnote-overflow')
  })
  it('an endnote table above the footnotes is drawn once, above them', async () => {
    const row = (i: number) => `<w:tr><w:tc><w:tcPr><w:tcW w:w="2000" w:type="dxa"/></w:tcPr>${p(r(`row${i}`))}</w:tc></w:tr>`
    const table = `<w:tbl><w:tblGrid><w:gridCol w:w="2000"/></w:tblGrid>${[1, 2, 3].map(row).join('')}</w:tbl>`
    const rels = `${REL_HEAD}<Relationship Id="rIdEn" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/endnotes" Target="endnotes.xml"/></Relationships>`
    const doc = await load(p(r('Body one') + ref(1)) + p(r('Body two') + endRef(1)), 624, undefined,
      { 'word/_rels/document.xml.rels': rels, 'word/endnotes.xml': `<w:endnotes ${NS}><w:endnote w:id="1">${table}</w:endnote></w:endnotes>` })
    doc.footnotes = [note(1, para(r('foot one')))]
    const page = layoutDocx(doc, measure())[0]
    expect(lineWords(page.endnotes!.lines)).toEqual(['row1', 'row2', 'row3'])
    expect(page.tables).toHaveLength(1)
    const tableBottom = page.tables[0].yPx + page.tables[0].rows.reduce((h, r) => h + r.heightPx, 0)
    expect(tableBottom).toBeLessThanOrEqual(page.footnotes!.separator!.yPx - 6 + 1e-6)
    expect(page.diagnostics ?? []).toEqual([])
  })
})

describe('a continued footnote that fills the last page, with a footnote table', () => {
  it('the table follows the continued lines whole, and the body moves on', async () => {
    const row = (i: number) => `<w:tr><w:tc><w:tcPr><w:tcW w:w="2000" w:type="dxa"/></w:tcPr>${p(r(`row${i}`))}</w:tc></w:tr>`
    const table = `<w:tbl><w:tblGrid><w:gridCol w:w="2000"/></w:tblGrid>${[1, 2, 3, 4, 5, 6].map(row).join('')}</w:tbl>`
    const long = words('f', 300)
    const k = await fillerEndingWithRoom(45)
    // page 2, the last, has room for about four note lines: fewer than the rest of note 1
    const k2 = await fillerEndingWithRoom(60)
    const doc = await load(body(k + 1 + k2 + 1, { [k]: 1, [k + 1]: 2 }, k + 1), 624,
      `<w:footnote w:id="1">${p(r(long.join(' ')))}</w:footnote><w:footnote w:id="2">${table}</w:footnote>`)
    const pages = layoutDocx(doc, measure())
    expect(pages).toHaveLength(3)
    const area = lineWords(pages[1].footnotes!.lines)
    expect(area.filter(word => /^f\d+$/.test(word)).length).toBeGreaterThan(0)
    expect(area.filter(word => /^row\d$/.test(word))).toEqual(['row1', 'row2', 'row3', 'row4', 'row5', 'row6'])
    expect(pages.flatMap(page => lineWords(page.footnotes?.lines ?? [])).filter(word => /^f\d+$/.test(word))).toEqual(long)
    const last = pages[1].footnotes!.lines.at(-1)!
    expect(last.yPx + last.heightPx).toBeLessThanOrEqual(pages[1].heightPx - 96 + 1e-6)
    expect(pages[2].footnotes).toBeUndefined()
    expect(pages[2].lines.length).toBeGreaterThan(0)
    for (const page of pages) expect(page.diagnostics ?? []).not.toContain('footnote-overflow')
  })
})
