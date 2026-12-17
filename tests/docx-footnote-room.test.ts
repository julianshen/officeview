// @vitest-environment node
// The room the body leaves for footnotes: the separator band is one line of the document's separator note paragraph.
import { createCanvas } from 'canvas'
import JSZip from 'jszip'
import { describe, expect, it } from 'vitest'
import { OfficePackage } from '../src/core/zip'
import { createMeasurer, footnoteSeparatorHeightPx, layoutDocx, type LineBox } from '../src/docx/layout'
import { singleLineHeightPx } from '../src/docx/line-metrics'
import { parseDocx } from '../src/docx/parse'
import { footnoteDocx } from './fixtures/word-footnotes/docs'

const PX_TOLERANCE = 0.05
const measure = createMeasurer(createCanvas(10, 10).getContext('2d') as unknown as CanvasRenderingContext2D)

async function parsed(separatorHalfPoints: 24 | 48) {
  const doc = await parseDocx(await OfficePackage.load(await footnoteDocx(separatorHalfPoints)))
  return { doc, defaults: { fontFamily: doc.defaultFontFamily, fontSizePt: doc.defaultFontSizePt } }
}

describe('footnote separator height', () => {
  it.each([[24, 18.4], [48, 36.8]] as const)('separator band is one line of the separator paragraph (%i half-points)', async (halfPoints, expectedPx) => {
    const { doc, defaults } = await parsed(halfPoints)
    expect(Math.abs(footnoteSeparatorHeightPx(doc, measure, defaults, false) - expectedPx)).toBeLessThanOrEqual(PX_TOLERANCE)
    expect(Math.abs(footnoteSeparatorHeightPx(doc, measure, defaults, true) - expectedPx)).toBeLessThanOrEqual(PX_TOLERANCE)
  })

  it('without a separator note the band is one default line', async () => {
    const { doc, defaults } = await parsed(24)
    const bare = { ...doc, footnotes: (doc.footnotes ?? []).filter(note => note.type !== 'separator' && note.type !== 'continuationSeparator') }
    const defaultLine = singleLineHeightPx({ fontFamily: defaults.fontFamily, fontSizePt: defaults.fontSizePt, bold: false, italic: false }, measure)
    expect(footnoteSeparatorHeightPx(bare, measure, defaults, false)).toBe(defaultLine)
    expect(footnoteSeparatorHeightPx(bare, measure, defaults, true)).toBe(defaultLine)
  })
})

const NS = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"'
const PIC_NS = `${NS} xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"`
const REL_HEAD = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
const REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
const FONT = '<w:rFonts w:ascii="Times New Roman" w:hAnsi="Times New Roman" w:cs="Times New Roman"/><w:sz w:val="24"/>'
const run = (t: string) => `<w:r><w:rPr>${FONT}</w:rPr><w:t xml:space="preserve">${t}</w:t></w:r>`
const br = `<w:r><w:rPr>${FONT}</w:rPr><w:br/></w:r>`
const reference = (id: number) => `<w:r><w:rPr>${FONT}<w:vertAlign w:val="superscript"/></w:rPr><w:footnoteReference w:id="${id}"/></w:r>`
const paragraph = (runs: string) => `<w:p><w:pPr><w:spacing w:before="0" w:after="0"/></w:pPr>${runs}</w:p>`

/** The body's picture part: given in `files`, the document relates it as `rIdBody`. */
const BODY_PICTURE = 'word/media/body.png'
/** Parts the document relates when `files` holds them: endnotes as `rIdEn`, other headers and footers as `rId` + their name (`rIdheader2`, `rIdfooter1`). */
const relatedParts = (files: Record<string, unknown>) => Object.keys(files).flatMap(path => {
  if (path === 'word/endnotes.xml') return [`<Relationship Id="rIdEn" Type="${REL}/endnotes" Target="endnotes.xml"/>`]
  const part = /^word\/((header|footer)\d+)\.xml$/.exec(path)
  return part && path !== 'word/header1.xml' ? [`<Relationship Id="rId${part[1]}" Type="${REL}/${part[2]}" Target="${part[1]}.xml"/>`] : []
}).join('')
/**
 * A Letter page document with `body` and the footnotes part `notes`; `files` adds package parts, `header` a default
 * header's paragraphs, `sectPr` more of the last section's properties (references, titlePg).
 */
async function footnoteDocument(body: string, notes: string, files: Record<string, string | Uint8Array> = {}, header?: string, sectPr = '') {
  const zip = new JSZip()
  zip.file('[Content_Types].xml', '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>')
  zip.file('_rels/.rels', `${REL_HEAD}<Relationship Id="rId1" Type="${REL}/officeDocument" Target="word/document.xml"/></Relationships>`)
  zip.file('word/_rels/document.xml.rels', `${REL_HEAD}<Relationship Id="rIdFn" Type="${REL}/footnotes" Target="footnotes.xml"/><Relationship Id="rIdH" Type="${REL}/header" Target="header1.xml"/>${BODY_PICTURE in files ? `<Relationship Id="rIdBody" Type="${REL}/image" Target="media/body.png"/>` : ''}${relatedParts(files)}</Relationships>`)
  if (header !== undefined) zip.file('word/header1.xml', `<w:hdr ${NS}>${header}</w:hdr>`)
  const headerReference = header === undefined ? '' : '<w:headerReference w:type="default" r:id="rIdH"/>'
  zip.file('word/document.xml', `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:document ${PIC_NS}><w:body>${body}<w:sectPr>${headerReference}<w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/>${sectPr}</w:sectPr></w:body></w:document>`)
  zip.file('word/footnotes.xml', `<w:footnotes ${PIC_NS}>${notes}</w:footnotes>`)
  for (const [path, data] of Object.entries(files)) zip.file(path, data)
  return parseDocx(await OfficePackage.load(await zip.generateAsync({ type: 'uint8array' })))
}
const textOf = (line: LineBox) => line.segs.map(seg => seg.text).join('')
const PNG = new Uint8Array([0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a])
/** A footnote paragraph holding one inline picture `pt` points tall. */
const picture = (pt: number) => {
  const emu = pt * 12700
  return `<w:p><w:r><w:drawing><wp:inline><wp:extent cx="914400" cy="${emu}"/><wp:docPr id="1" name="pic"/><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:pic><pic:nvPicPr><pic:cNvPr id="1" name="pic"/><pic:cNvPicPr/></pic:nvPicPr><pic:blipFill><a:blip r:embed="rImg1"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill><pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="914400" cy="${emu}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr></pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing></w:r></w:p>`
}
const pictureFiles = { 'word/_rels/footnotes.xml.rels': `${REL_HEAD}<Relationship Id="rImg1" Type="${REL}/image" Target="media/note.png"/></Relationships>`, 'word/media/note.png': PNG }

describe('footnote room: notes that do not fit a page', () => {
  it('a first-line reference to a note taller than any page continues it and ends', async () => {
    const labels = Array.from({ length: 200 }, (_, i) => `f${String(i + 1).padStart(3, '0')}`)
    const doc = await footnoteDocument(paragraph(run('Body line') + reference(1)), `<w:footnote w:id="1">${paragraph(labels.map(run).join(br))}</w:footnote>`)
    const pages = layoutDocx(doc, measure)
    expect(pages[0].lines.map(textOf).join(' ')).toContain('Body line')
    const shown = pages.flatMap(page => (page.footnotes?.lines ?? []).map(textOf).map(text => /f\d{3}/.exec(text)?.[0]).filter(label => label !== undefined))
    expect(shown).toEqual(labels)
    expect(pages.flatMap(page => page.diagnostics ?? [])).not.toContain('footnote-overflow')
  })

  it('a footnote line taller than every page is reported, not looped on', async () => {
    const png = new Uint8Array([0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a])
    // a 2000 pt picture: taller than any Letter page
    const emu = 2000 * 12700
    const tall = `<w:p><w:r><w:drawing><wp:inline><wp:extent cx="914400" cy="${emu}"/><wp:docPr id="1" name="pic"/><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:pic><pic:nvPicPr><pic:cNvPr id="1" name="pic"/><pic:cNvPicPr/></pic:nvPicPr><pic:blipFill><a:blip r:embed="rImg1"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill><pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="914400" cy="${emu}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr></pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing></w:r></w:p>`
    const doc = await footnoteDocument(paragraph(run('Before') + reference(1)) + paragraph(run('After')), `<w:footnote w:id="1">${tall}</w:footnote>`, {
      'word/_rels/footnotes.xml.rels': `${REL_HEAD}<Relationship Id="rImg1" Type="${REL}/image" Target="media/note.png"/></Relationships>`,
      'word/media/note.png': png,
    })
    const pages = layoutDocx(doc, measure)
    expect(pages.flatMap(page => page.diagnostics ?? [])).toContain('footnote-overflow')
    const body = pages.flatMap(page => page.lines.map(textOf)).join(' ')
    expect(body).toContain('Before')
    expect(body).toContain('After')
  })
})

describe('footnote room: a unit no page of the document can take', () => {
  it('a note taller than the real note area below a tall header costs only itself', async () => {
    // a 20-line header leaves about 540 px of content; the 560 pt picture fits the margins, not that area
    const header = Array.from({ length: 20 }, (_, i) => paragraph(run(`H${i}`))).join('')
    const body = [paragraph(run('Before') + reference(1)), ...Array.from({ length: 80 }, (_, i) => paragraph(run(`B${i}`) + (i === 60 ? reference(2) : '')))].join('')
    const doc = await footnoteDocument(body, `<w:footnote w:id="1">${picture(560)}</w:footnote><w:footnote w:id="2">${paragraph(run('second note'))}</w:footnote>`, pictureFiles, header)
    const pages = layoutDocx(doc, measure)
    expect(pages[0].lines.map(textOf).join(' ')).toContain('B0')
    expect(pages[0].diagnostics ?? []).toContain('footnote-overflow')
    const second = pages.findIndex(page => page.lines.some(line => line.segs.some(seg => seg.run.footnoteReference?.id === 2)))
    expect((pages[second].footnotes?.lines ?? []).map(textOf).join(' ')).toContain('second note')
    expect(pages.flatMap(page => page.diagnostics ?? []).filter(d => d === 'footnote-overflow')).toHaveLength(1)
  })
})

const EMU_PER_PX = 9525
/** A one-cell table row holding `runs`. */
const tableRow = (runs: string) => `<w:tr><w:tc><w:tcPr><w:tcW w:w="9360" w:type="dxa"/></w:tcPr>${paragraph(runs)}</w:tc></w:tr>`
/** A footnote of `count` lines, each labelled `prefix` and its number. */
const noteLines = (id: number, prefix: string, count: number) => `<w:footnote w:id="${id}">${paragraph(Array.from({ length: count }, (_, i) => run(`${prefix}${i + 1}`)).join(br))}</w:footnote>`
const pageOfText = (pages: ReturnType<typeof layoutDocx>, text: string) => pages.findIndex(page => page.lines.some(line => textOf(line).includes(text)))
const pageOfNote = (pages: ReturnType<typeof layoutDocx>, text: string) => pages.findIndex(page => (page.footnotes?.lines ?? []).some(line => textOf(line).includes(text)))

describe('footnote room: table rows (rule 8)', () => {
  it('a table row whose note has no room below it moves to the next page with its note', async () => {
    // 46 one-line rows fill a page; under the last one not even the separator fits, so it cannot stay with its note (case H)
    const rows = Array.from({ length: 50 }, (_, i) => tableRow(run(`R${i + 1}`) + (i === 45 ? reference(1) : '')))
    const doc = await footnoteDocument(`<w:tbl><w:tblGrid><w:gridCol w:w="9360"/></w:tblGrid>${rows.join('')}</w:tbl>`, noteLines(1, 'note', 3))
    const pages = layoutDocx(doc, measure)
    const rowPage = pageOfText(pages, 'R46')
    expect(rowPage).toBe(1)
    expect(pageOfNote(pages, 'note1')).toBe(rowPage)
    expect(pageOfNote(pages, 'note3')).toBe(rowPage)
    // the rows above it stay on the first page, the ones after it follow it
    expect(pageOfText(pages, 'R45')).toBe(0)
    expect(pageOfText(pages, 'R47')).toBe(rowPage)
    expect(pages.flatMap(page => page.diagnostics ?? [])).not.toContain('footnote-overflow')
  })

  it('the rows after a note that fits leave room for it on the same page', async () => {
    // a 3-line note from row 2: rows below it stop above its note (43 rows, as case C's lines)
    const rows = Array.from({ length: 50 }, (_, i) => tableRow(run(`R${i + 1}`) + (i === 1 ? reference(1) : '')))
    const doc = await footnoteDocument(`<w:tbl><w:tblGrid><w:gridCol w:w="9360"/></w:tblGrid>${rows.join('')}</w:tbl>`, noteLines(1, 'note', 3))
    const pages = layoutDocx(doc, measure)
    expect(pageOfNote(pages, 'note3')).toBe(0)
    const lastBody = Math.max(...pages[0].lines.map(line => line.yPx + line.heightPx))
    const noteTop = Math.min(...(pages[0].footnotes?.lines ?? []).map(line => line.yPx))
    expect(lastBody).toBeLessThanOrEqual(noteTop)
    // the rows laid out around the referencing one are still one table on the page
    expect(pages[0].tables).toHaveLength(1)
    expect(pages[0].tables[0].rows).toHaveLength(pages[0].lines.length)
  })
})

describe('footnote room: a reference inside a vertical merge', () => {
  it('the merged cell is not cut around the referencing row', async () => {
    const cell = (merge: string, runs: string) => `<w:tc><w:tcPr><w:tcW w:w="4680" w:type="dxa"/>${merge}</w:tcPr>${paragraph(runs)}</w:tc>`
    const rows = [
      `<w:tr>${cell('<w:vMerge w:val="restart"/>', run('merged'))}${cell('', run('M1'))}</w:tr>`,
      `<w:tr>${cell('<w:vMerge/>', '')}${cell('', run('M2') + reference(1))}</w:tr>`,
      `<w:tr>${cell('<w:vMerge/>', '')}${cell('', run('M3'))}</w:tr>`,
    ]
    const doc = await footnoteDocument(`<w:tbl><w:tblGrid><w:gridCol w:w="4680"/><w:gridCol w:w="4680"/></w:tblGrid>${rows.join('')}</w:tbl>`, noteLines(1, 'note', 1))
    const pages = layoutDocx(doc, measure)
    expect(pageOfNote(pages, 'note1')).toBe(0)
    const table = pages[0].tables[0]
    expect(pages[0].tables).toHaveLength(1)
    const height = table.rows.reduce((h, row) => h + row.heightPx, 0)
    // one box in the first column spans the three rows
    expect(table.rows.flatMap(row => row.cells).filter(box => box.xPx === table.rows[0].cells[0].xPx && Math.abs(box.heightPx - height) < 0.01)).toHaveLength(1)
  })
})

describe('footnote room: a row beside a float', () => {
  it('a reference beside a float rolls with its row and keeps its note', async () => {
    // 45 lines, then a paragraph whose one row is cut in two by a square-wrapped picture in the column's middle; its
    // reference is in the right-hand piece, and its 3-line note has no room on the first page
    const fill = Array.from({ length: 45 }, (_, i) => paragraph(run(`B${i + 1}`))).join('')
    const anchor = `<w:r><w:drawing><wp:anchor distT="0" distB="0" distL="0" distR="0" simplePos="0" relativeHeight="1" behindDoc="0" locked="0" layoutInCell="1" allowOverlap="1"><wp:simplePos x="0" y="0"/><wp:positionH relativeFrom="column"><wp:posOffset>${250 * EMU_PER_PX}</wp:posOffset></wp:positionH><wp:positionV relativeFrom="paragraph"><wp:posOffset>0</wp:posOffset></wp:positionV><wp:extent cx="${100 * EMU_PER_PX}" cy="${12 * EMU_PER_PX}"/><wp:wrapSquare wrapText="bothSides"/><wp:docPr id="2" name="Float"/><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:pic><pic:nvPicPr><pic:cNvPr id="2" name="float"/><pic:cNvPicPr/></pic:nvPicPr><pic:blipFill><a:blip r:embed="rIdBody"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill><pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="${100 * EMU_PER_PX}" cy="${12 * EMU_PER_PX}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr></pic:pic></a:graphicData></a:graphic></wp:anchor></w:drawing></w:r>`
    const words = Array.from({ length: 6 }, (_, i) => `left${i + 1}`).join(' ') + ' ' + Array.from({ length: 6 }, (_, i) => `right${i + 1}`).join(' ')
    const doc = await footnoteDocument(fill + paragraph(anchor + run(words) + reference(1)), noteLines(1, 'note', 3), { [BODY_PICTURE]: PNG })
    const pages = layoutDocx(doc, measure)
    // the row is in pieces beside the picture
    const pieces = pages.flatMap(page => page.lines).filter(line => /left|right/.test(textOf(line)))
    expect(pieces.length).toBeGreaterThan(1)
    expect(new Set(pieces.map(line => line.yPx)).size).toBe(1)
    const referencePage = pages.findIndex(page => page.lines.some(line => line.segs.some(seg => seg.run.footnoteReference?.id === 1)))
    expect(referencePage).toBeGreaterThan(0)
    for (const piece of pieces) expect(pages[referencePage].lines).toContain(piece)
    expect(pageOfNote(pages, 'note1')).toBe(referencePage)
    expect(pageOfNote(pages, 'note3')).toBe(referencePage)
  })
})

describe('footnote room: a line that rolls onto a page of carried units', () => {
  it('is checked again under the carried units and does not overlap them', async () => {
    // Section 1: a reference whose note splits; its 620 pt picture line is carried. Section 2 starts on a page whose
    // tall first header leaves no room for the picture, so it waits while 14 pt body lines fill that page. The line
    // that rolls lands on the next page, under the picture, where less room than one such line is left.
    const PG = '<w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/>'
    const big = (t: string) => `<w:p><w:pPr><w:spacing w:before="0" w:after="0"/></w:pPr><w:r><w:rPr><w:rFonts w:ascii="Times New Roman" w:hAnsi="Times New Roman"/><w:sz w:val="28"/></w:rPr><w:t>${t}</w:t></w:r></w:p>`
    const section1 = `<w:p><w:pPr><w:spacing w:before="0" w:after="0"/><w:sectPr>${PG}</w:sectPr></w:pPr>${run('S1') + reference(1)}</w:p>`
    const section2 = Array.from({ length: 60 }, (_, i) => big(`C${i + 1}`)).join('') + `<w:p><w:pPr><w:sectPr><w:headerReference w:type="first" r:id="rIdH"/>${PG}<w:titlePg/></w:sectPr></w:pPr></w:p>`
    const header = `<w:hdr ${NS}>${Array.from({ length: 30 }, (_, i) => paragraph(run(`H${i}`))).join('')}</w:hdr>`
    const note = `<w:footnote w:id="1">${paragraph(run('intro'))}${picture(620)}</w:footnote>`
    const doc = await footnoteDocument(section1 + section2 + paragraph(run('end')), note, { ...pictureFiles, 'word/header1.xml': header })
    const pages = layoutDocx(doc, measure)
    const carried = pages.findIndex((page, i) => i > 0 && (page.footnotes?.lines.length ?? 0) > 0)
    expect(carried).toBeGreaterThan(1)
    expect(pages.flatMap(page => page.diagnostics ?? [])).not.toContain('footnote-overflow')
    for (const page of pages) {
      const notes = page.footnotes?.lines ?? []
      if (notes.length === 0) continue
      const band = footnoteSeparatorHeightPx(doc, measure, { fontFamily: doc.defaultFontFamily, fontSizePt: doc.defaultFontSizePt }, true)
      const noteTop = Math.min(...notes.map(line => line.yPx))
      for (const line of page.lines) expect(line.yPx + line.heightPx).toBeLessThanOrEqual(noteTop - band + PX_TOLERANCE)
    }
  })
})

describe('footnote room: a first page with a taller first-page header', () => {
  // titlePg: a 20-line first-page header; a 560 pt picture note referenced on line 1 fits no room on that page
  const tallHeader = `<w:hdr ${NS}>${Array.from({ length: 20 }, (_, i) => paragraph(run(`H${i}`))).join('')}</w:hdr>`
  const firstPage = '<w:headerReference w:type="first" r:id="rIdheader2"/><w:titlePg/>'
  const body = [paragraph(run('Before') + reference(1)), ...Array.from({ length: 80 }, (_, i) => paragraph(run(`B${i}`) + (i === 60 ? reference(2) : '')))].join('')
  const notes = `<w:footnote w:id="1">${picture(560)}</w:footnote><w:footnote w:id="2">${paragraph(run('second note'))}</w:footnote>`

  it('a note waits past the title page for a later page of the section with room', async () => {
    const doc = await footnoteDocument(body, notes, { ...pictureFiles, 'word/header2.xml': tallHeader }, paragraph(run('h')), firstPage)
    const pages = layoutDocx(doc, measure)
    expect(pages.flatMap(page => page.diagnostics ?? [])).not.toContain('footnote-overflow')
    expect(pages[0].images).toHaveLength(0)
    expect(pages[1].images).toHaveLength(1)
    expect(pages.flatMap(page => (page.footnotes?.lines ?? []).map(textOf)).join(' ')).toContain('second note')
  })

  it('when no later page of the section has room either, the note costs only itself', async () => {
    const doc = await footnoteDocument(body, notes, { ...pictureFiles, 'word/header2.xml': tallHeader }, Array.from({ length: 20 }, (_, i) => paragraph(run(`D${i}`))).join(''), firstPage)
    const pages = layoutDocx(doc, measure)
    expect(pages.flatMap(page => page.diagnostics ?? []).filter(d => d === 'footnote-overflow')).toHaveLength(1)
    const second = pages.findIndex(page => page.lines.some(line => line.segs.some(seg => seg.run.footnoteReference?.id === 2)))
    expect((pages[second].footnotes?.lines ?? []).map(textOf).join(' ')).toContain('second note')
  })
})

describe('footnote room: endnotes', () => {
  const endnoteReference = (id: number) => `<w:r><w:rPr>${FONT}<w:vertAlign w:val="superscript"/></w:rPr><w:endnoteReference w:id="${id}"/></w:r>`
  it('endnotes go on the last page with body, above its footnotes', async () => {
    // the last line refers to a 150-line footnote, which goes on over pages of footnote text after the body ends
    const labels = Array.from({ length: 150 }, (_, i) => `f${String(i + 1).padStart(3, '0')}`)
    const body = Array.from({ length: 10 }, (_, i) => paragraph(run(`B${i + 1}`))).join('') + paragraph(run('End') + reference(1) + endnoteReference(1))
    const endnotes = `<w:endnotes ${NS}><w:endnote w:id="1">${paragraph(run('end one'))}</w:endnote></w:endnotes>`
    const doc = await footnoteDocument(body, `<w:footnote w:id="1">${paragraph(labels.map(run).join(br))}</w:footnote>`, { 'word/endnotes.xml': endnotes })
    const pages = layoutDocx(doc, measure)
    const last = pages.reduce((at, page, i) => page.lines.length > 0 ? i : at, -1)
    expect(pages.length).toBeGreaterThan(last + 1)
    expect(pages.map(page => page.endnotes !== undefined)).toEqual(pages.map((_, i) => i === last))
    const page = pages[last]
    expect(page.endnotes!.lines.map(textOf).join(' ')).toContain('end one')
    const band = footnoteSeparatorHeightPx(doc, measure, { fontFamily: doc.defaultFontFamily, fontSizePt: doc.defaultFontSizePt }, false)
    const bandTop = page.footnotes!.separator!.yPx - band / 2
    for (const line of page.endnotes!.lines) expect(line.yPx + line.heightPx).toBeLessThanOrEqual(bandTop + PX_TOLERANCE)
    const shown = pages.flatMap(p => (p.footnotes?.lines ?? []).map(textOf).map(text => /f\d{3}/.exec(text)?.[0]).filter(label => label !== undefined))
    expect(shown).toEqual(labels)
    const diagnostics = pages.flatMap(p => p.diagnostics ?? [])
    expect(diagnostics).not.toContain('endnote-overflow')
    expect(diagnostics).not.toContain('footnote-overflow')
  })
})

describe('footnote room: sections', () => {
  it('a continuous section with a narrower column keeps the page\'s room and rewraps the continuing note', async () => {
    // L40's 10-line note splits at the bottom of page 1; page 2 holds the rest of section 1, then a continuous section
    // with 2-inch side margins
    const PG = (side: number) => `<w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="1440" w:right="${side}" w:bottom="1440" w:left="${side}" w:header="720" w:footer="720" w:gutter="0"/>`
    const line = (t: string, sectPr = '') => `<w:p><w:pPr><w:spacing w:before="0" w:after="0"/>${sectPr}</w:pPr>${run(t)}${t === 'L40' ? reference(1) : ''}</w:p>`
    const section1 = Array.from({ length: 43 }, (_, i) => line(`L${i + 1}`, i === 42 ? `<w:sectPr>${PG(1440)}</w:sectPr>` : '')).join('')
    const section2 = Array.from({ length: 10 }, (_, i) => line(`M${i + 1}`, i === 9 ? `<w:sectPr><w:type w:val="continuous"/>${PG(2880)}</w:sectPr>` : '')).join('')
    const doc = await footnoteDocument(section1 + section2 + paragraph(run('end')), noteLines(1, 'note', 10))
    const pages = layoutDocx(doc, measure)
    expect(pageOfNote(pages, 'note1')).toBe(0)
    const page = pages[1]
    expect(page.lines.some(l => textOf(l) === 'L43') && page.lines.some(l => textOf(l) === 'M1')).toBe(true)
    const continued = page.footnotes?.lines ?? []
    expect(continued.length).toBeGreaterThan(0)
    expect(continued.map(textOf).join(' ')).toContain('note10')
    const left = 192, right = 816 - 192
    for (const note of continued) {
      expect(note.xPx).toBeGreaterThanOrEqual(left - PX_TOLERANCE)
      expect(note.xPx + note.contentWidthPx).toBeLessThanOrEqual(right + PX_TOLERANCE)
    }
    const band = footnoteSeparatorHeightPx(doc, measure, { fontFamily: doc.defaultFontFamily, fontSizePt: doc.defaultFontSizePt }, true)
    const noteTop = Math.min(...continued.map(l => l.yPx))
    for (const body of page.lines) expect(body.yPx + body.heightPx).toBeLessThanOrEqual(noteTop - band + PX_TOLERANCE)
    expect(pages.flatMap(p => p.diagnostics ?? [])).not.toContain('footnote-overflow')
  })

  it('a continuous section in the same column leaves a note that fits on its reference\'s page', async () => {
    // section 1 ends with 30 pt of spacing after its last line, below which the 1-line note of L1 still fits
    const PG = '<w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/>'
    const line = (t: string, after: number, sectPr = '') => `<w:p><w:pPr><w:spacing w:before="0" w:after="${after}"/>${sectPr}</w:pPr>${run(t)}${t === 'L1' ? reference(1) : ''}</w:p>`
    const section1 = Array.from({ length: 43 }, (_, i) => line(`L${i + 1}`, i === 42 ? 600 : 0, i === 42 ? `<w:sectPr>${PG}</w:sectPr>` : '')).join('')
    const section2 = Array.from({ length: 5 }, (_, i) => line(`M${i + 1}`, 0, i === 4 ? `<w:sectPr><w:type w:val="continuous"/>${PG}</w:sectPr>` : '')).join('')
    const doc = await footnoteDocument(section1 + section2 + paragraph(run('end')), noteLines(1, 'note', 1))
    const pages = layoutDocx(doc, measure)
    expect(pageOfText(pages, 'L43')).toBe(0)
    expect(pageOfNote(pages, 'note1')).toBe(0)
    expect(pages[0].footnotes!.separator!.widthPx).toBe(144)
  })

  it('the note area ends at the content bottom with a footer', async () => {
    // a 10-line footer is taller than the 1-inch bottom margin: the content bottom is above it
    const footer = `<w:ftr ${NS}>${Array.from({ length: 10 }, (_, i) => paragraph(run(`F${i}`))).join('')}</w:ftr>`
    const doc = await footnoteDocument(paragraph(run('Body') + reference(1)), noteLines(1, 'note', 3), { 'word/footer1.xml': footer }, undefined, '<w:footerReference w:type="default" r:id="rIdfooter1"/>')
    const pages = layoutDocx(doc, measure)
    const page = pages[0]
    expect(page.contentBottomPx).toBeLessThan(page.heightPx - 96)
    const notes = page.footnotes!.lines
    expect(notes.map(textOf).join(' ')).toContain('note3')
    const last = notes[notes.length - 1]
    expect(Math.abs(last.yPx + last.heightPx - page.contentBottomPx!)).toBeLessThanOrEqual(0.5)
  })
})

describe('footnote room: the pass loop with a PAGE field', () => {
  it('the pass loop settles with a PAGE field and footnote-only pages', async () => {
    // case Q of the Word fixture: 20 body lines, the first referencing a note longer than two pages' note room
    const body = Array.from({ length: 20 }, (_, i) => paragraph(run(`Q${String(i + 1).padStart(2, '0')} body line`) + (i === 0 ? reference(1) : ''))).join('')
    const pageField = `<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText xml:space="preserve"> PAGE </w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r>${run('9')}<w:r><w:fldChar w:fldCharType="end"/></w:r>`
    const footer = `<w:ftr ${NS}>${paragraph(run('Page ') + pageField + run(' end'))}</w:ftr>`
    const doc = await footnoteDocument(body, noteLines(1, 'note', 130), { 'word/footer1.xml': footer }, undefined, '<w:footerReference w:type="default" r:id="rIdfooter1"/>')
    const pages = layoutDocx(doc, measure)
    expect(pages.some(page => page.lines.length === 0 && (page.footnotes?.lines.length ?? 0) > 0), 'a page holding only footnotes').toBe(true)
    expect(pages.filter(page => page.diagnostics?.includes('field-layout-nonconvergence'))).toHaveLength(0)

    const { getPaintables } = await import('../src/render/paint')
    const paintables = await getPaintables(doc as never)
    expect(paintables).toHaveLength(pages.length)
    const numbers = paintables.map(({ spec, paint }) => {
      const ctx = createCanvas(Math.ceil(spec.widthPx), Math.ceil(spec.heightPx)).getContext('2d')
      const calls: string[] = []
      const spy = new Proxy(ctx as unknown as object, {
        get(target, prop) {
          if (prop === 'fillText') return (t: string) => { calls.push(String(t)) }
          const value = (target as Record<string | symbol, unknown>)[prop]
          return typeof value === 'function' ? value.bind(target) : value
        },
        // node-canvas rejects the proxy as a receiver, so assignments go straight to the target
        set(target, prop, value) {
          ;(target as Record<string | symbol, unknown>)[prop] = value
          return true
        },
      }) as unknown as CanvasRenderingContext2D
      paint(spy)
      return Number(/Page\s*(\d+)\s*end/.exec(calls.join(''))?.[1])
    })
    expect(numbers).toEqual(pages.map((_, i) => i + 1))
  })
})

describe('footnote room: a note column with no width', () => {
  // 6120 twips on each side of a 12240-twip page leave no text column
  const page = (side: number) => `<w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="1440" w:right="${side}" w:bottom="1440" w:left="${side}" w:header="720" w:footer="720" w:gutter="0"/>`
  const line = (runs: string, sectPr = '') => `<w:p><w:pPr><w:spacing w:before="0" w:after="0"/>${sectPr}</w:pPr>${runs}</w:p>`

  it('a reference in a fixed-width table cell of a zero-width section reports its note', async () => {
    const table = `<w:tbl><w:tblGrid><w:gridCol w:w="3000"/></w:tblGrid><w:tr><w:tc><w:tcPr><w:tcW w:w="3000" w:type="dxa"/></w:tcPr>${line(run('cell') + reference(1))}</w:tc></w:tr></w:tbl>`
    const doc = await footnoteDocument(table + line(run('after'), `<w:sectPr>${page(6120)}</w:sectPr>`) + paragraph(run('end')), noteLines(1, 'note', 1))
    const pages = layoutDocx(doc, measure)
    expect(pageOfNote(pages, 'note1')).toBe(-1)
    expect(pages[0].diagnostics ?? []).toContain('footnote-overflow')
  })

  it('carried lines of a split note report when a continuous zero-width section starts the next page', async () => {
    // L40 references a 10-line note that splits; the continuous section after L43 has no text column
    const section1 = Array.from({ length: 43 }, (_, i) => line(run(`L${i + 1}`) + (i === 39 ? reference(1) : ''), i === 42 ? `<w:sectPr>${page(1440)}</w:sectPr>` : '')).join('')
    const doc = await footnoteDocument(section1 + line(run('M1'), `<w:sectPr><w:type w:val="continuous"/>${page(6120)}</w:sectPr>`) + paragraph(run('end')), noteLines(1, 'note', 10))
    const pages = layoutDocx(doc, measure)
    expect(pageOfNote(pages, 'note1')).toBe(0)
    expect(pageOfNote(pages, 'note10')).toBe(-1)
    expect(pages.flatMap(p => p.diagnostics ?? [])).toContain('footnote-overflow')
  })
})

describe('footnote room: spacing before at the top of a page', () => {
  /** 60 body lines; `before` gives line `at` (1-based) 24 pt of spacing before, and line 30 references `note` when given. */
  const bodyWith = (at: number, withNote: boolean) => Array.from({ length: 60 }, (_, i) => `<w:p><w:pPr><w:spacing w:before="${i + 1 === at ? 480 : 0}" w:after="0"/></w:pPr>${run(`B${i + 1}`)}${withNote && i === 29 ? reference(1) : ''}</w:p>`).join('')

  it('the paragraph after a page closed by a split note drops its spacing before, as a rolled one does', async () => {
    const split = layoutDocx(await footnoteDocument(bodyWith(31, true), noteLines(1, 'n', 40)), measure)
    const rolled = layoutDocx(await footnoteDocument(bodyWith(47, false), noteLines(1, 'n', 1)), measure)
    expect(textOf(split[1].lines[0])).toBe('B31')
    expect(textOf(rolled[1].lines[0])).toBe('B47')
    expect(split[1].lines[0].yPx).toBe(rolled[1].lines[0].yPx)
    expect(split[1].lines[0].yPx).toBe(96)
  })
})

describe('footnote room: the separator a unit is placed under', () => {
  it('a note line that fits under the normal separator is shown, though the continuation separator is taller', async () => {
    // Letter page, 96 px margins: 864 px of content. The 525 pt (700 px) picture line fits below its reference under the
    // one-line normal separator, not under the eleven-line (about 200 px) continuation separator.
    const separator = `<w:footnote w:type="separator" w:id="-1">${paragraph(run('-'))}</w:footnote>`
    const continuation = `<w:footnote w:type="continuationSeparator" w:id="0">${paragraph(Array.from({ length: 11 }, () => run('=')).join(br))}</w:footnote>`
    const doc = await footnoteDocument(paragraph(run('Body line') + reference(1)), `${separator}${continuation}<w:footnote w:id="1">${picture(525)}</w:footnote>`, pictureFiles)
    const defaults = { fontFamily: doc.defaultFontFamily, fontSizePt: doc.defaultFontSizePt }
    expect(footnoteSeparatorHeightPx(doc, measure, defaults, false)).toBeLessThan(20)
    expect(footnoteSeparatorHeightPx(doc, measure, defaults, true)).toBeGreaterThan(190)
    const pages = layoutDocx(doc, measure)
    expect(pages[0].lines.map(textOf).join(' ')).toContain('Body line')
    expect(pages[0].footnotes?.lines ?? []).toHaveLength(1)
    expect(pages[0].footnotes!.lines[0].heightPx).toBeGreaterThanOrEqual(700 - PX_TOLERANCE)
    expect(pages.flatMap(page => page.diagnostics ?? [])).not.toContain('footnote-overflow')
  })
})

describe('footnote room: tables after a split note and repeated headers', () => {
  const grid = '<w:tblGrid><w:gridCol w:w="9360"/></w:tblGrid>'
  it('continued footnote text on a page that starts with a table: the rows stop above it', async () => {
    // line 40 refers to a 20-line note: it splits, and its rest arrives on the page the table starts
    const lines = Array.from({ length: 40 }, (_, i) => paragraph(run(`L${i + 1}`) + (i === 39 ? reference(1) : ''))).join('')
    const rows = Array.from({ length: 50 }, (_, i) => tableRow(run(`R${i + 1}`))).join('')
    const pages = layoutDocx(await footnoteDocument(lines + `<w:tbl>${grid}${rows}</w:tbl>`, noteLines(1, 'note', 20)), measure)
    const tablePage = pageOfText(pages, 'R1')
    expect(tablePage).toBe(1)
    expect(pageOfNote(pages, 'note1')).toBe(0)
    expect(pageOfNote(pages, 'note20')).toBe(tablePage)
    const page = pages[tablePage]
    const rowsBottom = Math.max(...page.lines.map(line => line.yPx + line.heightPx))
    const band = footnoteSeparatorHeightPx(await footnoteDocument('', ''), measure, { fontFamily: 'Times New Roman', fontSizePt: 12 }, true)
    expect(rowsBottom).toBeLessThanOrEqual(page.footnotes!.separator!.yPx - band / 2 + PX_TOLERANCE)
    const shown = pages.flatMap(p => (p.footnotes?.lines ?? []).map(textOf)).join(' ')
    for (let i = 1; i <= 20; i++) expect(shown).toContain(`note${i}`)
    expect(pages.flatMap(p => p.diagnostics ?? [])).not.toContain('footnote-overflow')
  })

  it('a row that moves to the next page with its note comes under the repeated header row', async () => {
    const header = `<w:tr><w:trPr><w:tblHeader/></w:trPr><w:tc><w:tcPr><w:tcW w:w="9360" w:type="dxa"/></w:tcPr>${paragraph(run('Head'))}</w:tc></w:tr>`
    // the header and 45 rows fill a page; R45's note has no room under it
    const rows = Array.from({ length: 50 }, (_, i) => tableRow(run(`R${i + 1}`) + (i === 44 ? reference(1) : ''))).join('')
    const pages = layoutDocx(await footnoteDocument(`<w:tbl>${grid}${header}${rows}</w:tbl>`, noteLines(1, 'note', 3)), measure)
    const rowPage = pageOfText(pages, 'R45')
    expect(rowPage).toBe(1)
    expect(pageOfText(pages, 'R44')).toBe(0)
    expect(pageOfNote(pages, 'note3')).toBe(rowPage)
    const texts = pages[rowPage].lines.map(textOf)
    expect(texts[0]).toBe('Head')
    expect(texts[1]).toMatch(/^R45/)
    expect(pages.flatMap(p => p.diagnostics ?? [])).not.toContain('footnote-overflow')
  })
})
