// @vitest-environment node
// Which page the endnotes go on, and where they start, when the last body content is a picture or a table.
import { createCanvas } from 'canvas'
import JSZip from 'jszip'
import { describe, expect, it } from 'vitest'
import { OfficePackage } from '../src/core/zip'
import { createMeasurer, layoutDocx, type LineBox, type PageLayout } from '../src/docx/layout'
import { parseDocx } from '../src/docx/parse'

const measure = createMeasurer(createCanvas(10, 10).getContext('2d') as unknown as CanvasRenderingContext2D)
const NS = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"'
const PIC_NS = `${NS} xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"`
const REL_HEAD = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
const REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
const FONT = '<w:rFonts w:ascii="Times New Roman" w:hAnsi="Times New Roman" w:cs="Times New Roman"/><w:sz w:val="24"/>'
const PNG = new Uint8Array([0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a])
const EMU_PER_PT = 12700
const run = (t: string) => `<w:r><w:rPr>${FONT}</w:rPr><w:t xml:space="preserve">${t}</w:t></w:r>`
const paragraph = (runs: string) => `<w:p><w:pPr><w:spacing w:before="0" w:after="0"/></w:pPr>${runs}</w:p>`
const pageBreak = `<w:p><w:r><w:br w:type="page"/></w:r></w:p>`
const footnoteReference = `<w:r><w:rPr>${FONT}<w:vertAlign w:val="superscript"/></w:rPr><w:footnoteReference w:id="1"/></w:r>`
const endnoteReference = `<w:r><w:rPr>${FONT}<w:vertAlign w:val="superscript"/></w:rPr><w:endnoteReference w:id="1"/></w:r>`
const graphic = (pt: number) => `<a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:pic><pic:nvPicPr><pic:cNvPr id="2" name="pic"/><pic:cNvPicPr/></pic:nvPicPr><pic:blipFill><a:blip r:embed="rIdBody"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill><pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="914400" cy="${pt * EMU_PER_PT}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr></pic:pic></a:graphicData></a:graphic>`
/** A body paragraph holding only an inline picture `pt` points tall. */
const inlinePicture = (pt: number) => `<w:p><w:r><w:drawing><wp:inline><wp:extent cx="914400" cy="${pt * EMU_PER_PT}"/><wp:docPr id="2" name="pic"/>${graphic(pt)}</wp:inline></w:drawing></w:r></w:p>`
/** A floating picture `pt` points tall, `downPt` below its paragraph; top-and-bottom wrap, or behind the text. */
const floatingPicture = (pt: number, downPt: number, behindDoc: boolean) => `<w:r><w:drawing><wp:anchor distT="0" distB="0" distL="0" distR="0" simplePos="0" relativeHeight="1" behindDoc="${behindDoc ? 1 : 0}" locked="0" layoutInCell="1" allowOverlap="1"><wp:simplePos x="0" y="0"/><wp:positionH relativeFrom="column"><wp:posOffset>0</wp:posOffset></wp:positionH><wp:positionV relativeFrom="paragraph"><wp:posOffset>${downPt * EMU_PER_PT}</wp:posOffset></wp:positionV><wp:extent cx="914400" cy="${pt * EMU_PER_PT}"/>${behindDoc ? '<wp:wrapNone/>' : '<wp:wrapTopAndBottom/>'}<wp:docPr id="3" name="float"/>${graphic(pt)}</wp:anchor></w:drawing></w:r>`
/** A one-column table of `rows` rows of text. */
const table = (rows: number) => `<w:tbl><w:tblPr><w:tblW w:w="5000" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="5000"/></w:tblGrid>${Array.from({ length: rows }, (_, i) => `<w:tr><w:tc><w:tcPr><w:tcW w:w="5000" w:type="dxa"/></w:tcPr>${paragraph(run(`row ${i + 1}`))}</w:tc></w:tr>`).join('')}</w:tbl>`

/**
 * A Letter page document with `body` and one endnote ("end one"); with `footnotes`, also a footnotes part holding one
 * footnote (`footnote`, by default "foot one"). The picture, in the body and in the footnote, is `rIdBody`.
 */
async function endnoteDocument(body: string, footnotes: boolean, footnote = paragraph(run('foot one'))) {
  const zip = new JSZip()
  zip.file('[Content_Types].xml', '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>')
  zip.file('_rels/.rels', `${REL_HEAD}<Relationship Id="rId1" Type="${REL}/officeDocument" Target="word/document.xml"/></Relationships>`)
  zip.file('word/_rels/document.xml.rels', `${REL_HEAD}${footnotes ? `<Relationship Id="rIdFn" Type="${REL}/footnotes" Target="footnotes.xml"/>` : ''}<Relationship Id="rIdEn" Type="${REL}/endnotes" Target="endnotes.xml"/><Relationship Id="rIdBody" Type="${REL}/image" Target="media/body.png"/></Relationships>`)
  zip.file('word/document.xml', `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:document ${PIC_NS}><w:body>${body}<w:sectPr><w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/></w:sectPr></w:body></w:document>`)
  if (footnotes) zip.file('word/footnotes.xml', `<w:footnotes ${PIC_NS}><w:footnote w:id="1">${footnote}</w:footnote></w:footnotes>`)
  if (footnotes) zip.file('word/_rels/footnotes.xml.rels', `${REL_HEAD}<Relationship Id="rIdBody" Type="${REL}/image" Target="media/body.png"/></Relationships>`)
  zip.file('word/endnotes.xml', `<w:endnotes ${NS}><w:endnote w:id="1">${paragraph(run('end one'))}</w:endnote></w:endnotes>`)
  zip.file('word/media/body.png', PNG)
  return parseDocx(await OfficePackage.load(await zip.generateAsync({ type: 'uint8array' })))
}
const textOf = (line: LineBox) => line.segs.map(seg => seg.text).join('')
const endnotePages = (pages: PageLayout[]) => pages.flatMap((page, i) => page.endnotes?.lines.some(line => textOf(line).includes('end one')) ? [i] : [])
const endnoteTop = (page: PageLayout) => Math.min(...page.endnotes!.lines.map(line => line.yPx))
/** The bottom of what takes space in the flow on `page`: text lines, tables, and pictures not behind the text. */
const contentBottom = (page: PageLayout) => Math.max(
  ...page.lines.map(line => line.yPx + line.heightPx),
  ...page.tables.map(t => t.yPx + t.rows.reduce((sum, row) => sum + row.heightPx, 0)),
  ...page.images.filter(image => !image.floating?.behindDoc && !image.repeated).map(image => image.yPx + image.heightPx),
)

describe.each([
  ['with a footnote', true],
  ['without footnotes', false],
])('endnote page (%s)', (_, footnotes) => {
  const footnote = footnotes ? footnoteReference : ''
  const doc = (body: string) => endnoteDocument(body, footnotes)
  const first = paragraph(run('Body') + footnote + endnoteReference)

  it('a last page holding only a picture takes the endnotes, under the picture', async () => {
    const pages = layoutDocx(await doc(first + pageBreak + inlinePicture(100)), measure)
    expect(endnotePages(pages)).toEqual([pages.length - 1])
    const last = pages[pages.length - 1]
    expect(endnoteTop(last)).toBeGreaterThanOrEqual(contentBottom(last))
  })

  it('a last page holding only a table takes the endnotes, under the table', async () => {
    const pages = layoutDocx(await doc(first + pageBreak + table(3)), measure)
    expect(endnotePages(pages)).toEqual([pages.length - 1])
    const last = pages[pages.length - 1]
    expect(endnoteTop(last)).toBeGreaterThanOrEqual(contentBottom(last))
  })

  it('the endnotes do not overlap a floating picture below the last text line', async () => {
    const pages = layoutDocx(await doc(paragraph(floatingPicture(580, 30, false) + run('Body') + footnote + endnoteReference)), measure)
    expect(pages).toHaveLength(1)
    // without footnotes they fit under the picture; above a footnote they have no room left and are reported
    if (footnotes) {
      expect(pages[0].endnotes).toBeUndefined()
      expect(pages[0].diagnostics).toContain('endnote-overflow')
    } else {
      expect(endnotePages(pages)).toEqual([0])
      expect(endnoteTop(pages[0])).toBeGreaterThanOrEqual(contentBottom(pages[0]))
    }
  })

  it('a picture behind the text does not move the endnotes', async () => {
    const behind = layoutDocx(await doc(paragraph(floatingPicture(580, 30, true) + run('Body') + footnote + endnoteReference)), measure)
    const plain = layoutDocx(await doc(first), measure)
    expect(endnoteTop(behind[0])).toBe(endnoteTop(plain[0]))
  })
})

describe('endnote page: footnote pictures are not body', () => {
  it('a footnote picture continued onto a page of footnote text only leaves the endnotes on the last body page', async () => {
    const br = `<w:r><w:rPr>${FONT}</w:rPr><w:br/></w:r>`
    const lines = Array.from({ length: 70 }, (_, i) => run(`f${i + 1}`)).join(br)
    const note = paragraph(lines) + `<w:p><w:r><w:drawing><wp:inline><wp:extent cx="914400" cy="${100 * EMU_PER_PT}"/><wp:docPr id="4" name="pic"/>${graphic(100)}</wp:inline></w:drawing></w:r></w:p>`
    const pages = layoutDocx(await endnoteDocument(paragraph(run('Body') + footnoteReference + endnoteReference), true, note), measure)
    const lastBody = pages.reduce((at, page, i) => page.lines.length > 0 ? i : at, -1)
    expect(pages.length).toBeGreaterThan(lastBody + 1)
    expect(pages.slice(lastBody + 1).some(page => page.images.length > 0)).toBe(true)
    expect(endnotePages(pages)).toEqual([lastBody])
  })
})

describe.each([
  ['with a footnote', true],
  ['without footnotes', false],
])('endnote page: a picture in the bottom margin (%s)', (_, footnotes) => {
  it('a square-wrapped picture anchored to the bottom of the page does not push the endnotes off it', async () => {
    const footnote = footnotes ? footnoteReference : ''
    // 40 pt tall, its bottom on the page's bottom edge: it sits in the bottom margin, under the text area
    const bottomPicture = `<w:r><w:drawing><wp:anchor distT="0" distB="0" distL="0" distR="0" simplePos="0" relativeHeight="1" behindDoc="0" locked="0" layoutInCell="1" allowOverlap="1"><wp:simplePos x="0" y="0"/><wp:positionH relativeFrom="column"><wp:posOffset>0</wp:posOffset></wp:positionH><wp:positionV relativeFrom="page"><wp:align>bottom</wp:align></wp:positionV><wp:extent cx="914400" cy="${40 * EMU_PER_PT}"/><wp:wrapSquare wrapText="bothSides"/><wp:docPr id="3" name="float"/>${graphic(40)}</wp:anchor></w:drawing></w:r>`
    const pages = layoutDocx(await endnoteDocument(paragraph(bottomPicture + run('Body') + footnote + endnoteReference), footnotes), measure)
    expect(endnotePages(pages)).toEqual([0])
    expect(pages[0].diagnostics ?? []).not.toContain('endnote-overflow')
  })
})

describe('endnote page: a picture in front of the text', () => {
  it('a picture in front of the text does not move the endnotes', async () => {
    const inFront = floatingPicture(580, 30, true).replace('behindDoc="1"', 'behindDoc="0"')
    // above a footnote: counted as body, the picture would leave the endnotes no room
    const front = layoutDocx(await endnoteDocument(paragraph(inFront + run('Body') + footnoteReference + endnoteReference), true), measure)
    const plain = layoutDocx(await endnoteDocument(paragraph(run('Body') + footnoteReference + endnoteReference), true), measure)
    expect(endnoteTop(front[0])).toBe(endnoteTop(plain[0]))
  })
})
