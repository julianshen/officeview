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
    // without footnotes they fit under the picture; above a footnote they have no room left and continue on the next
    // page (item 1 of the parked footnote items, owner 2026-12-18)
    if (footnotes) {
      expect(pages).toHaveLength(2)
      expect(pages[0].endnotes).toBeUndefined()
      expect(endnotePages(pages)).toEqual([1])
      expect(pages.flatMap(page => page.diagnostics ?? [])).not.toContain('endnote-overflow')
    } else {
      expect(pages).toHaveLength(1)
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

// Item 1 of the parked footnote items (#193): endnotes that don't fit continue on the next page, stacked there the same
// way, bottom-anchored above that page's footnotes if it has any (owner, 2026-12-18).

/** Lines `<prefix>.01` … joined by line breaks in one paragraph, 10 pt. */
const brLines = (prefix: string, count: number) => paragraph(Array.from({ length: count }, (_, i) => `<w:r><w:rPr>${FONT.replace('w:val="24"', 'w:val="20"')}</w:rPr>${i > 0 ? '<w:br/>' : ''}<w:t xml:space="preserve">${prefix}.${String(i + 1).padStart(2, '0')} note line</w:t></w:r>`).join(''))

/**
 * A Letter page document: `bodyLines` body lines `B01` …, the first holding the endnote references and the last the
 * footnote reference; endnote k (1-based) of
 * `endnoteLines[k - 1]` lines `e<k>.01` … in one paragraph; with `footnoteLines`, a footnote of that many lines `f.01` …;
 * with `numPages`, a footer "page X of Y" with PAGE and NUMPAGES fields.
 */
async function continuedEndnoteDocument(bodyLines: number, endnoteLines: number[], footnoteLines = 0, numPages = false) {
  const enRefs = endnoteLines.map((_, k) => `<w:r><w:rPr>${FONT}<w:vertAlign w:val="superscript"/></w:rPr><w:endnoteReference w:id="${k + 1}"/></w:r>`).join('')
  const body = Array.from({ length: bodyLines }, (_, i) => paragraph(run(`B${String(i + 1).padStart(2, '0')} body line`) + (i === 0 ? enRefs : '') + (i === bodyLines - 1 && footnoteLines > 0 ? footnoteReference : ''))).join('')
  const zip = new JSZip()
  zip.file('[Content_Types].xml', '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>')
  zip.file('_rels/.rels', `${REL_HEAD}<Relationship Id="rId1" Type="${REL}/officeDocument" Target="word/document.xml"/></Relationships>`)
  zip.file('word/_rels/document.xml.rels', `${REL_HEAD}${footnoteLines > 0 ? `<Relationship Id="rIdFn" Type="${REL}/footnotes" Target="footnotes.xml"/>` : ''}<Relationship Id="rIdEn" Type="${REL}/endnotes" Target="endnotes.xml"/>${numPages ? `<Relationship Id="rIdFt" Type="${REL}/footer" Target="footer1.xml"/>` : ''}</Relationships>`)
  const footerRef = numPages ? '<w:footerReference w:type="default" r:id="rIdFt"/>' : ''
  zip.file('word/document.xml', `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:document ${PIC_NS}><w:body>${body}<w:sectPr>${footerRef}<w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/></w:sectPr></w:body></w:document>`)
  if (footnoteLines > 0) zip.file('word/footnotes.xml', `<w:footnotes ${NS}><w:footnote w:id="1">${brLines('f', footnoteLines)}</w:footnote></w:footnotes>`)
  zip.file('word/endnotes.xml', `<w:endnotes ${NS}>${endnoteLines.map((count, k) => `<w:endnote w:id="${k + 1}">${brLines(`e${k + 1}`, count)}</w:endnote>`).join('')}</w:endnotes>`)
  if (numPages) zip.file('word/footer1.xml', `<w:ftr ${NS}>${paragraph(`${run('page ')}${field('PAGE')}${run(' of ')}${field('NUMPAGES')}`)}</w:ftr>`)
  return parseDocx(await OfficePackage.load(await zip.generateAsync({ type: 'uint8array' })))
}

/** A complex field with the instruction `name` and a cached result of 1. */
const field = (name: string) => `<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText xml:space="preserve"> ${name} </w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r>${run('1')}<w:r><w:fldChar w:fldCharType="end"/></w:r>`
const LINE_LABEL = /\b([ef]\d?\.\d\d) note line/
/** The endnote line labels on each page, in order. */
const endnoteLabelsByPage = (pages: PageLayout[]) => pages.map(page => (page.endnotes?.lines ?? []).flatMap(line => LINE_LABEL.exec(textOf(line))?.[1] ?? []))
const allLabels = (prefix: string, count: number) => Array.from({ length: count }, (_, i) => `${prefix}.${String(i + 1).padStart(2, '0')}`)
const diagnosticsOf = (pages: PageLayout[]) => pages.flatMap(page => page.diagnostics ?? [])

/** Lines on one page that overlap each other, or run past `bottomPx`. */
function expectStacked(lines: LineBox[], bottomPx: number) {
  lines.forEach((line, i) => {
    if (i > 0) expect(line.yPx).toBeGreaterThanOrEqual(lines[i - 1].yPx + lines[i - 1].heightPx - 1e-6)
    expect(line.yPx + line.heightPx).toBeLessThanOrEqual(bottomPx + 1e-6)
  })
}

describe('endnotes that do not fit', () => {
  it('endnotes that do not fit continue on the next page', async () => {
    // 40 body lines leave room for a few note lines: the 3 lines of the first endnote and the 40 of the second do not fit
    const pages = layoutDocx(await continuedEndnoteDocument(40, [3, 40]), measure)
    const byPage = endnoteLabelsByPage(pages)
    expect(byPage.flat()).toEqual([...allLabels('e1', 3), ...allLabels('e2', 40)])
    expect(pages).toHaveLength(2)
    expect(byPage[1].at(-1)).toBe('e2.40')
    expect(byPage[0].length).toBeGreaterThan(0)
    for (const page of pages) expectStacked(page.endnotes?.lines ?? [], page.contentBottomPx ?? page.heightPx - 96)
    expect(diagnosticsOf(pages)).not.toContain('endnote-overflow')
  })

  it('continued endnotes share a page with a continued footnote', async () => {
    // a 50-line footnote referenced on the last of 40 body lines: part of it and of the endnotes go on to page 2
    const pages = layoutDocx(await continuedEndnoteDocument(40, [3, 30], 50), measure)
    const byPage = endnoteLabelsByPage(pages)
    expect(byPage.flat()).toEqual([...allLabels('e1', 3), ...allLabels('e2', 30)])
    const footnoteLabels = pages.flatMap(page => (page.footnotes?.lines ?? []).flatMap(line => LINE_LABEL.exec(textOf(line))?.[1] ?? []))
    expect(footnoteLabels).toEqual(allLabels('f', 50))
    const shared = pages.find((page, i) => i > 0 && (page.endnotes?.lines.length ?? 0) > 0 && (page.footnotes?.lines.length ?? 0) > 0)
    expect(shared, 'a later page holds both continued endnotes and continued footnotes').toBeDefined()
    // stacked above the footnotes: the endnotes end above the footnote separator
    expectStacked(shared!.endnotes!.lines, shared!.footnotes!.separator!.yPx)
    expect(diagnosticsOf(pages)).not.toContain('endnote-overflow')
    expect(diagnosticsOf(pages)).not.toContain('footnote-overflow')
  })

  it('a NUMPAGES footer counts the endnote page', async () => {
    const doc = await continuedEndnoteDocument(40, [3, 40], 0, true)
    const pages = layoutDocx(doc, measure)
    expect(pages).toHaveLength(2)
    expect(diagnosticsOf(pages)).not.toContain('field-layout-nonconvergence')
    expect(diagnosticsOf(pages)).not.toContain('endnote-overflow')
    const { getPaintables } = await import('../src/render/paint')
    const paintables = await getPaintables(doc as never)
    expect(paintables).toHaveLength(2)
    for (const [i, { spec, paint }] of paintables.entries()) {
      const ctx = createCanvas(Math.ceil(spec.widthPx), Math.ceil(spec.heightPx)).getContext('2d')
      const calls: string[] = []
      const spy = new Proxy(ctx as unknown as object, {
        get(target, prop) {
          if (prop === 'fillText') return (t: string) => { calls.push(String(t)) }
          const value = (target as Record<string | symbol, unknown>)[prop]
          return typeof value === 'function' ? value.bind(target) : value
        },
        set(target, prop, value) {
          ;(target as Record<string | symbol, unknown>)[prop] = value
          return true
        },
      }) as unknown as CanvasRenderingContext2D
      await paint(spy)
      expect(calls.join(''), `footer of page ${i + 1}`).toContain(`page ${i + 1} of 2`)
    }
  })

  it('endnotes continue without footnotes', async () => {
    // one endnote paragraph of 70 lines (more than a page): it fills the rest of page 1, all of page 2 and ends on page 3
    const pages = layoutDocx(await continuedEndnoteDocument(10, [70]), measure)
    const byPage = endnoteLabelsByPage(pages)
    expect(byPage.flat()).toEqual(allLabels('e1', 70))
    expect(byPage.filter(labels => labels.length > 0).length).toBeGreaterThanOrEqual(2)
    for (const page of pages) expectStacked(page.endnotes?.lines ?? [], page.contentBottomPx ?? page.heightPx - 96)
    expect(diagnosticsOf(pages)).not.toContain('endnote-overflow')
  })
})

describe('endnotes that do not fit: tables and lines taller than a page', () => {
  /**
   * A Letter page document of `bodyLines` body lines, the first referencing endnote 1, which is `endnote` (XML); with
   * `separators`, the endnotes part also holds those notes (XML).
   */
  async function withEndnote(bodyLines: number, endnote: string, separators = '') {
    const enRef = `<w:r><w:rPr>${FONT}<w:vertAlign w:val="superscript"/></w:rPr><w:endnoteReference w:id="1"/></w:r>`
    const body = Array.from({ length: bodyLines }, (_, i) => paragraph(run(`B${String(i + 1).padStart(2, '0')} body line`) + (i === 0 ? enRef : ''))).join('')
    const zip = new JSZip()
    zip.file('[Content_Types].xml', '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>')
    zip.file('_rels/.rels', `${REL_HEAD}<Relationship Id="rId1" Type="${REL}/officeDocument" Target="word/document.xml"/></Relationships>`)
    zip.file('word/_rels/document.xml.rels', `${REL_HEAD}<Relationship Id="rIdEn" Type="${REL}/endnotes" Target="endnotes.xml"/></Relationships>`)
    zip.file('word/document.xml', `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:document ${PIC_NS}><w:body>${body}<w:sectPr><w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/></w:sectPr></w:body></w:document>`)
    zip.file('word/endnotes.xml', `<w:endnotes ${NS}>${separators}<w:endnote w:id="1">${endnote}</w:endnote></w:endnotes>`)
    return parseDocx(await OfficePackage.load(await zip.generateAsync({ type: 'uint8array' })))
  }
  const rowsShown = (pages: PageLayout[]) => pages.flatMap(page => (page.endnotes?.lines ?? []).flatMap(line => /^row (\d+)$/.exec(textOf(line))?.[1] ?? []).map(Number))

  it('an endnote table taller than the room continues on the next page by rows', async () => {
    const pages = layoutDocx(await withEndnote(3, table(80)), measure)
    expect(rowsShown(pages)).toEqual(Array.from({ length: 80 }, (_, i) => i + 1))
    expect(pages.length).toBeGreaterThan(1)
    expect(diagnosticsOf(pages)).not.toContain('endnote-overflow')
    // each page's rows are one table box, inside the page
    for (const page of pages) {
      for (const box of page.tables) {
        expect(box.yPx + box.rows.reduce((h, row) => h + row.heightPx, 0)).toBeLessThanOrEqual((page.contentBottomPx ?? page.heightPx - 96) + 1e-6)
      }
    }
  })

  it('an endnote line taller than a page is reported without a blank page', async () => {
    // a 700 pt exact line: no page has room for it; the 3-line endnote after it still shows, on the body page
    const tall = `<w:p><w:pPr><w:spacing w:before="0" w:after="0" w:line="14000" w:lineRule="exact"/></w:pPr>${run('tall line')}</w:p>`
    const doc = await withEndnote(3, tall + brLines('e1', 3))
    const pages = layoutDocx(doc, measure)
    expect(pages).toHaveLength(1)
    expect(endnoteLabelsByPage(pages)).toEqual([allLabels('e1', 3)])
    expect(pages[0].diagnostics ?? []).toContain('endnote-overflow')
  })

  it('an endnote that fits under the body is kept, however tall the continuation separator', async () => {
    // a 100 pt endnote line fits the body page under the normal separator; a 600 pt continuation separator would leave
    // a later page no room for it, but no later page is needed (Codex review of #197)
    const exact = (pt: number) => `<w:spacing w:before="0" w:after="0" w:line="${pt * 20}" w:lineRule="exact"/>`
    const separators = `<w:endnote w:type="separator" w:id="-1"><w:p><w:pPr>${exact(12)}</w:pPr><w:r><w:separator/></w:r></w:p></w:endnote><w:endnote w:type="continuationSeparator" w:id="0"><w:p><w:pPr>${exact(600)}</w:pPr><w:r><w:continuationSeparator/></w:r></w:p></w:endnote>`
    const tall = `<w:p><w:pPr>${exact(100)}</w:pPr>${run('tall line')}</w:p>`
    const pages = layoutDocx(await withEndnote(3, tall, separators), measure)
    expect(pages).toHaveLength(1)
    expect((pages[0].endnotes?.lines ?? []).map(textOf).join('')).toContain('tall line')
    expect(pages[0].diagnostics ?? []).not.toContain('endnote-overflow')
  })
})

it('an endnote too tall for the endnote page under a tall first-page header goes on to the next page', async () => {
  // a 350 pt first-page header leaves page 1 about 300 pt of room; a 400 pt endnote line fits page 2, which has the
  // default (empty) header and the room of the margins (Codex review of #197)
  const exact = (pt: number) => `<w:spacing w:before="0" w:after="0" w:line="${pt * 20}" w:lineRule="exact"/>`
  const zip = new JSZip()
  zip.file('[Content_Types].xml', '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>')
  zip.file('_rels/.rels', `${REL_HEAD}<Relationship Id="rId1" Type="${REL}/officeDocument" Target="word/document.xml"/></Relationships>`)
  zip.file('word/_rels/document.xml.rels', `${REL_HEAD}<Relationship Id="rIdEn" Type="${REL}/endnotes" Target="endnotes.xml"/><Relationship Id="rIdH" Type="${REL}/header" Target="header1.xml"/></Relationships>`)
  zip.file('word/document.xml', `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:document ${PIC_NS}><w:body>${paragraph(run('Body') + endnoteReference)}<w:sectPr><w:headerReference w:type="first" r:id="rIdH"/><w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/><w:titlePg/></w:sectPr></w:body></w:document>`)
  zip.file('word/header1.xml', `<w:hdr ${NS}><w:p><w:pPr>${exact(350)}</w:pPr>${run('first header')}</w:p></w:hdr>`)
  zip.file('word/endnotes.xml', `<w:endnotes ${NS}><w:endnote w:id="1"><w:p><w:pPr>${exact(400)}</w:pPr>${run('tall endnote')}</w:p></w:endnote></w:endnotes>`)
  const pages = layoutDocx(await parseDocx(await OfficePackage.load(await zip.generateAsync({ type: 'uint8array' }))), measure)
  expect(pages).toHaveLength(2)
  expect((pages[1].endnotes?.lines ?? []).map(textOf).join('')).toContain('tall endnote')
  expect(pages.flatMap(page => page.diagnostics ?? [])).not.toContain('endnote-overflow')
})

it('an endnote table row after a dropped row is boxed around its text', async () => {
  // rows of 20, 700 and 20 pt: the 700 pt row fits no page and is reported; the rows kept are stacked, and the last
  // row's cell box (what borders and shading are painted in) holds its text, not 700 pt below it (Codex review of #197)
  const exact = (pt: number) => `<w:spacing w:before="0" w:after="0" w:line="${pt * 20}" w:lineRule="exact"/>`
  const row = (pt: number, text: string) => `<w:tr><w:tc><w:tcPr><w:tcW w:w="5000" w:type="dxa"/></w:tcPr><w:p><w:pPr>${exact(pt)}</w:pPr>${run(text)}</w:p></w:tc></w:tr>`
  const tbl = `<w:tbl><w:tblPr><w:tblW w:w="5000" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="5000"/></w:tblGrid>${row(20, 'cell one')}${row(700, 'cell tall')}${row(20, 'cell three')}</w:tbl>`
  const zip = new JSZip()
  zip.file('[Content_Types].xml', '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>')
  zip.file('_rels/.rels', `${REL_HEAD}<Relationship Id="rId1" Type="${REL}/officeDocument" Target="word/document.xml"/></Relationships>`)
  zip.file('word/_rels/document.xml.rels', `${REL_HEAD}<Relationship Id="rIdEn" Type="${REL}/endnotes" Target="endnotes.xml"/></Relationships>`)
  zip.file('word/document.xml', `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:document ${PIC_NS}><w:body>${paragraph(run('Body') + endnoteReference)}<w:sectPr><w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/></w:sectPr></w:body></w:document>`)
  zip.file('word/endnotes.xml', `<w:endnotes ${NS}><w:endnote w:id="1">${tbl}</w:endnote></w:endnotes>`)
  const pages = layoutDocx(await parseDocx(await OfficePackage.load(await zip.generateAsync({ type: 'uint8array' }))), measure)
  expect(pages).toHaveLength(1)
  const box = pages[0].tables[0]
  expect(box.rows).toHaveLength(2)
  expect(box.rows[1].yPx).toBeCloseTo(box.rows[0].yPx + box.rows[0].heightPx, 3)
  const three = pages[0].endnotes!.lines.find(line => textOf(line) === 'cell three')!
  const cell = box.rows[1].cells[0]
  expect(three.yPx).toBeGreaterThanOrEqual(box.yPx + cell.yPx - 1e-6)
  expect(three.yPx + three.heightPx).toBeLessThanOrEqual(box.yPx + cell.yPx + cell.heightPx + 1e-6)
  expect(pages[0].diagnostics ?? []).toContain('endnote-overflow')
})

describe('an endnote table with a cell merged across a page break', () => {
  // three 300 pt rows; the first column is one shaded cell merged down all three. Two rows fit the endnote page, the
  // third goes on to the next (Codex review of #197)
  async function mergedTable() {
    const tc = (merge: 'restart' | 'continue', text: string) => `<w:tc><w:tcPr><w:tcW w:w="2500" w:type="dxa"/><w:vMerge${merge === 'restart' ? ' w:val="restart"' : ''}/><w:shd w:val="clear" w:color="auto" w:fill="FFCC00"/></w:tcPr>${paragraph(run(text))}</w:tc>`
    const plain = (text: string) => `<w:tc><w:tcPr><w:tcW w:w="2500" w:type="dxa"/></w:tcPr>${paragraph(run(text))}</w:tc>`
    const row = (i: number) => `<w:tr><w:trPr><w:trHeight w:val="6000" w:hRule="exact"/></w:trPr>${tc(i === 1 ? 'restart' : 'continue', i === 1 ? 'merged' : '')}${plain(`row ${i}`)}</w:tr>`
    const tbl = `<w:tbl><w:tblPr><w:tblW w:w="5000" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="2500"/><w:gridCol w:w="2500"/></w:tblGrid>${row(1)}${row(2)}${row(3)}</w:tbl>`
    const zip = new JSZip()
    zip.file('[Content_Types].xml', '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>')
    zip.file('_rels/.rels', `${REL_HEAD}<Relationship Id="rId1" Type="${REL}/officeDocument" Target="word/document.xml"/></Relationships>`)
    zip.file('word/_rels/document.xml.rels', `${REL_HEAD}<Relationship Id="rIdEn" Type="${REL}/endnotes" Target="endnotes.xml"/></Relationships>`)
    zip.file('word/document.xml', `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:document ${PIC_NS}><w:body>${paragraph(run('Body') + endnoteReference)}<w:sectPr><w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/></w:sectPr></w:body></w:document>`)
    zip.file('word/endnotes.xml', `<w:endnotes ${NS}><w:endnote w:id="1">${tbl}</w:endnote></w:endnotes>`)
    return layoutDocx(await parseDocx(await OfficePackage.load(await zip.generateAsync({ type: 'uint8array' }))), measure)
  }
  /** The shaded (merged) column's boxes on `page`, in page coordinates. */
  const mergedBoxes = (page: PageLayout) => page.tables.flatMap(box => box.rows.flatMap(row => row.cells.filter(cell => cell.fill !== undefined).map(cell => ({ top: box.yPx + cell.yPx, bottom: box.yPx + cell.yPx + cell.heightPx }))))
  const rowSpan = (page: PageLayout) => page.tables.map(box => ({ top: box.yPx + box.rows[0].yPx, bottom: box.yPx + box.rows.at(-1)!.yPx + box.rows.at(-1)!.heightPx }))

  it('splits the table: two rows on the endnote page, the third on the next', async () => {
    const pages = await mergedTable()
    expect(pages).toHaveLength(2)
    expect(pages.map(page => page.tables.flatMap(box => box.rows).length)).toEqual([2, 1])
  })

  it('clips the merged cell to the rows on the endnote page', async () => {
    const [first] = await mergedTable()
    expect(mergedBoxes(first)).toHaveLength(1)
    const [box] = mergedBoxes(first)
    const [rows] = rowSpan(first)
    expect(box.top).toBeCloseTo(rows.top, 3)
    expect(box.bottom).toBeCloseTo(rows.bottom, 3)
    expect(box.bottom).toBeLessThanOrEqual((first.contentBottomPx ?? first.heightPx - 96) + 1e-6)
  })

  it('continues the merged cell, shaded, over its rows on the next page', async () => {
    const [, second] = await mergedTable()
    expect(mergedBoxes(second)).toHaveLength(1)
    const [box] = mergedBoxes(second)
    const [rows] = rowSpan(second)
    expect(box.top).toBeCloseTo(rows.top, 3)
    expect(box.bottom).toBeCloseTo(rows.bottom, 3)
  })
})
