// @vitest-environment node
// Forced page breaks outside what the Word capture (docx-word-page-breaks-fixture) covers: stories where Word ignores
// a manual break, a style's pageBreakBefore switched off, and the compatibility-mode setting it depends on.
import JSZip from 'jszip'
import { createCanvas } from 'canvas'
import { describe, expect, it } from 'vitest'
import { OfficePackage } from '../src/core/zip'
import { paintDrawing } from '../src/docx/drawing'
import { createMeasurer, layoutDocx, renderPages } from '../src/docx/layout'
import { parseDocx } from '../src/docx/parse'
import type { DocxDrawing } from '../src/docx/types'
import { RECORD_TEXT } from '../src/core/text-recording'
import type { MeasureFn } from '../src/docx/layout'

const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'
const REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
const text = (s: string) => `<w:r><w:t xml:space="preserve">${s}</w:t></w:r>`
const PAGE_BREAK = '<w:r><w:br w:type="page"/></w:r>'

async function docx(body: string, parts: { header?: string; styles?: string; settings?: string; lastSectionType?: string } = {}) {
  const zip = new JSZip()
  const ct = 'application/vnd.openxmlformats-officedocument.wordprocessingml'
  zip.file('[Content_Types].xml', `<?xml version="1.0" encoding="UTF-8"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="${ct}.document.main+xml"/>${parts.header ? `<Override PartName="/word/header1.xml" ContentType="${ct}.header+xml"/>` : ''}${parts.styles ? `<Override PartName="/word/styles.xml" ContentType="${ct}.styles+xml"/>` : ''}${parts.settings ? `<Override PartName="/word/settings.xml" ContentType="${ct}.settings+xml"/>` : ''}</Types>`)
  zip.file('_rels/.rels', `<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${REL}/officeDocument" Target="word/document.xml"/></Relationships>`)
  zip.file('word/_rels/document.xml.rels', `<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${parts.header ? `<Relationship Id="hdr" Type="${REL}/header" Target="header1.xml"/>` : ''}${parts.styles ? `<Relationship Id="sty" Type="${REL}/styles" Target="styles.xml"/>` : ''}${parts.settings ? `<Relationship Id="set" Type="${REL}/settings" Target="settings.xml"/>` : ''}</Relationships>`)
  if (parts.header) zip.file('word/header1.xml', `<w:hdr xmlns:w="${W}">${parts.header}</w:hdr>`)
  if (parts.styles) zip.file('word/styles.xml', `<w:styles xmlns:w="${W}">${parts.styles}</w:styles>`)
  if (parts.settings) zip.file('word/settings.xml', `<w:settings xmlns:w="${W}">${parts.settings}</w:settings>`)
  const sect = `<w:sectPr>${parts.lastSectionType ? `<w:type w:val="${parts.lastSectionType}"/>` : ''}${parts.header ? `<w:headerReference w:type="default" r:id="hdr" xmlns:r="${REL}"/>` : ''}<w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720"/></w:sectPr>`
  zip.file('word/document.xml', `<w:document xmlns:w="${W}"><w:body>${body}${sect}</w:body></w:document>`)
  return parseDocx(await OfficePackage.load(await zip.generateAsync({ type: 'uint8array' })))
}

const measurer = () => createMeasurer(createCanvas(10, 10).getContext('2d') as unknown as CanvasRenderingContext2D)

describe('a manual page break outside the body flow', () => {
  it('in a header adds no page and no line break, and never reaches the canvas', async () => {
    const doc = await docx(`<w:p>${text('Body')}</w:p>`, { header: `<w:p>${text('Head1')}${PAGE_BREAK}${text('Head2')}</w:p>` })
    const pages = layoutDocx(doc, measurer())
    expect(pages).toHaveLength(1)
    const canvas = createCanvas(816, 1056)
    const ctx = canvas.getContext('2d')
    const drawn: Array<{ text: string; y: number }> = []
    const fill = ctx.fillText.bind(ctx)
    ctx.fillText = (s: string, x: number, y: number) => { drawn.push({ text: s, y }); fill(s, x, y) }
    renderPages(pages, ctx as unknown as CanvasRenderingContext2D)
    expect(drawn.some(d => d.text.includes('\f'))).toBe(false)
    const head1 = drawn.find(d => d.text.includes('Head1')), head2 = drawn.find(d => d.text.includes('Head2'))
    expect(head1 && head2 && head1.y).toBe(head2?.y)
  })

  it('in a Word text box is dropped: painted and recorded as if it were not there', () => {
    const paint = (text: string) => {
      const ctx = createCanvas(400, 100).getContext('2d')
      const drawn: Array<[string, number]> = [], recorded: string[] = []
      const fill = ctx.fillText.bind(ctx)
      ctx.fillText = (s: string, x: number, y: number) => { drawn.push([s, Math.round(x)]); fill(s, x, y) }
      Object.assign(ctx, { [RECORD_TEXT]: (s: string) => { recorded.push(s) } })
      const drawing: DocxDrawing = { kind: 'textbox', paragraphs: [{ runs: [{ text }], images: [], align: 'left' }], fontFamily: 'Calibri', fontSizePt: 12, insets: { left: 0, right: 0, top: 0, bottom: 0 } }
      paintDrawing(drawing, ctx as never, 400, 100)
      return { drawn, recorded }
    }
    const withBreak = paint('Box1\fBox2'), without = paint('Box1Box2')
    expect(withBreak.drawn).toEqual(without.drawn)
    expect(withBreak.recorded.join('')).toBe(without.recorded.join(''))
  })
})

describe('pageBreakBefore and its style', () => {
  const STYLES = `<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style><w:style w:type="paragraph" w:styleId="Chap"><w:name w:val="Chap"/><w:pPr><w:pageBreakBefore/></w:pPr></w:style>`

  it('w:val="0" on the paragraph switches off its style\'s page break', async () => {
    const doc = await docx(`<w:p>${text('One')}</w:p><w:p><w:pPr><w:pStyle w:val="Chap"/><w:pageBreakBefore w:val="0"/></w:pPr>${text('Two')}</w:p>`, { styles: STYLES })
    expect(layoutDocx(doc, measurer())).toHaveLength(1)
  })

  it('without a styles part, a direct pageBreakBefore still breaks', async () => {
    const doc = await docx(`<w:p>${text('One')}</w:p><w:p><w:pPr><w:pageBreakBefore/></w:pPr>${text('Two')}</w:p>`)
    expect(layoutDocx(doc, measurer())).toHaveLength(2)
  })
})

describe('compatibility mode', () => {
  const compat = (name: string, uri: string, val: string) => `<w:compat><w:compatSetting w:name="${name}" w:uri="${uri}" w:val="${val}"/></w:compat>`
  const WORD = 'http://schemas.microsoft.com/office/word'

  it('reads compatibilityMode from settings.xml', async () => {
    expect((await docx(`<w:p>${text('x')}</w:p>`, { settings: compat('compatibilityMode', WORD, '15') })).compatibilityMode).toBe(15)
  })

  it('ignores another setting, another namespace, and a value that is not a number', async () => {
    for (const settings of [compat('overrideTableStyleFontSizeAndJustification', WORD, '1'), compat('compatibilityMode', 'urn:other', '15'), compat('compatibilityMode', WORD, 'x')])
      expect((await docx(`<w:p>${text('x')}</w:p>`, { settings })).compatibilityMode).toBeUndefined()
  })
})

describe('the page a manual break starts', () => {
  // 0.6 em per character: line widths don't depend on the fonts installed
  const fixed: MeasureFn = (t, style) => t.length * style.fontSizePt * 0.6 * (96 / 72)
  const NS = 'xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"'

  it("lays the text after the break out against the new page's floats, not the old page's", async () => {
    const png = createCanvas(20, 20).toBuffer('image/png')
    const zip = new JSZip()
    zip.file('[Content_Types].xml', `<?xml version="1.0"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Default Extension="png" ContentType="image/png"/></Types>`)
    zip.file('_rels/.rels', `<?xml version="1.0"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${REL}/officeDocument" Target="word/document.xml"/></Relationships>`)
    zip.file('word/media/image1.png', png)
    zip.file('word/_rels/document.xml.rels', `<?xml version="1.0"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="img" Type="${REL}/image" Target="media/image1.png"/></Relationships>`)
    // a 192 px square-wrapped float on page 1, 96 px down, then a paragraph whose text after a manual break fills page 2's top
    const float = `<w:r><w:drawing><wp:anchor behindDoc="0" relativeHeight="5"><wp:simplePos x="0" y="0"/><wp:positionH relativeFrom="page"><wp:posOffset>1828800</wp:posOffset></wp:positionH><wp:positionV relativeFrom="page"><wp:posOffset>914400</wp:posOffset></wp:positionV><wp:extent cx="1828800" cy="1828800"/><wp:wrapSquare wrapText="bothSides"/><wp:docPr id="1" name="F"/><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:pic><pic:nvPicPr><pic:cNvPr id="1" name="img"/><pic:cNvPicPr/></pic:nvPicPr><pic:blipFill><a:blip r:embed="img"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill><pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="1828800" cy="1828800"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr></pic:pic></a:graphicData></a:graphic></wp:anchor></w:drawing></w:r>`
    zip.file('word/document.xml', `<w:document xmlns:w="${W}" ${NS}><w:body><w:p>${float}${text('anchor')}</w:p><w:p>${text('x')}${PAGE_BREAK}${text('tail '.repeat(60).trim())}</w:p><w:sectPr><w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720"/></w:sectPr></w:body></w:document>`)
    const pages = layoutDocx(await parseDocx(await OfficePackage.load(await zip.generateAsync({ type: 'uint8array' }))), fixed)
    expect(pages).toHaveLength(2)
    expect(pages[0].images).toHaveLength(1)
    expect(pages[1].images).toHaveLength(0)
    expect(pages[1].lines.length).toBeGreaterThan(1)
    for (const line of pages[1].lines) expect(line.contentWidthPx).toBe(624)
  })

  it('drops the spacing before at its top across a continuous section break', async () => {
    // a section's type is on the w:sectPr that ends it: the second section, ending the body, is the continuous one
    const doc = await docx(`<w:p><w:pPr><w:sectPr><w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720"/></w:sectPr></w:pPr>${text('A')}${PAGE_BREAK}</w:p><w:p><w:pPr><w:spacing w:before="720"/></w:pPr>${text('B')}</w:p>`, { lastSectionType: 'continuous' })
    const pages = layoutDocx(doc, fixed)
    expect(pages).toHaveLength(2)
    expect(pages[1].lines[0].yPx).toBe(96)
  })
})

describe('the empty page a manual break leaves at a section end', () => {
  const fixed: MeasureFn = (t, style) => t.length * style.fontSizePt * 0.6 * (96 / 72)

  it('is dropped when the next, continuous section has another page size (it could not continue on it)', async () => {
    const doc = await docx(`<w:p><w:pPr><w:sectPr><w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720"/></w:sectPr></w:pPr>${text('A')}${PAGE_BREAK}</w:p><w:p>${text('B')}</w:p>`, { lastSectionType: 'continuous' })
    doc.sections[1].pageSize = { ...doc.sections[1].pageSize, widthTwips: 15840, heightTwips: 12240 }
    const pages = layoutDocx(doc, fixed)
    expect(pages.map(page => page.lines.filter(line => line.segs.length).map(line => line.segs.map(seg => seg.text).join('')))).toEqual([['A'], ['B']])
  })
})

describe('review fixes', () => {
  it('a list item keeps its marker gutter after a manual break, without repeating the marker', async () => {
    const doc = await docx(`<w:p>${text('Item one')}${PAGE_BREAK}${text('item continued')}</w:p>`)
    const block = doc.sections[0].blocks[0]
    if (block.kind !== 'p') throw new Error('expected a paragraph')
    block.paragraph.listMarker = '1.'
    const pages = layoutDocx(doc, measurer())
    expect(pages).toHaveLength(2)
    const [before, after] = [pages[0].lines[0], pages[1].lines[0]]
    expect(before.marker?.text).toBe('1.')
    expect(after.marker).toBeUndefined()
    expect(after.xPx).toBe(before.xPx)
    expect(after.contentWidthPx).toBe(before.contentWidthPx)
  })

  it('a vertical cell drops the break from the text selection and search read, too', async () => {
    const cell = `<w:tc><w:tcPr><w:tcW w:w="2000" w:type="dxa"/><w:textDirection w:val="tbRl"/></w:tcPr><w:p>${text('AB')}${PAGE_BREAK}${text('CD')}</w:p></w:tc>`
    const doc = await docx(`<w:tbl><w:tblPr><w:tblW w:w="2000" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="2000"/></w:tblGrid><w:tr><w:trPr><w:trHeight w:val="2000"/></w:trPr>${cell}</w:tr></w:tbl><w:p/>`)
    const pages = layoutDocx(doc, measurer())
    const sources = pages.flatMap(page => page.lines.flatMap(line => [line.logical?.source, ...line.segs.map(seg => seg.logical?.source)])).filter(Boolean)
    expect(sources.length).toBeGreaterThan(0)
    for (const source of sources) expect(source!.text).toBe('ABCD')
  })
})
