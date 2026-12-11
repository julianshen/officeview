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

const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'
const REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
const text = (s: string) => `<w:r><w:t xml:space="preserve">${s}</w:t></w:r>`
const PAGE_BREAK = '<w:r><w:br w:type="page"/></w:r>'

async function docx(body: string, parts: { header?: string; styles?: string; settings?: string } = {}) {
  const zip = new JSZip()
  const ct = 'application/vnd.openxmlformats-officedocument.wordprocessingml'
  zip.file('[Content_Types].xml', `<?xml version="1.0" encoding="UTF-8"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="${ct}.document.main+xml"/>${parts.header ? `<Override PartName="/word/header1.xml" ContentType="${ct}.header+xml"/>` : ''}${parts.styles ? `<Override PartName="/word/styles.xml" ContentType="${ct}.styles+xml"/>` : ''}${parts.settings ? `<Override PartName="/word/settings.xml" ContentType="${ct}.settings+xml"/>` : ''}</Types>`)
  zip.file('_rels/.rels', `<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${REL}/officeDocument" Target="word/document.xml"/></Relationships>`)
  zip.file('word/_rels/document.xml.rels', `<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${parts.header ? `<Relationship Id="hdr" Type="${REL}/header" Target="header1.xml"/>` : ''}${parts.styles ? `<Relationship Id="sty" Type="${REL}/styles" Target="styles.xml"/>` : ''}${parts.settings ? `<Relationship Id="set" Type="${REL}/settings" Target="settings.xml"/>` : ''}</Relationships>`)
  if (parts.header) zip.file('word/header1.xml', `<w:hdr xmlns:w="${W}">${parts.header}</w:hdr>`)
  if (parts.styles) zip.file('word/styles.xml', `<w:styles xmlns:w="${W}">${parts.styles}</w:styles>`)
  if (parts.settings) zip.file('word/settings.xml', `<w:settings xmlns:w="${W}">${parts.settings}</w:settings>`)
  const sect = `<w:sectPr>${parts.header ? `<w:headerReference w:type="default" r:id="hdr" xmlns:r="${REL}"/>` : ''}<w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720"/></w:sectPr>`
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

  it('in a Word text box is dropped from the painted text', () => {
    const drawn: string[] = []
    const ctx = createCanvas(200, 100).getContext('2d')
    ctx.fillText = (s: string) => { drawn.push(s) }
    const drawing: DocxDrawing = { kind: 'textbox', paragraphs: [{ runs: [{ text: 'Box1\fBox2' }], images: [], align: 'left' }], fontFamily: 'Calibri', fontSizePt: 12, insets: { left: 0, right: 0, top: 0, bottom: 0 } }
    paintDrawing(drawing, ctx as never, 200, 100)
    expect(drawn.join('')).toContain('Box1')
    expect(drawn.join('')).toContain('Box2')
    expect(drawn.some(s => s.includes('\f'))).toBe(false)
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
