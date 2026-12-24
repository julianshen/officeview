// @vitest-environment node
import { readFileSync } from 'node:fs'
import { describe, expect, it } from 'vitest'
import { createCanvas } from 'canvas'
import JSZip from 'jszip'
import { OfficePackage } from '../src/core/zip'
import { parseDocx } from '../src/docx/parse'
import { createMeasurer, layoutDocx, renderPages } from '../src/docx/layout'
import { runFeatures, shapedFor, withShaper } from '../src/docx/shaped-measure'
import { loadShaper } from '../src/core/shaping'
import { deobfuscateOdttf } from '../src/core/fonts/docx'
import { getPaintables } from '../src/render/paint'
import type { DocxTextRun } from '../src/docx/types'

const W = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"'
const font = (file: string) => new Uint8Array(readFileSync(new URL(`../fontpack/${file}`, import.meta.url)))
const carlito = { fonts: [{ family: 'Carlito', data: font('Carlito-Regular.ttf') }], aliases: { Calibri: 'Carlito' } }

async function docx(body: string, extra: (zip: JSZip) => void = () => {}) {
  const zip = new JSZip()
  zip.file('[Content_Types].xml', '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="xml" ContentType="application/xml"/><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>')
  zip.file('_rels/.rels', '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>')
  zip.file('word/document.xml', `<w:document ${W}><w:body>${body}<w:sectPr><w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440"/></w:sectPr></w:body></w:document>`)
  extra(zip)
  return parseDocx(await OfficePackage.load(await zip.generateAsync({ type: 'uint8array' })))
}
const run = (text: string, rPr = '') => `<w:r><w:rPr><w:rFonts w:ascii="Calibri" w:hAnsi="Calibri"/><w:sz w:val="48"/>${rPr}</w:rPr><w:t xml:space="preserve">${text}</w:t></w:r>`
const measurer = () => createMeasurer(createCanvas(4, 4).getContext('2d') as unknown as CanvasRenderingContext2D)
const firstRun = (doc: Awaited<ReturnType<typeof docx>>): DocxTextRun => {
  return doc.sections[0].paragraphs[0].runs[0]
}

describe('Word text shaped with HarfBuzz', () => {
  it("reads the run's OpenType settings", async () => {
    const plain = firstRun(await docx(`<w:p>${run('AVATAR')}</w:p>`))
    expect(runFeatures(plain, 24)).toBe('kern=0,liga=0,clig=0,hlig=0,dlig=0,calt=0')
    const set = firstRun(await docx(`<w:p>${run('AVATAR', '<w:kern w:val="28"/><w14:ligatures w14:val="standardContextual"/><w14:numForm w14:val="oldStyle"/><w14:numSpacing w14:val="tabular"/><w14:stylisticSets><w14:styleSet w14:id="2"/><w14:styleSet w14:id="5" w14:val="0"/></w14:stylisticSets><w14:cntxtAlts/>')}</w:p>`))
    expect(set.kernFromPt).toBe(14)
    expect(set.ligatures).toEqual({ standard: true, contextual: true, historical: false, discretional: false })
    expect(set.stylisticSets).toEqual([2])
    // Kerning starts at the size w:kern names: 14 pt here.
    expect(runFeatures(set, 24)).toBe('kern=1,liga=1,clig=1,hlig=0,dlig=0,calt=1,onum,tnum,ss02')
    expect(runFeatures(set, 12)).toContain('kern=0')
  })

  it('measures a kerned run narrower than an unkerned one, as Word does', async () => {
    const { shaper } = await loadShaper(carlito)
    const measure = withShaper(measurer(), shaper)
    const widthOf = async (rPr: string) => {
      const pages = layoutDocx(await docx(`<w:p>${run('AVATAR', rPr)}</w:p>`), measure)
      return pages[0].lines[0].segs[0].widthPx
    }
    const unkerned = await widthOf(''), kerned = await widthOf('<w:kern w:val="2"/>')
    // Carlito's unkerned advances for AVATAR total 6827 units of its 2048 per em; 24 pt is 32 px.
    expect(unkerned).toBeCloseTo(6827 / 2048 * 32, 2)
    expect(kerned).toBeLessThan(unkerned - 2)
  })

  it("keeps a run's settings in a table cell with rotated text", async () => {
    const { shaper } = await loadShaper(carlito)
    const measure = withShaper(measurer(), shaper)
    const cell = (direction: string, rPr: string) => `<w:tbl><w:tblPr><w:tblW w:type="dxa" w:w="4000"/></w:tblPr><w:tblGrid><w:gridCol w:w="4000"/></w:tblGrid><w:tr><w:trPr><w:trHeight w:val="6000"/></w:trPr><w:tc><w:tcPr><w:tcW w:w="4000" w:type="dxa"/><w:textDirection w:val="${direction}"/></w:tcPr><w:p>${run('AVATAR', rPr)}</w:p></w:tc></w:tr></w:tbl>`
    for (const direction of ['btLr', 'tbRl', 'lrTbV']) {
      const segOf = async (rPr: string) => {
        const pages = layoutDocx(await docx(cell(direction, rPr)), measure)
        return pages[0].lines.flatMap(line => line.segs).find(seg => seg.text === 'AVATAR')!
      }
      const unkerned = await segOf(''), kerned = await segOf('<w:kern w:val="2"/>')
      expect(kerned.style.features, direction).toContain('kern=1')
      expect(unkerned.widthPx, direction).toBeCloseTo(6827 / 2048 * 32, 2)
      expect(kerned.widthPx, direction).toBeLessThan(unkerned.widthPx - 2)
    }
  })

  it('ignores w14 features when the document turns OpenType features off, but still kerns', async () => {
    const settings = (value: string) => (zip: JSZip) => {
      zip.file('word/_rels/document.xml.rels', '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId9" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/settings" Target="settings.xml"/></Relationships>')
      zip.file('word/settings.xml', `<w:settings ${W}><w:compat><w:compatSetting w:name="enableOpenTypeFeatures" w:uri="http://schemas.microsoft.com/office/word" w:val="${value}"/></w:compat></w:settings>`)
    }
    const body = `<w:p>${run('office 123', '<w:kern w:val="2"/><w14:ligatures w14:val="standard"/><w14:numForm w14:val="oldStyle"/>')}</w:p>`
    const featuresOf = async (value: string) => {
      const doc = await docx(body, settings(value))
      return { doc, features: layoutDocx(doc, measurer())[0].lines[0].segs[0].style.features }
    }
    const off = await featuresOf('0'), on = await featuresOf('1')
    expect(off.doc.openTypeFeatures).toBe(false)
    expect(off.features).toBe('kern=1,liga=0,clig=0,hlig=0,dlig=0,calt=0')
    expect(on.doc.openTypeFeatures).toBeUndefined()
    expect(on.features).toBe('kern=1,liga=1,clig=0,hlig=0,dlig=0,calt=0,onum')
  })

  it('leaves a family with no font to the canvas', async () => {
    const { shaper } = await loadShaper(carlito)
    const base = measurer(), measure = withShaper(base, shaper)
    const style = { fontFamily: 'Arial', fontSizePt: 12, bold: false, italic: false }
    expect(measure('Hello', style)).toBe(base('Hello', style))
    expect(measure.fontBox!(style)).toEqual(base.fontBox!(style))
    // A character the font lacks sends that piece to the canvas too.
    const calibri = { ...style, fontFamily: 'Calibri' }
    expect(measure('漢字', calibri)).toBe(base('漢字', calibri))
    expect(shapedFor(shaper, '漢字', calibri)).toBeUndefined()
    expect(shapedFor(shaper, 'Hello', calibri)).toBeDefined()
  })

  it('draws the page with glyph outlines exactly where it measured them', async () => {
    const doc = await docx(`<w:p>${run('Shaped text')}</w:p>`)
    const { shaper } = await loadShaper(carlito)
    const canvas = createCanvas(816, 1056), ctx = canvas.getContext('2d') as unknown as CanvasRenderingContext2D
    const measure = withShaper(measurer(), shaper)
    const pages = layoutDocx(doc, measure)
    const calls: string[] = []
    const fillText = ctx.fillText.bind(ctx)
    ctx.fillText = (...args: Parameters<typeof fillText>) => { calls.push(args[0]); fillText(...args) }
    ctx.fillStyle = '#fff'; ctx.fillRect(0, 0, 816, 1056)
    renderPages(pages, ctx, [], { shaper })
    // No text went through the canvas: every piece was drawn as outlines.
    expect(calls).toEqual([])
    const line = pages[0].lines[0], data = ctx.getImageData(0, 0, 816, 1056).data
    let left = 816, right = 0
    for (let y = Math.floor(line.yPx); y < line.yPx + line.heightPx; y++) for (let x = 0; x < 816; x++) if (data[(y * 816 + x) * 4] < 128) { left = Math.min(left, x); right = Math.max(right, x) }
    expect(left).toBeGreaterThanOrEqual(Math.floor(line.xPx))
    expect(right).toBeLessThanOrEqual(Math.ceil(line.xPx + line.widthPx))
    expect(right).toBeGreaterThan(line.xPx + line.widthPx - 6)
    // Without the shaper the same pages are drawn by the canvas.
    renderPages(pages, ctx, [])
    expect(calls.join('')).toBe('Shaped text')
  })

  it('shapes with fonts embedded in the document, through getPaintables', async () => {
    const guid = '{12345678-ABCD-EF01-2345-6789ABCDEF01}'
    const body = `<w:p><w:r><w:rPr><w:rFonts w:ascii="Embedded Face" w:hAnsi="Embedded Face"/><w:sz w:val="48"/></w:rPr><w:t>Hello</w:t></w:r></w:p>`
    const doc = await docx(body, zip => {
      zip.file('word/_rels/document.xml.rels', '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId9" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/fontTable" Target="fontTable.xml"/></Relationships>')
      zip.file('word/fontTable.xml', `<w:fonts ${W}><w:font w:name="Embedded Face"><w:embedRegular r:id="rId1" w:fontKey="${guid}"/></w:font></w:fonts>`)
      zip.file('word/_rels/fontTable.xml.rels', '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/font" Target="fonts/font1.odttf"/></Relationships>')
      zip.file('word/fonts/font1.odttf', deobfuscateOdttf(font('Carlito-Regular.ttf'), guid))
    })
    expect(doc.embeddedFonts).toHaveLength(1)
    const registerFont = async () => {}
    const shaped = await getPaintables(doc, { registerFont, shaping: {} })
    const unshaped = await getPaintables(doc, { registerFont })
    const off = await getPaintables(doc, { registerFont, shaping: { embedded: false } })
    try {
      expect(shaped.shapingDiagnostics).toBeUndefined()
      const texts = (pages: typeof shaped) => {
        const canvas = createCanvas(816, 1056), ctx = canvas.getContext('2d') as unknown as CanvasRenderingContext2D
        const calls: string[] = [], fillText = ctx.fillText.bind(ctx)
        ctx.fillText = (...args: Parameters<typeof fillText>) => { calls.push(args[0]); fillText(...args) }
        pages[0].paint(ctx)
        return calls
      }
      expect(texts(shaped)).toEqual([])
      expect(texts(unshaped)).toEqual(['Hello'])
      expect(texts(off)).toEqual(['Hello'])
    } finally { shaped.dispose(); unshaped.dispose(); off.dispose() }
  })

  it('reports a font the shaper refuses and still paints', async () => {
    const doc = await docx(`<w:p>${run('Hello')}</w:p>`)
    const pages = await getPaintables(doc, { shaping: { fonts: [{ family: 'Calibri', data: new Uint8Array([1, 2, 3, 4]) }] } })
    try {
      expect(pages.shapingDiagnostics).toEqual([{ kind: 'shaping-font-refused', family: 'Calibri', message: 'not a TrueType or OpenType font' }])
      expect(pages).toHaveLength(1)
    } finally { pages.dispose() }
  })
})
