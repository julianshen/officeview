// @vitest-environment node
import JSZip from 'jszip'
import { createCanvas } from 'canvas'
import { describe, expect, it } from 'vitest'
import { OfficePackage } from '../src/core/zip'
import { createMeasurer, layoutDocx, type LineBox } from '../src/docx/layout'
import { AT_LEAST_EXTRA_ABOVE, AUTO_EXTRA_ABOVE } from '../src/docx/line-metrics'
import { parseDocx } from '../src/docx/parse'
import type { DocxDocument, DocxParagraph, DocxTable } from '../src/docx/types'
import { documentXml, TOP_MARGIN_TWIPS, W_NS } from './fixtures/word-line-metrics/docs'

const TYPES = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Default Extension="png" ContentType="image/png"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>`
const ROOT_RELS = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>`
const DOC_RELS = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rIdImg1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/image1.png"/></Relationships>`
const DRAWING_NS = 'xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"'

const TOP_PX = TOP_MARGIN_TWIPS / 15
const PX = 16 / 2048 // 12 pt in px per font unit of a 2048-upm font
const CALIBRI_12 = { top: 1950 * PX, single: 2500 * PX } // hhea 1950/550/0
const TNR_12 = { top: (1825 + 87) * PX, descent: 443 * PX } // hhea 1825/443/87

const rPr = (font: string, sizePt: number, extra = '') =>
  `<w:rPr><w:rFonts w:ascii="${font}" w:hAnsi="${font}"/><w:sz w:val="${sizePt * 2}"/>${extra}</w:rPr>`
const run = (font: string, sizePt: number, text: string, extra = '') => `<w:r>${rPr(font, sizePt, extra)}<w:t xml:space="preserve">${text}</w:t></w:r>`
const p = (runs: string, spacing = '<w:spacing w:before="0" w:after="0"/>', mark = '') => `<w:p><w:pPr>${spacing}${mark}</w:pPr>${runs}</w:p>`
const words = (n: number) => Array.from({ length: n }, () => 'HHHH').join(' ')
const INLINE_PICTURE = `<w:r><w:drawing><wp:inline><wp:extent cx="914400" cy="609600"/><wp:docPr id="1" name="P"/><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:pic><pic:nvPicPr><pic:cNvPr id="1" name="P"/><pic:cNvPicPr/></pic:nvPicPr><pic:blipFill><a:blip r:embed="rIdImg1"/></pic:blipFill><pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="914400" cy="609600"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr></pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing></w:r>`

async function linesOf(body: string): Promise<LineBox[]> {
  const zip = new JSZip()
  zip.file('[Content_Types].xml', TYPES)
  zip.file('_rels/.rels', ROOT_RELS)
  zip.file('word/_rels/document.xml.rels', DOC_RELS)
  zip.file('word/media/image1.png', createCanvas(4, 4).toBuffer('image/png'))
  const xml = documentXml([{ name: 'test', font: '', sizePt: 12, rule: 'auto', line: 240, body }]).replace(`xmlns:w="${W_NS}"`, `xmlns:w="${W_NS}" ${DRAWING_NS}`)
  zip.file('word/document.xml', xml)
  const doc = await parseDocx(await OfficePackage.load(await zip.generateAsync({ type: 'uint8array' })))
  const measure = createMeasurer(createCanvas(10, 10).getContext('2d') as unknown as CanvasRenderingContext2D)
  return layoutDocx(doc, measure)[0].lines
}

describe('Word line heights from font metrics', () => {
  it('single Calibri line height is 19.531 px and baseline sits gap+ascent below the top', async () => {
    const lines = await linesOf(p(run('Calibri', 12, words(40))))
    expect(lines.length).toBeGreaterThan(2)
    expect(lines[0].yPx).toBeCloseTo(TOP_PX, 6)
    for (const line of lines) {
      expect(line.heightPx).toBeCloseTo(CALIBRI_12.single, 3)
      expect(line.baselinePx! - line.yPx).toBeCloseTo(CALIBRI_12.top, 3)
    }
  })

  it('a 24 pt run on line 3 grows line 3 only', async () => {
    const lines = await linesOf(p(run('Calibri', 12, words(30)) + run('Calibri', 24, ' HHHH') + run('Calibri', 12, ' ' + words(12))))
    const big = lines.findIndex(line => line.segs.some(seg => seg.style.fontSizePt === 24))
    expect(big).toBeGreaterThan(1)
    for (let i = 0; i < big; i++) expect(lines[i].heightPx).toBeCloseTo(CALIBRI_12.single, 3)
    expect(lines[big].heightPx).toBeCloseTo(CALIBRI_12.single * 2, 3)
  })

  it('mixed Times New Roman and Calibri on one line: max(gap+ascent) + max(descent)', async () => {
    const [line] = await linesOf(p(run('Times New Roman', 12, 'HHHH ') + run('Calibri', 10, 'HHHH')))
    const calibri10 = { top: 1950 * PX * 10 / 12, descent: 550 * PX * 10 / 12 }
    expect(line.heightPx).toBeCloseTo(Math.max(TNR_12.top, calibri10.top) + Math.max(TNR_12.descent, calibri10.descent), 3)
    expect(line.baselinePx! - line.yPx).toBeCloseTo(TNR_12.top, 3)
  })

  it('auto 276/360/480 multiply the single height', async () => {
    for (const [line, height] of [[276, 22.461], [360, 29.297], [480, 39.063]] as const) {
      const lines = await linesOf(p(run('Calibri', 12, words(30)), `<w:spacing w:before="0" w:after="0" w:line="${line}" w:lineRule="auto"/>`))
      expect(lines[1].heightPx).toBeCloseTo(height, 2)
      expect(lines[1].baselinePx! - lines[1].yPx).toBeCloseTo(CALIBRI_12.top + (height - CALIBRI_12.single) * AUTO_EXTRA_ABOVE, 2)
    }
  })

  it('atLeast 200 twips below single keeps single; atLeast 480 is 32 px', async () => {
    const low = await linesOf(p(run('Calibri', 12, words(30)), '<w:spacing w:before="0" w:after="0" w:line="200" w:lineRule="atLeast"/>'))
    expect(low[1].heightPx).toBeCloseTo(CALIBRI_12.single, 3)
    expect(low[1].baselinePx! - low[1].yPx).toBeCloseTo(CALIBRI_12.top, 3)
    const high = await linesOf(p(run('Calibri', 12, words(30)), '<w:spacing w:before="0" w:after="0" w:line="480" w:lineRule="atLeast"/>'))
    expect(high[1].heightPx).toBeCloseTo(32, 3)
    expect(high[1].baselinePx! - high[1].yPx).toBeCloseTo(CALIBRI_12.top + (32 - CALIBRI_12.single) * AT_LEAST_EXTRA_ABOVE, 3)
  })

  it("exact 360 is 24 px with today's baseline", async () => {
    const lines = await linesOf(p(run('Calibri', 12, words(30)), '<w:spacing w:before="0" w:after="0" w:line="360" w:lineRule="exact"/>'))
    expect(lines[1].heightPx).toBeCloseTo(24, 6)
    expect(lines[1].baselinePx! - lines[1].yPx).toBeCloseTo(12 * 1.35 * 0.8, 6)
  })

  it('unknown font keeps 1.35 × size', async () => {
    const lines = await linesOf(p(run('NoSuchFont', 12, words(30))))
    expect(lines[1].heightPx).toBeCloseTo(21.6, 6)
    expect(lines[1].baselinePx! - lines[1].yPx).toBeCloseTo(12.96, 6)
  })

  it("empty paragraph takes its mark's font", async () => {
    const lines = await linesOf(p(run('Calibri', 12, 'HHHH')) + p('', undefined, rPr('Calibri', 20)) + p(run('Calibri', 12, 'HHHH')))
    expect(lines.length).toBe(3)
    expect(lines[1].heightPx).toBeCloseTo(2500 * PX * 20 / 12, 3)
    expect(lines[2].yPx - lines[1].yPx).toBeCloseTo(32.552, 3)
  })

  it('superscript beside 12 pt Calibri leaves the line at 19.531 px', async () => {
    const [line] = await linesOf(p(run('Calibri', 12, 'E = mc') + run('Calibri', 12, '2', '<w:vertAlign w:val="superscript"/>')))
    expect(line.heightPx).toBeCloseTo(CALIBRI_12.single, 3)
  })

  it("a picture-only paragraph is the picture's box: the next paragraph starts 64 px lower", async () => {
    const [line] = await linesOf(p(INLINE_PICTURE) + p(run('Calibri', 12, 'HHHH')))
    expect(line.yPx - TOP_PX).toBeCloseTo(64, 6)
  })

  it('a picture beside Calibri text keeps the Calibri descent below it', async () => {
    const [line] = await linesOf(p(run('Calibri', 12, 'HHHH ') + INLINE_PICTURE))
    expect(line.heightPx).toBeCloseTo(64 + 550 * PX, 3)
    expect(line.baselinePx! - line.yPx).toBeCloseTo(64, 3)
  })
})

describe('single-line minimums use the default font', () => {
  const CALIBRI_11 = 2500 / 2048 * 11 * 4 / 3 // 17.904 px
  const p = (text = ''): DocxParagraph => ({ runs: text ? [{ text }] : [], images: [], align: 'left' })
  const model = (blocks: DocxDocument['sections'][0]['blocks']): DocxDocument => ({
    defaultFontFamily: 'Calibri', defaultFontSizePt: 11, styleDefaults: new Map(),
    sections: [{ margins: { topTwips: 1440, bottomTwips: 1440, leftTwips: 1440, rightTwips: 1440, headerTwips: 720, footerTwips: 720, gutterTwips: 0 }, pageSize: { widthTwips: 12240, heightTwips: 15840, orientation: 'portrait' }, paragraphs: [], blocks }],
  })
  const measure = () => createMeasurer(createCanvas(10, 10).getContext('2d') as unknown as CanvasRenderingContext2D)

  it('a table row with one empty Calibri 11 paragraph and no height is one Calibri 11 line tall', () => {
    const table: DocxTable = { gridColsTwips: [3000], cellMargins: { topTwips: 0, bottomTwips: 0, leftTwips: 0, rightTwips: 0 }, rows: [{ cells: [{ gridSpan: 1, paragraphs: [p()] }] }] }
    const [page] = layoutDocx(model([{ kind: 'table', table }]), measure())
    expect(page.tables[0].rows[0].heightPx).toBeCloseTo(CALIBRI_11, 3)
  })

  it('a header cannot squeeze the body below one default line', () => {
    const doc = model([{ kind: 'p', paragraph: p('BODY') }])
    doc.sections[0].headerBlocks = Array.from({ length: 80 }, () => ({ kind: 'p' as const, paragraph: p('HEADER') }))
    const [page] = layoutDocx(doc, measure())
    expect(page.heightPx - page.lines[0].yPx).toBeCloseTo(CALIBRI_11, 3)
  })
})

describe('fonts without metrics keep the original line heights', () => {
  it('an empty paragraph is 0.9 × 1.35 × size', async () => {
    const lines = await linesOf(p(run('NoSuchFont', 12, 'HHHH')) + p('', undefined, rPr('NoSuchFont', 12)) + p(run('NoSuchFont', 12, 'HHHH')))
    expect(lines[1].heightPx).toBeCloseTo(12 * 1.35 * (96 / 72) * 0.9, 6)
  })

  it('auto 276 is the larger of the single line and 0.9 × the multiple', async () => {
    const lines = await linesOf(p(run('NoSuchFont', 12, words(30)), '<w:spacing w:before="0" w:after="0" w:line="276" w:lineRule="auto"/>'))
    expect(lines[1].heightPx).toBeCloseTo(12 * 1.35 * (96 / 72) * 1.15 * 0.9, 6)
    expect(lines[1].baselinePx! - lines[1].yPx).toBeCloseTo(12.96, 6)
  })

  it('a known font beside an unknown one uses the metrics rule', async () => {
    const lines = await linesOf(p(run('Calibri', 12, 'HHHH ') + run('NoSuchFont', 12, 'HHHH'), '<w:spacing w:before="0" w:after="0" w:line="276" w:lineRule="auto"/>'))
    const top = Math.max(1950 * PX, 12.96), descent = Math.max(550 * PX, 8.64)
    expect(lines[0].heightPx).toBeCloseTo((top + descent) * 1.15, 3)
  })
})

describe('fonts without metrics keep the original rule for tabs and atLeast spacing', () => {
  const AT_LEAST_24PT = '<w:spacing w:before="0" w:after="0" w:line="480" w:lineRule="atLeast"/>'

  it('a line holding only a tab is the paragraph share alone', async () => {
    const lines = await linesOf(p(`<w:r>${rPr('NoSuchFont', 12)}<w:tab/></w:r>`) + p(run('NoSuchFont', 12, 'HHHH')))
    expect(lines[1].yPx - lines[0].yPx).toBeCloseTo(12 * 1.35 * (96 / 72) * 0.9, 5)
  })

  it('atLeast lines are 0.9 of the minimum, on the original baseline', async () => {
    const lines = await linesOf(p(run('NoSuchFont', 12, words(60)), AT_LEAST_24PT))
    expect(lines.length).toBeGreaterThan(2)
    expect(lines[2].yPx - lines[1].yPx).toBeCloseTo(32 * 0.9, 5)
    expect(lines[1].baselinePx! - lines[1].yPx).toBeCloseTo(12 * 1.35 * 0.8, 5)
  })

  it('an atLeast paragraph is never shorter than its minimum', async () => {
    const lines = await linesOf(p(run('NoSuchFont', 12, 'HHHH'), AT_LEAST_24PT) + p(run('NoSuchFont', 12, 'HHHH')))
    expect(lines[1].yPx - lines[0].yPx).toBeCloseTo(32, 5)
  })

  it('atLeast in a font with metrics still puts the extra space above the text', async () => {
    const lines = await linesOf(p(run('Calibri', 12, words(60)), AT_LEAST_24PT))
    expect(lines[2].yPx - lines[1].yPx).toBeCloseTo(32, 5)
    expect(lines[1].baselinePx! - lines[1].yPx).toBeCloseTo(CALIBRI_12.top + (32 - CALIBRI_12.single) * AT_LEAST_EXTRA_ABOVE, 5)
  })
})

describe('a blank line made by a line break', () => {
  const br = (font: string, sizePt: number) => `<w:r>${rPr(font, sizePt)}<w:br/></w:r>`

  it("is as tall as the break run's text, not the paragraph mark's", async () => {
    const lines = await linesOf(p(run('Calibri', 24, 'HHHH') + br('Calibri', 24) + br('Calibri', 24) + run('Calibri', 24, 'HHHH')))
    expect(lines.length).toBe(3)
    expect(lines[1].segs.length).toBe(0)
    expect(lines[1].heightPx).toBeCloseTo(CALIBRI_12.single * 2, 3)
    expect(lines[2].yPx - lines[0].yPx).toBeCloseTo(CALIBRI_12.single * 4, 3)
  })

  it("at the paragraph's start is as tall as its own break run's text", async () => {
    const lines = await linesOf(p(br('Calibri', 24) + run('Calibri', 24, 'HHHH')))
    expect(lines[0].segs.length).toBe(0)
    expect(lines[0].heightPx).toBeCloseTo(CALIBRI_12.single * 2, 3)
  })
})

describe('a picture beside a tab in a font without metrics', () => {
  it('keeps the picture inside its line', async () => {
    const lines = await linesOf(p(INLINE_PICTURE + `<w:r>${rPr('NoSuchFont', 12)}<w:tab/></w:r>`) + p(run('NoSuchFont', 12, 'HHHH')))
    expect(lines[1].yPx - lines[0].yPx).toBeGreaterThanOrEqual(64)
  })
})

describe('a paragraph holding only spaces', () => {
  it("is as tall as the spaces' run, not the paragraph mark", async () => {
    const lines = await linesOf(p(run('Calibri', 24, '   ')) + p(run('Calibri', 12, 'HHHH')))
    expect(lines[1].yPx - lines[0].yPx).toBeCloseTo(CALIBRI_12.single * 2, 3)
  })

  it('in a font without metrics keeps the paragraph share', async () => {
    const lines = await linesOf(p(run('NoSuchFont', 24, '   ')) + p(run('NoSuchFont', 12, 'HHHH')))
    expect(lines[1].yPx - lines[0].yPx).toBeCloseTo(24 * 1.35 * (96 / 72) * 0.9, 5)
  })
})
