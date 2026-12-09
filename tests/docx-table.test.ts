import { describe, test, expect } from 'vitest'
import { OfficePackage } from '../src/core/zip'
import { parseDocx, parseTable } from '../src/docx/parse'
import { parseXml } from '../src/core/xml'
import { layoutDocx, renderPages, type MeasureFn } from '../src/docx/layout'
import { buildDocx, type DocxParaSpec, type DocxTableSpec } from '../src/testdata/ooxml-builders'

const measureFixed: MeasureFn = (text, style) =>
  text.length * style.fontSizePt * 0.6 * (96 / 72)

const p = (text: string): DocxParaSpec => ({ runs: [{ text }] })

describe('docx table parse', () => {
  test('a zero preferred cell width falls back when another column declares a positive width', () => {
    const table = parseTable(parseXml('<w:tbl xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:tr><w:tc><w:tcPr><w:tcW w:type="dxa" w:w="0"/></w:tcPr><w:p/></w:tc><w:tc><w:tcPr><w:tcW w:type="dxa" w:w="1440"/></w:tcPr><w:p/></w:tc></w:tr></w:tbl>'))
    expect(table.gridColsTwips).toEqual([2880, 1440])
    expect(table.autoWidth).toBeFalsy()
  })
  test('an explicit table width remains fixed when the column grid is omitted', () => {
    const table = parseTable(parseXml('<w:tbl xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:tblPr><w:tblW w:type="dxa" w:w="2400"/></w:tblPr><w:tr><w:tc><w:p/></w:tc><w:tc><w:p/></w:tc></w:tr></w:tbl>'))
    expect(table.gridColsTwips).toEqual([1200, 1200])
    expect(table.autoWidth).toBeFalsy()
  })
  test('parses grid, spans, merges, shading, borders, margins', async () => {
    const table: DocxTableSpec = {
      gridCols: ['4320', '4320', '3600'],
      fill: 'D9D9D9',
      borders: '<w:top w:val="single"/><w:left w:val="single"/><w:bottom w:val="single"/><w:right w:val="single"/><w:insideH w:val="single"/><w:insideV w:val="single"/>',
      rows: [
        {
          heightTwips: '600',
          cells: [
            { paragraphs: [p('Head 1')], fill: 'FFCC00' },
            { paragraphs: [p('Head 2')], gridSpan: 2, borders: '<w:bottom w:val="thick"/>' },
          ],
        },
        { cells: [{ paragraphs: [p('A')], vMerge: 'restart' }, { paragraphs: [p('B')] }, { paragraphs: [p('C')] }] },
        { cells: [{ vMerge: 'continue' }, { paragraphs: [p('D')] }, { paragraphs: [p('E')] }] },
      ],
    }
    const doc = await parseDocx(await OfficePackage.load(await buildDocx([p('before')], [table], )))
    const section = doc.sections[0]
    expect(section.blocks).toHaveLength(2)
    const [before, tblBlock] = section.blocks
    expect(before.kind).toBe('p')
    expect(tblBlock.kind).toBe('table')
    const table2 = (tblBlock as { kind: 'table'; table: import('../src/docx/types').DocxTable }).table
    expect(table2.gridColsTwips).toEqual([4320, 4320, 3600])
    expect(table2.fill).toBe('D9D9D9')
    expect(table2.borders?.top?.style).toBe('single')
    expect(table2.cellMargins.leftTwips).toBe(108)
    const [row1, row2, row3] = table2.rows
    expect(row1.heightTwips).toBe(600)
    expect(row1.cells[1].gridSpan).toBe(2)
    expect(row1.cells[0].fill).toBe('FFCC00')
    expect(row1.cells[1].borders?.bottom?.style).toBe('thick')
    expect(row2.cells[0].vMerge).toBe('restart')
    expect(row3.cells[0].vMerge).toBe('continue')
    // paragraphs accessor still contains top-level paragraphs
    expect(section.paragraphs.map((x) => x.runs[0].text)).toEqual(['before'])
  })
})

describe('docx table layout', () => {
  test('gridless image-only cells reserve the images intrinsic widths', async () => {
    const doc = await parseDocx(await OfficePackage.load(await buildDocx([], [{
      gridCols: [], rows: [{ cells: [{}, {}] }],
    }])))
    const block = doc.sections[0].blocks[0]
    if (block.kind !== 'table') throw new Error('expected a table')
    const imageWidths = [914400, 1828800]
    block.table.rows[0].cells.forEach((cell, index) => {
      cell.paragraphs[0].images = [{ data: new Uint8Array(), widthEmu: imageWidths[index], heightEmu: 914400 }]
    })
    const cells = layoutDocx(doc, measureFixed)[0].tables[0].rows[0].cells
    const padding = (block.table.cellMargins.leftTwips + block.table.cellMargins.rightTwips) / 15
    expect(cells).toHaveLength(2)
    expect(cells[0].widthPx - padding).toBeGreaterThanOrEqual(96)
    expect(cells[1].widthPx - padding).toBeGreaterThanOrEqual(192)
    expect(cells[1].xPx).toBeCloseTo(cells[0].widthPx)
  })
  test('gridless automatic tables use intrinsic text widths and fit the page', async () => {
    const doc = await parseDocx(await OfficePackage.load(await buildDocx([], [{
      gridCols: [],
      rows: [{ cells: [{ paragraphs: [p('short')] }, { paragraphs: [p('cell')] }] }],
    }])))
    const page = layoutDocx(doc, measureFixed)[0]
    expect(page.tables[0].widthPx).toBeLessThan(160)
    expect(page.lines).toHaveLength(2)
    const block = doc.sections[0].blocks[0]
    if (block.kind !== 'table') throw new Error('expected a table')
    block.table.rows[0].cells[1].paragraphs[0].runs[0].text = 'wide content '.repeat(100)
    const wide = layoutDocx(doc, measureFixed)[0].tables[0]
    expect(wide.rows[0].cells).toHaveLength(2)
    expect(wide.widthPx).toBeCloseTo(page.widthPx - 192)
    expect(wide.rows[0].cells[0].widthPx).toBeGreaterThan(15)
  })
  test('lays cells into boxes; text lines carry absolute positions', async () => {
    const table: DocxTableSpec = {
      gridCols: ['2880', '5760'],
      borders: '<w:top w:val="single"/><w:left w:val="single"/><w:bottom w:val="single"/><w:right w:val="single"/><w:insideH w:val="single"/><w:insideV w:val="single"/>',
      rows: [
        { cells: [{ paragraphs: [p('one')] }, { paragraphs: [p('two')] }] },
        { cells: [{ paragraphs: [p('three')] }, { paragraphs: [p('four')] }] },
      ],
    }
    const doc = await parseDocx(await OfficePackage.load(await buildDocx([p('intro')], [table])))
    const measure = measureFixed
    const pages = layoutDocx(doc, measure)
    const page = pages[0]
    expect(page.tables).toHaveLength(1)
    const box = page.tables[0]
    // table starts at left margin: 1440 twips
    expect(box.xPx).toBeCloseTo(1440 / 15, 0)
    expect(box.rows).toHaveLength(2)
    expect(box.rows[0].cells[0].fill).toBeUndefined()
    expect(box.rows[0].cells[0].borders?.left).toBe('thin')
    expect(box.rows[1].cells[1].borders?.top).toBe('thin')
    // text lines inside cells exist on the page
    const cellTexts = page.lines.flatMap((l) => l.segs.map((s) => s.text)).join('')
    expect(cellTexts).toContain('intro')
    expect(cellTexts).toContain('three')
    // cell line x positions are inside the table
    const tableLine = page.lines.find((l) => l.segs.some((s) => s.text === 'three'))
    expect(tableLine!.xPx).toBeGreaterThanOrEqual(box.xPx)
    expect(tableLine!.xPx).toBeLessThan(box.xPx + box.widthPx)
  })

  test('explicit row height atLeast respected', async () => {
    const table: DocxTableSpec = {
      gridCols: ['8640'],
      rows: [{ heightTwips: '1200', cells: [{ paragraphs: [p('tall')] }] }],
    }
    const doc = await parseDocx(await OfficePackage.load(await buildDocx([], [table])))
    const pages = layoutDocx(doc, measureFixed)
    const box = pages[0].tables[0]
    expect(box.rows[0].heightPx).toBeGreaterThanOrEqual(1200 / 15)
  })
})

describe('docx table render', () => {
  test('paints fills, borders, and cell text onto canvas', async () => {
    const table: DocxTableSpec = {
      gridCols: ['4320', '4320'],
      borders: '<w:top w:val="single"/><w:left w:val="single"/><w:bottom w:val="single"/><w:right w:val="single"/><w:insideH w:val="single"/><w:insideV w:val="single"/>',
      rows: [
        { cells: [{ paragraphs: [{ align: 'center', runs: [{ text: 'HEADER', bold: true }] }], fill: 'FFCC00' }, { paragraphs: [p('plain')] }] },
      ],
    }
    const doc = await parseDocx(await OfficePackage.load(await buildDocx([], [table])))
    const pages = layoutDocx(doc, measureFixed)
    const page = pages[0]

    const { createCanvas } = await import('canvas')
    const canvas = createCanvas(Math.ceil(page.widthPx), Math.ceil(page.heightPx))
    const ctx = canvas.getContext('2d')!
    ctx.fillStyle = '#ffffff'
    ctx.fillRect(0, 0, canvas.width, canvas.height)
    renderPages(pages, ctx as unknown as CanvasRenderingContext2D)

    const box = page.tables[0]
    const c0 = box.rows[0].cells[0]
    // inside the first cell's left padding, beside its text, must be the yellow fill (cell coords are table-relative)
    // docs/superpowers/plans/2026-12-09-docx-line-metrics.md: rows are a Calibri line tall now, so the centre lands on text
    const cx = Math.round(box.xPx + c0.xPx + 3)
    const cy = Math.round(box.yPx + c0.yPx + c0.heightPx / 2)
    const px = ctx.getImageData(cx, cy, 1, 1).data
    expect([px[0], px[1], px[2]]).toEqual([255, 204, 0])
    // border line exists along the table's top edge (1px line straddles two
    // pixel rows antialiased at ~50%, so sample 3 rows, threshold < 200)
    let dark = 0
    const row = ctx.getImageData(Math.round(box.xPx + 5), Math.round(box.yPx) - 1, Math.round(box.widthPx) - 10, 3)
    for (let i = 0; i < row.data.length; i += 4) if (row.data[i] < 200) dark++
    expect(dark).toBeGreaterThan(30)
    // header text ink inside first cell
    const region = ctx.getImageData(Math.round(box.xPx + c0.xPx), Math.round(box.yPx + c0.yPx), Math.round(c0.widthPx), Math.round(c0.heightPx))
    let ink = 0
    for (let i = 0; i < region.data.length; i += 4) if (region.data[i] < 100) ink++
    expect(ink).toBeGreaterThan(50)
  })

  test('vMerge continue cells render no text', async () => {
    const table: DocxTableSpec = {
      gridCols: ['2880', '5760'],
      borders: '<w:insideH w:val="single"/>',
      rows: [
        { cells: [{ paragraphs: [p('merged')], vMerge: 'restart' }, { paragraphs: [p('r1c2')] }] },
        { cells: [{ vMerge: 'continue' }, { paragraphs: [p('r2c2')] }] },
      ],
    }
    const doc = await parseDocx(await OfficePackage.load(await buildDocx([], [table])))
    const pages = layoutDocx(doc, measureFixed)
    const texts = pages[0].lines.flatMap((l) => l.segs.map((s) => s.text)).join('')
    expect(texts).toContain('merged')
    expect(texts).toContain('r1c2')
    expect(texts).toContain('r2c2')
    // no extra text for continue cell
    expect(texts).not.toContain('r2c1')
  })
})

describe('visual review NEW-1: w:tblInd', () => {
  const W = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"'
  const tbl = (ind: string, style = '') =>
    `<w:tbl ${W}><w:tblPr>${style}<w:tblW w:w="2000" w:type="dxa"/>${ind}</w:tblPr><w:tblGrid><w:gridCol w:w="2000"/></w:tblGrid><w:tr><w:tc><w:p/></w:tc></w:tr></w:tbl>`
  test('dxa and untyped indents are twips; nil, auto and pct indent nothing', () => {
    // The cases poi-table-indent.docx exercises.
    const indentOf = (ind: string) => parseTable(parseXml(tbl(ind))).indentTwips ?? 0
    expect(indentOf('<w:tblInd w:w="732" w:type="dxa"/>')).toBe(732)
    expect(indentOf('<w:tblInd w:w="732"/>')).toBe(732)
    expect(indentOf('<w:tblInd w:w="-500" w:type="dxa"/>')).toBe(-500)
    expect(indentOf('<w:tblInd w:w="1234" w:type="nil"/>')).toBe(0)
    expect(indentOf('<w:tblInd w:w="9012" w:type="auto"/>')).toBe(0)
    expect(indentOf('<w:tblInd w:w="5678" w:type="pct"/>')).toBe(0)
    expect(indentOf('')).toBe(0)
  })

  test('an indented table is laid out shifted right of the left margin', async () => {
    const W_DOC = `<w:document ${W}><w:body>${tbl('')}${tbl('<w:tblInd w:w="720" w:type="dxa"/>')}<w:sectPr><w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="1440" w:left="1440" w:right="1440" w:bottom="1440"/></w:sectPr></w:body></w:document>`
    const { default: JSZip } = await import('jszip')
    const { CT_TYPES, ROOT_RELS } = await import('../src/testdata/ooxml-builders')
    const zip = new JSZip()
    zip.file('[Content_Types].xml', CT_TYPES)
    zip.file('_rels/.rels', ROOT_RELS)
    zip.file('word/document.xml', W_DOC)
    const doc = await parseDocx(await OfficePackage.load(await zip.generateAsync({ type: 'uint8array' })))
    const [plain, indented] = layoutDocx(doc, measureFixed)[0].tables
    expect(plain.xPx).toBeCloseTo(96)
    expect(indented.xPx - plain.xPx).toBeCloseTo(48)
  })
})
