import { describe, expect, it } from 'vitest'
import JSZip from 'jszip'
import { OfficePackage } from '../src/core/zip'
import { parseXlsx, type ParseXlsxOptions } from '../src/xlsx/parse'
import { PYTHON_NAMESPACE, PYTHON_RELATIONSHIP } from '../src/xlsx/python'
import { placePythonResult } from '../src/xlsx/pythonPlace'

const MAIN = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'
const REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
const PKG_REL = 'http://schemas.openxmlformats.org/package/2006/relationships'

/** A one-sheet workbook from its `<row>` markup, with a Python part of `scripts` one-line scripts. */
async function open(rows: string, scripts = 2, options?: ParseXlsxOptions, merges = '') {
  const zip = new JSZip()
  zip.file('[Content_Types].xml', `<?xml version="1.0"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/><Override PartName="/xl/python.xml" ContentType="application/vnd.ms-excel.python+xml"/></Types>`)
  zip.file('_rels/.rels', `<?xml version="1.0"?><Relationships xmlns="${PKG_REL}"><Relationship Id="rId1" Type="${REL}/officeDocument" Target="xl/workbook.xml"/></Relationships>`)
  zip.file('xl/workbook.xml', `<?xml version="1.0"?><workbook xmlns="${MAIN}" xmlns:r="${REL}"><sheets><sheet name="S" sheetId="1" r:id="rId1"/></sheets></workbook>`)
  zip.file('xl/_rels/workbook.xml.rels', `<?xml version="1.0"?><Relationships xmlns="${PKG_REL}"><Relationship Id="rId1" Type="${REL}/worksheet" Target="worksheets/sheet1.xml"/><Relationship Id="rId9" Type="${PYTHON_RELATIONSHIP}" Target="python.xml"/></Relationships>`)
  zip.file('xl/worksheets/sheet1.xml', `<?xml version="1.0"?><worksheet xmlns="${MAIN}"><sheetData>${rows}</sheetData>${merges}</worksheet>`)
  zip.file('xl/python.xml', `<?xml version="1.0"?><python xmlns="${PYTHON_NAMESPACE}"><pythonScripts>${'<pythonScript><code>1</code></pythonScript>'.repeat(scripts)}</pythonScripts></python>`)
  return parseXlsx(await OfficePackage.load(await zip.generateAsync({ type: 'uint8array' })), options)
}
const values = (doc: Awaited<ReturnType<typeof open>>) => Object.fromEntries(doc.sheets[0].rows.flatMap(row => row.cells.filter(cell => cell.value !== null).map(cell => [cell.ref, cell.valueIsError ? `error ${cell.value}` : cell.value])))
const PY = '<c r="A1"><f>_xlfn._xlws.PY(0,0)</f><v>5</v></c>'

describe('placePythonResult', () => {
  it('a fresh value replaces the saved one, and the formulas that read it are recalculated', async () => {
    const doc = await open(`<row r="1">${PY}<c r="B1"><f>A1*2</f><v>10</v></c><c r="C1"><f>B1+1</f><v>11</v></c><c r="D1"><v>3</v></c></row>`)
    const out = placePythonResult(doc, 0, 'A1', { type: 'scalar', value: 7 })
    expect(out).toMatchObject({ placed: true, recomputed: 2 })
    expect(values(doc)).toEqual({ A1: 7, B1: 14, C1: 15, D1: 3 })
  })

  it('a grid spills down and to the right, and a formula over those cells sees it', async () => {
    const doc = await open(`<row r="1">${PY}<c r="D1"><f>SUM(A1:B3)</f><v>5</v></c></row>`)
    const out = placePythonResult(doc, 0, 'A1', { type: 'grid', rows: 3, cols: 2, values: [[1, 2], [3, 4], [5, 'six']] })
    expect(out.placed).toBe(true)
    expect(out.blocked).toBeUndefined()
    expect(out.reshaped).toContain(0)
    expect(values(doc)).toEqual({ A1: 1, B1: 2, A2: 3, B2: 4, A3: 5, B3: 'six', D1: 15 })
    const anchor = doc.sheets[0].rows[0].cells[0]
    expect(anchor.arrayRef).toBe('A1:B3')
    expect(anchor.formula).toBeDefined()
    // The rows are still in order, and so are the cells of each.
    expect(doc.sheets[0].rows.map(row => row.index)).toEqual([0, 1, 2])
    expect(doc.sheets[0].rows[0].cells.map(cell => cell.ref)).toEqual(['A1', 'B1', 'D1'])
  })

  it('a grid with something in its way shows #SPILL! and writes nothing beside the cell', async () => {
    const doc = await open(`<row r="1">${PY}</row><row r="2"><c r="B2" t="str"><v>mine</v></c></row>`)
    const out = placePythonResult(doc, 0, 'A1', { type: 'grid', rows: 2, cols: 2, values: [[1, 2], [3, 4]] })
    expect(out).toMatchObject({ placed: true, blocked: true })
    expect(values(doc)).toEqual({ A1: 'error #SPILL!', B2: 'mine' })
  })

  it('a merged area in the way blocks a spill too, and so does the edge of the sheet', async () => {
    const merged = await open(`<row r="1">${PY}</row>`, 2, undefined, '<mergeCells count="1"><mergeCell ref="B2:C3"/></mergeCells>')
    expect(placePythonResult(merged, 0, 'A1', { type: 'grid', rows: 2, cols: 2, values: [[1, 2], [3, 4]] }).blocked).toBe(true)
    const edge = await open(`<row r="1048576"><c r="A1048576"><f>_xlfn._xlws.PY(0,0)</f><v>5</v></c></row>`)
    expect(placePythonResult(edge, 0, 'A1048576', { type: 'grid', rows: 2, cols: 1, values: [[1], [2]] }).blocked).toBe(true)
    expect(values(edge)).toEqual({ A1048576: 'error #SPILL!' })
  })

  it("a smaller fresh result clears what is left of the cell's saved spill", async () => {
    const doc = await open(`<row r="1"><c r="A1" cm="1"><f t="array" ref="A1:B2">_xlfn._xlws.PY(0,0)</f><v>1</v></c><c r="B1"><v>2</v></c><c r="D1"><f>SUM(A1:B2)</f><v>10</v></c></row><row r="2"><c r="A2"><v>3</v></c><c r="B2"><v>4</v></c></row>`)
    expect(values(doc)).toMatchObject({ A1: 1, B1: 2, A2: 3, B2: 4 })
    placePythonResult(doc, 0, 'A1', { type: 'grid', rows: 1, cols: 2, values: [[8, 9]] })
    expect(values(doc)).toEqual({ A1: 8, B1: 9, D1: 17 })
    // And a single value clears the rest.
    placePythonResult(doc, 0, 'A1', { type: 'scalar', value: 'done' })
    expect(values(doc)).toEqual({ A1: 'done', D1: 0 })
    expect(doc.sheets[0].rows[0].cells[0].arrayRef).toBeUndefined()
  })

  it("a fresh spill may reuse the cells of the cell's own saved spill", async () => {
    const doc = await open(`<row r="1"><c r="A1"><f t="array" ref="A1:A2">_xlfn._xlws.PY(0,0)</f><v>1</v></c></row><row r="2"><c r="A2"><v>2</v></c></row>`)
    const out = placePythonResult(doc, 0, 'A1', { type: 'grid', rows: 3, cols: 1, values: [[7], [8], [9]] })
    expect(out.blocked).toBeUndefined()
    expect(values(doc)).toEqual({ A1: 7, A2: 8, A3: 9 })
  })

  it('a tall spill is placed in time that grows with its size, between rows that are there and after them', async () => {
    // Rows 1, 3 and 50,000 exist; the spill makes every row between and beyond them.
    const doc = await open(`<row r="1">${PY}</row><row r="3"><c r="C3"><v>1</v></c></row><row r="50000"><c r="C50000"><v>2</v></c></row>`)
    const size = 120_000, values = Array.from({ length: size }, (_, i) => [i])
    const started = performance.now()
    const out = placePythonResult(doc, 0, 'A1', { type: 'grid', rows: size, cols: 1, values })
    const took = performance.now() - started
    expect(out.blocked).toBeUndefined()
    const rows = doc.sheets[0].rows
    expect(rows.length).toBe(size)
    expect(rows.every((line, i) => line.index === i)).toBe(true)
    expect(rows[49_999].cells.map(cell => [cell.ref, cell.value])).toEqual([['A50000', 49_999], ['C50000', 2]])
    expect(rows[size - 1].cells[0]).toMatchObject({ ref: `A${size}`, value: size - 1 })
    // Row by row searching took several seconds at this size; one pass takes a fraction of one.
    expect(took).toBeLessThan(2500)
  })

  it('a wide spill over rows that already have cells is placed in time that grows with its size, cells in order', async () => {
    // Every row of the spill already has a cell in column H and one far to the right.
    const height = 30, width = 12_000
    const rows = Array.from({ length: height }, (_, r) => `<row r="${r + 1}">${r === 0 ? PY : ''}<c r="H${r + 1}" s="0"/><c r="XFD${r + 1}"><v>9</v></c></row>`).join('')
    const doc = await open(rows)
    const values = Array.from({ length: height }, (_, r) => Array.from({ length: width }, (_, c) => r * width + c))
    const started = performance.now()
    const out = placePythonResult(doc, 0, 'A1', { type: 'grid', rows: height, cols: width, values })
    const took = performance.now() - started
    expect(out.blocked).toBeUndefined()
    for (const line of doc.sheets[0].rows) {
      expect(line.cells.length).toBe(width + 1)
      expect(line.cells.every((cell, i) => i === 0 || line.cells[i - 1].col < cell.col)).toBe(true)
    }
    expect(doc.sheets[0].rows[2].cells[7]).toMatchObject({ ref: 'H3', value: 2 * width + 7 })
    expect(doc.sheets[0].rows[29].cells[width]).toMatchObject({ ref: 'XFD30', value: 9 })
    // Cell by cell searching took tens of seconds at this size.
    expect(took).toBeLessThan(5000)
  }, 60_000)

  it('a sheet whose rows are out of order still gets each spill row once', async () => {
    const doc = await open(`<row r="3"><c r="C3"><v>1</v></c></row><row r="1">${PY}</row>`)
    placePythonResult(doc, 0, 'A1', { type: 'grid', rows: 4, cols: 1, values: [[1], [2], [3], [4]] })
    expect(values(doc)).toEqual({ A1: 1, A2: 2, A3: 3, C3: 1, A4: 4 })
    expect(doc.sheets[0].rows.map(line => line.index).sort()).toEqual([0, 1, 2, 3])
  })

  it('a picture the file saved for the cell goes when a fresh value takes its place; other pictures stay', async () => {
    const doc = await open(`<row r="1">${PY}<c r="B1"><f>_xlfn._xlws.PY(1,0)</f><v>2</v></c></row>`)
    const sheet = doc.sheets[0]
    const picture = (ref: string) => ({ source: { partPath: 'xl/media/image1.png', treePath: `python/${ref}`, element: 'pythonCellPicture', representation: 'native' } }) as never
    const record = (ref: string) => ({ id: `python/${ref}`, kind: 'twoCell', from: { col: 0, row: 0, colOffEmu: 0, rowOffEmu: 0 }, to: { col: 1, row: 1, colOffEmu: 0, rowOffEmu: 0 } }) as never
    sheet.drawings = [picture('A1'), picture('B1')]
    sheet.drawingAnchors = { records: [record('A1'), record('B1')], unresolved: 0 }
    placePythonResult(doc, 0, 'A1', { type: 'error', error: '#PYTHON!' })
    expect(sheet.drawings.map(drawing => drawing.source?.treePath)).toEqual(['python/B1'])
    expect(sheet.drawingAnchors.records.map(entry => entry.id)).toEqual(['python/B1'])
  })

  it('an error and an error inside a grid are errors in the cells, not text', async () => {
    const doc = await open(`<row r="1">${PY}<c r="D1"><f>ISERROR(A1)</f><v>0</v></c></row>`)
    placePythonResult(doc, 0, 'A1', { type: 'error', error: '#CALC!' })
    expect(values(doc)).toEqual({ A1: 'error #CALC!', D1: true })
    // The formula engine does not know Python's own error values yet (a saved `#PYTHON!` reads the same way): the
    // cell shows the error, and a formula that tests it sees text.
    placePythonResult(doc, 0, 'A1', { type: 'error', error: '#PYTHON!' })
    expect(values(doc)).toEqual({ A1: 'error #PYTHON!', D1: false })
    placePythonResult(doc, 0, 'A1', { type: 'grid', rows: 1, cols: 2, values: [[1, { error: '#N/A' }]] })
    expect(values(doc)).toEqual({ A1: 1, B1: 'error #N/A', D1: false })
  })

  it('only a Python cell that is there is changed', async () => {
    const doc = await open(`<row r="1">${PY}<c r="B1"><v>3</v></c><c r="C1"><f>B1+2</f><v>5</v></c></row>`)
    for (const ref of ['B1', 'C1', 'C9', 'nonsense']) expect(placePythonResult(doc, 0, ref, { type: 'scalar', value: 1 }).placed).toBe(false)
    expect(placePythonResult(doc, 4, 'A1', { type: 'scalar', value: 1 }).placed).toBe(false)
    expect(values(doc)).toEqual({ A1: 5, B1: 3, C1: 5 })
  })

  it('a workbook read for its saved values only is never given a fresh result', async () => {
    const doc = await open(`<row r="1">${PY}</row>`, 2, { valuePolicy: 'cached' })
    expect(() => placePythonResult(doc, 0, 'A1', { type: 'scalar', value: 1 })).toThrow()
    expect(values(doc)).toEqual({ A1: 5 })
  })
})
