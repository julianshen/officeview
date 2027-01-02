import { describe, expect, it } from 'vitest'
import { readFileSync } from 'node:fs'
import { join } from 'node:path'
import JSZip from 'jszip'
import { OfficePackage } from '../src/core/zip'
import { parseXlsx } from '../src/xlsx/parse'
import { computeMetrics, renderSheet } from '../src/xlsx/render'
import { createObjectWorkbookSource } from '../src/xlsx/view/source'
import { evaluateWorkbookFormulas } from '../src/xlsx/formula/workbook'
import { parsePythonFormula, PYTHON_CELL_PICTURES_MAX, PYTHON_CELLS_MAX, PYTHON_NAMESPACE, PYTHON_RELATIONSHIP } from '../src/xlsx/python'

const MAIN = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'
const REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
const PKG_REL = 'http://schemas.openxmlformats.org/package/2006/relationships'

interface Build { sheets: string[]; python?: string | null; pythonTarget?: string; external?: boolean }
async function build({ sheets, python, pythonTarget = 'python.xml', external }: Build): Promise<Uint8Array> {
  const zip = new JSZip()
  const overrides = sheets.map((_, i) => `<Override PartName="/xl/worksheets/sheet${i + 1}.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>`).join('')
  zip.file('[Content_Types].xml', `<?xml version="1.0"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>${overrides}<Override PartName="/xl/python.xml" ContentType="application/vnd.ms-excel.python+xml"/></Types>`)
  zip.file('_rels/.rels', `<?xml version="1.0"?><Relationships xmlns="${PKG_REL}"><Relationship Id="rId1" Type="${REL}/officeDocument" Target="xl/workbook.xml"/></Relationships>`)
  zip.file('xl/workbook.xml', `<?xml version="1.0"?><workbook xmlns="${MAIN}" xmlns:r="${REL}"><sheets>${sheets.map((_, i) => `<sheet name="S${i + 1}" sheetId="${i + 1}" r:id="rId${i + 1}"/>`).join('')}</sheets></workbook>`)
  const pythonRel = python === undefined ? '' : `<Relationship Id="rIdPy" Type="${PYTHON_RELATIONSHIP}" Target="${pythonTarget}"${external ? ' TargetMode="External"' : ''}/>`
  zip.file('xl/_rels/workbook.xml.rels', `<?xml version="1.0"?><Relationships xmlns="${PKG_REL}">${sheets.map((_, i) => `<Relationship Id="rId${i + 1}" Type="${REL}/worksheet" Target="worksheets/sheet${i + 1}.xml"/>`).join('')}${pythonRel}</Relationships>`)
  sheets.forEach((rows, i) => zip.file(`xl/worksheets/sheet${i + 1}.xml`, `<?xml version="1.0"?><worksheet xmlns="${MAIN}"><sheetData>${rows}</sheetData></worksheet>`))
  if (python) zip.file('xl/python.xml', python)
  return zip.generateAsync({ type: 'uint8array' })
}
const open = async (spec: Build) => parseXlsx(await OfficePackage.load(await build(spec)))
const part = (inner: string, ns = PYTHON_NAMESPACE) => `<?xml version="1.0"?><python xmlns="${ns}">${inner}</python>`
const scripts = (...code: string[]) => `<pythonScripts>${code.map(c => `<pythonScript><code>${c}</code></pythonScript>`).join('')}</pythonScripts>`

const ROW = '<row r="1"><c r="A1"><v>1</v></c><c r="B1"><v>2</v></c><c r="C1"><f>_xlfn._xlws.PY(0,0,A1:B1)</f><v>3</v></c><c r="D1"><f>_xlfn._xlws.PY(1,1)</f></c></row>'

describe('parsePythonFormula', () => {
  it('reads the script index, the return type and the references', () => {
    expect(parsePythonFormula('_xlfn._xlws.PY(0,0,A1:B1)')).toEqual({ script: 0, returns: 'value', args: ['A1:B1'] })
    expect(parsePythonFormula('_xlfn._xlws.PY(12, 1)')).toEqual({ script: 12, returns: 'object', args: [] })
    expect(parsePythonFormula('=_xlfn._xlws.PY(3,1,\'Q1, 2027\'!A1:B2,Orders[[#All],[Net, total]],SUM(A1,B1))')).toEqual({ script: 3, returns: 'object', args: ["'Q1, 2027'!A1:B2", 'Orders[[#All],[Net, total]]', 'SUM(A1,B1)'] })
  })
  it('refuses anything that is not one well-formed PY call', () => {
    for (const formula of ['SUM(A1)', 'PY(0,0)', 'py (2,0)', '_xlfn.PY(0,0)', ...['PY(0)', 'PY(0,2)', 'PY(x,0)', 'PY(0,0', 'PY(0,0)+1', "PY(0,0,'open", 'PY(-1,0)'].map(f => `_xlfn._xlws.${f}`), 'COPY(0,0)']) expect(parsePythonFormula(formula), formula).toBeUndefined()
  })
})

describe('doc.python', () => {
  it('is absent on a workbook without Python', async () => {
    expect((await open({ sheets: ['<row r="1"><c r="A1"><f>SUM(1,2)</f><v>3</v></c></row>'] })).python).toBeUndefined()
  })

  it('reports the part, its scripts and each cell, and keeps the saved result', async () => {
    const doc = await open({ sheets: [ROW], python: part(`<environmentDefinition id="{11111111-2222-3333-4444-555555555555}"><initialization userModified="1"><code>import numpy as np</code></initialization></environmentDefinition>${scripts('df = xl(%P2%)\ndf.sum().sum()', 'total = 1 &lt; 2\n  total')}`) })
    expect(doc.python).toEqual({
      part: 'xl/python.xml', bytes: expect.any(Number), environmentId: '{11111111-2222-3333-4444-555555555555}',
      initialization: { code: 'import numpy as np', userModified: true },
      scripts: ['df = xl(%P2%)\ndf.sum().sum()', 'total = 1 < 2\n  total'],
      cells: [
        { sheet: 'S1', ref: 'C1', script: 0, returns: 'value', args: ['A1:B1'], hasSavedResult: true },
        { sheet: 'S1', ref: 'D1', script: 1, returns: 'object', args: [], hasSavedResult: false },
      ],
      cellCount: 2,
    })
    expect(doc.python!.bytes).toBeGreaterThan(0)
    expect(doc.sheets[0].rows[0].cells[2].value).toBe(3)
    // A Python cell with no saved result stays empty: the formula engine's #NAME? is not shown for it.
    // The empty text is the cell's cache from then on, so a recalculation keeps it. A formula that reads the cell sees a text, not a blank.
    expect(doc.sheets[0].rows[0].cells[3]).toMatchObject({ value: '', hasCachedValue: true, valueIsError: false })
  })

  it('lists cells in calculation order: sheets in tab order, then row by row', async () => {
    const cell = (ref: string, i: number) => `<c r="${ref}"><f>_xlfn._xlws.PY(${i},0)</f><v>0</v></c>`
    const doc = await open({ sheets: [`<row r="1">${cell('A1', 0)}${cell('C1', 1)}</row><row r="2">${cell('B2', 2)}</row>`, `<row r="1">${cell('A1', 3)}</row>`], python: part(scripts('a', 'b', 'c', 'd')) })
    expect(doc.python!.cells.map(c => `${c.sheet}!${c.ref}:${c.script}`)).toEqual(['S1!A1:0', 'S1!C1:1', 'S1!B2:2', 'S2!A1:3'])
  })

  it('marks a cell whose script the part does not hold', async () => {
    const doc = await open({ sheets: [ROW], python: part(scripts('1')) })
    expect(doc.python!.cells.map(c => c.missingScript)).toEqual([undefined, true])
  })

  it('reports Python cells whose part is missing, external or not a Python part, without code', async () => {
    const none = await open({ sheets: [ROW] })
    expect(none.python).toMatchObject({ part: '', unread: 'missing', scripts: [], cellCount: 2 })
    const gone = await open({ sheets: [ROW], python: null })
    expect(gone.python).toMatchObject({ part: 'xl/python.xml', unread: 'missing', scripts: [] })
    const external = await open({ sheets: [ROW], python: part(scripts('1')), pythonTarget: 'https://example.com/python.xml', external: true })
    expect(external.python).toMatchObject({ part: '', unread: 'missing', scripts: [] })
    const foreign = await open({ sheets: [ROW], python: part(scripts('1'), 'urn:not-python') })
    expect(foreign.python).toMatchObject({ unread: 'invalid', scripts: [] })
    expect(foreign.python!.cells.some(c => c.missingScript)).toBe(false)
  })

  it('reports a Python part that no cell uses', async () => {
    const doc = await open({ sheets: ['<row r="1"><c r="A1"><v>1</v></c></row>'], python: part(scripts('1')) })
    expect(doc.python).toMatchObject({ scripts: ['1'], cells: [], cellCount: 0 })
  })

  it('caps the listed cells and still counts them all', async () => {
    const n = PYTHON_CELLS_MAX + 3
    let rows = ''
    for (let r = 1; r <= n; r++) rows += `<row r="${r}"><c r="A${r}"><f>_xlfn._xlws.PY(0,0)</f><v>1</v></c></row>`
    const doc = await open({ sheets: [rows], python: part(scripts('1')) })
    expect(doc.python!.cells).toHaveLength(PYTHON_CELLS_MAX)
    expect(doc.python!.cellCount).toBe(n)
  })
})

describe('a workbook saved by Excel (Excel for Mac 16.118, 2027-01-01)', () => {
  // tests/fixtures/xlsx-python/excel-mac-16.118.xlsx: D1 a value, D3 a DataFrame object, D5 a plot object, D7 a plot as a value.
  const load = async () => parseXlsx(await OfficePackage.load(new Uint8Array(readFileSync(join(__dirname, 'fixtures', 'xlsx-python', 'excel-mac-16.118.xlsx')))))

  it('reads the start-up code, the four scripts and the four cells', async () => {
    const { python } = await load()
    expect(python).toMatchObject({ part: 'xl/python.xml', environmentId: '{882DD1B0-6546-4DFA-8A08-902A380B44EA}', cellCount: 4 })
    expect(python!.unread).toBeUndefined()
    expect(python!.initialization!.userModified).toBe(false)
    expect(python!.initialization!.code).toContain('import pandas as pd\n')
    expect(python!.initialization!.code).toContain('excel.set_xl_array_conversion(excel.convert_to_dataframe)')
    expect(python!.scripts).toEqual([
      'xl(%P2%, headers=True)["y"].sum()',
      'df = xl(%P2%, headers=True)\ndf',
      'import matplotlib.pyplot as plt\nplt.plot(df["x"], df["y"])\nplt.show()',
      'plt.plot(df["x"], df["y"] * 2)\nplt.show()',
    ])
    expect(python!.cells).toEqual([
      { sheet: expect.any(String), ref: 'D1', script: 0, returns: 'value', args: ['A1:B4'], hasSavedResult: true },
      { sheet: expect.any(String), ref: 'D3', script: 1, returns: 'object', args: ['A1:B4'], hasSavedResult: true, result: expect.anything() },
      { sheet: expect.any(String), ref: 'D5', script: 2, returns: 'object', args: [], hasSavedResult: true, result: expect.anything() },
      { sheet: expect.any(String), ref: 'D7', script: 3, returns: 'value', args: [], hasSavedResult: true, result: expect.anything() },
    ])
  })

  it('reads the DataFrame card, the plot object and the picture in a cell from the saved rich values', async () => {
    const doc = await load()
    const [, frame, plot, picture] = doc.python!.cells
    expect(frame.result).toEqual({
      kind: 'object', display: 'DataFrame', type: "<class 'pandas.core.frame.DataFrame'>", typeName: 'DataFrame', text: expect.stringContaining('x   y'),
      preview: { rows: 4, cols: 3, values: ['', 'x', 'y', 0, 1, 10, 1, 2, 20, 2, 3, 40] },
    })
    expect(plot.result).toMatchObject({ kind: 'object', display: 'Image', typeName: 'PngImageFile', image: { part: 'xl/media/image1.png' } })
    expect(picture.result).toMatchObject({ kind: 'image', image: { part: 'xl/media/image2.png' } })
    // The cells show what Excel shows, not the fallback #VALUE! the file carries.
    const cell = (ref: string) => doc.sheets[0].rows.flatMap(r => r.cells).find(c => c.ref === ref)!
    expect(cell('D3')).toMatchObject({ value: 'DataFrame', valueIsError: false })
    expect(cell('D5')).toMatchObject({ value: 'Image', valueIsError: false })
    expect(cell('D7')).toMatchObject({ value: '', valueIsError: false })
  })

  it('keeps the fallback value when a rich value part is missing', async () => {
    const zip = await JSZip.loadAsync(readFileSync(join(__dirname, 'fixtures', 'xlsx-python', 'excel-mac-16.118.xlsx')))
    zip.remove('xl/richData/rdrichvaluestructure.xml')
    const doc = await parseXlsx(await OfficePackage.load(await zip.generateAsync({ type: 'uint8array' })))
    expect(doc.python!.cells.some(c => c.result)).toBe(false)
    expect(doc.sheets[0].rows.flatMap(r => r.cells).find(c => c.ref === 'D3')).toMatchObject({ value: '#VALUE!', valueIsError: true })
  })

  it('keeps the saved value of a value cell', async () => {
    const doc = await load()
    const d1 = doc.sheets[0].rows.flatMap(r => r.cells).find(c => c.ref === 'D1')!
    expect(d1.value).toBe(70)
  })
})

const FIXTURE = join(__dirname, 'fixtures', 'xlsx-python', 'excel-mac-16.118.xlsx')
const variant = async (edit: (zip: JSZip) => Promise<void>) => {
  const zip = await JSZip.loadAsync(readFileSync(FIXTURE))
  await edit(zip)
  return parseXlsx(await OfficePackage.load(await zip.generateAsync({ type: 'uint8array', compression: 'DEFLATE' })))
}

describe('hostile workbooks', () => {
  const RD = 'http://schemas.microsoft.com/office/spreadsheetml/2017/richdata'
  it('a rich value whose many keys all name itself is resolved in bounded time, and the loop ends at undefined', async () => {
    const K = 200
    const started = performance.now()
    const doc = await variant(async zip => {
      zip.file('xl/richData/rdrichvaluestructure.xml', `<rvStructures xmlns="${RD}"><s t="_x">${Array.from({ length: K }, (_, i) => `<k n="k${i}" t="r"/>`).join('')}</s></rvStructures>`)
      zip.file('xl/richData/rdrichvalue.xml', `<rvData xmlns="${RD}"><rv s="0">${'<v>0</v>'.repeat(K)}</rv></rvData>`)
      zip.file('xl/metadata.xml', (await zip.file('xl/metadata.xml')!.async('string')).replace(/<xlrd:rvb i="\d+"\/>/g, '<xlrd:rvb i="0"/>'))
    })
    expect(performance.now() - started).toBeLessThan(5000)
    expect(doc.python!.cellCount).toBe(4)
  })
  it('a value with far more entries than its structure has keys is refused once, however often it is named', async () => {
    const K = 4000, M = 100000
    const started = performance.now()
    await variant(async zip => {
      zip.file('xl/richData/rdrichvaluestructure.xml', `<rvStructures xmlns="${RD}"><s t="_x">${Array.from({ length: K }, (_, i) => `<k n="k${i}" t="r"/>`).join('')}</s><s t="_y"><k n="a" t="s"/></s></rvStructures>`)
      zip.file('xl/richData/rdrichvalue.xml', `<rvData xmlns="${RD}"><rv s="0">${'<v>1</v>'.repeat(K)}</rv><rv s="1">${'<v>x</v>'.repeat(M)}</rv></rvData>`)
      zip.file('xl/metadata.xml', (await zip.file('xl/metadata.xml')!.async('string')).replace(/<xlrd:rvb i="\d+"\/>/g, '<xlrd:rvb i="0"/>'))
    })
    expect(performance.now() - started).toBeLessThan(8000)
  }, 30000)
  it('in-cell pictures are capped per workbook, and a cell past the cap keeps its saved fallback', async () => {
    const N = PYTHON_CELL_PICTURES_MAX + 5
    const started = performance.now()
    const doc = await variant(async zip => {
      const vm = /<c r="D7"[^>]*vm="(\d+)"/.exec(await zip.file('xl/worksheets/sheet1.xml')!.async('string'))![1]
      const cells = Array.from({ length: N }, (_, i) => `<row r="${i + 1}"><c r="A${i + 1}" t="e" vm="${vm}"><f>_xlfn._xlws.PY(3,0)</f><v>#VALUE!</v></c></row>`)
      zip.file('xl/worksheets/sheet1.xml', `<worksheet xmlns="${MAIN}"><sheetData>${cells.join('')}</sheetData></worksheet>`)
      zip.remove('xl/calcChain.xml')
    })
    expect(performance.now() - started).toBeLessThan(8000)
    expect((doc.sheets[0]!.drawings ?? []).filter(d => d.source.element === 'pythonCellPicture')).toHaveLength(PYTHON_CELL_PICTURES_MAX)
    const cells = doc.sheets[0]!.rows.flatMap(r => r.cells)
    expect(cells[0]).toMatchObject({ value: '', valueIsError: false })
    expect(cells.at(-1)).toMatchObject({ value: '#VALUE!' })
  }, 30000)
  it('a key named __proto__ stays an ordinary key and changes no prototype', async () => {
    const doc = await variant(async zip => {
      const structures = await zip.file('xl/richData/rdrichvaluestructure.xml')!.async('string')
      expect(structures).toContain('<k n="preview" t="r"/>')
      zip.file('xl/richData/rdrichvaluestructure.xml', structures.replace('<k n="preview" t="r"/>', '<k n="__proto__" t="r"/>'))
    })
    expect(({} as { type?: unknown }).type).toBeUndefined()
    expect(doc.python!.cells.find(c => c.ref === 'D3')!.result).toMatchObject({ kind: 'object', typeName: 'DataFrame' })
  })
  it('a function that is only named PY is not Python: no report, and its cell keeps the engine\'s answer', async () => {
    const doc = await open({ sheets: ['<row r="1"><c r="A1"><f>PY(1,1)</f></c><c r="B1"><f>py (2,0)</f></c></row>'] })
    expect(doc.python).toBeUndefined()
    expect(doc.sheets[0].rows[0].cells[0].value).toBe('#NAME?')
  })
  it('a picture part that several cells show is loaded once and drawn in each of them', async () => {
    const doc = await variant(async zip => {
      // Every rich value record of the workbook now names the in-cell picture (D7's), so D3, D5 and D7 all show it.
      const metadata = await zip.file('xl/metadata.xml')!.async('string')
      const last = [...metadata.matchAll(/<xlrd:rvb i="(\d+)"\/>/g)].at(-1)![1]
      zip.file('xl/metadata.xml', metadata.replace(/<xlrd:rvb i="\d+"\/>/g, `<xlrd:rvb i="${last}"/>`))
    })
    const pictures = (doc.sheets[0]!.drawings ?? []).filter(d => d.source.element === 'pythonCellPicture')
    expect(pictures.map(p => p.source.treePath).sort()).toEqual(['python/D3', 'python/D5', 'python/D7'])
    expect(new Set(pictures.map(p => p.image!.data)).size).toBe(1)
  })
  it('a Python cell past the list limit still shows its saved object', async () => {
    const extra = PYTHON_CELLS_MAX + 2
    const doc = await variant(async zip => {
      const sheet = await zip.file('xl/worksheets/sheet1.xml')!.async('string')
      const filler = Array.from({ length: extra }, (_, i) => `<row r="${100 + i}"><c r="A${100 + i}"><f>_xlfn._xlws.PY(0,0)</f><v>1</v></c></row>`).join('')
      const last = `<row r="${100 + extra}"><c r="A${100 + extra}" t="e" vm="1"><f>_xlfn._xlws.PY(1,1)</f><v>#VALUE!</v></c></row>`
      expect(sheet).toContain('</sheetData>')
      zip.file('xl/worksheets/sheet1.xml', sheet.replace('</sheetData>', `${filler}${last}</sheetData>`).replace(/<dimension[^>]*\/>/, ''))
      zip.remove('xl/calcChain.xml')
    })
    expect(doc.python!.cells).toHaveLength(PYTHON_CELLS_MAX)
    const cell = doc.sheets[0]!.rows.flatMap(r => r.cells).find(c => c.ref === `A${100 + extra}`)!
    expect(cell).toMatchObject({ valueIsError: false })
    expect(cell.value).not.toBe('#VALUE!')
  })
})

describe('a later recalculation', () => {
  it('does not write #NAME? over a Python cell: an unsaved one, an object, or a picture', async () => {
    const synthetic = await open({ sheets: [ROW], python: part(scripts('1', '2')) })
    evaluateWorkbookFormulas(synthetic)
    expect(synthetic.sheets[0].rows[0].cells[3]).toMatchObject({ value: '', valueIsError: false })
    expect(synthetic.sheets[0].rows[0].cells[2].value).toBe(3)
    const doc = await parseXlsx(await OfficePackage.load(new Uint8Array(readFileSync(join(__dirname, 'fixtures', 'xlsx-python', 'excel-mac-16.118.xlsx')))))
    evaluateWorkbookFormulas(doc)
    const cell = (ref: string) => doc.sheets[0]!.rows.flatMap(r => r.cells).find(c => c.ref === ref)!
    expect(cell('D1').value).toBe(70)
    expect(cell('D3')).toMatchObject({ value: 'DataFrame', valueIsError: false })
    expect(cell('D7')).toMatchObject({ value: '', valueIsError: false })
  })
})

describe('a picture saved inside a cell', () => {
  it('is placed as a picture drawing, fitted inside its cell with the picture\'s own proportions', async () => {
    const doc = await parseXlsx(await OfficePackage.load(new Uint8Array(readFileSync(join(__dirname, 'fixtures', 'xlsx-python', 'excel-mac-16.118.xlsx')))))
    const sheet = doc.sheets[0]!
    const pictures = (sheet.drawings ?? []).filter(d => d.source.element === 'pythonCellPicture')
    expect(pictures).toHaveLength(1)
    const picture = pictures[0]!
    expect(picture.source).toMatchObject({ partPath: 'xl/media/image2.png', treePath: 'python/D7', representation: 'native' })
    expect(picture.image?.mime).toBe('image/png')
    // Recorded as anchored to its cell, which is what the viewer's sort and filter guards read.
    expect(sheet.drawingAnchors!.records).toContainEqual({ id: 'python/D7', kind: 'twoCell', from: { col: 3, row: 6, colOffEmu: 0, rowOffEmu: 0 }, to: { col: 4, row: 7, colOffEmu: 0, rowOffEmu: 0 } })
    // Indexed with the workbook's other pictures, which is what gets it decoded and painted.
    expect(picture.imageIndex).toBeDefined()
    expect(doc.images?.[picture.imageIndex!]?.partPath).toBe('xl/media/image2.png')
    // D7: default column width and row height, so the box is known. The picture keeps its shape and stays inside.
    const EMU = 9525, x = picture.xEmu / EMU, y = picture.yEmu / EMU, w = picture.widthEmu / EMU, h = picture.heightEmu / EMU
    const bytes = picture.image!.data!, view = new DataView(bytes.buffer, bytes.byteOffset)
    expect(w / h).toBeCloseTo(view.getUint32(16) / view.getUint32(20), 2)
    const row = sheet.rows.find(r => r.index === 6)
    const rowHeight = row?.heightPt !== undefined ? Math.round(row.heightPt * 96 / 72) : 20
    expect(y).toBeGreaterThanOrEqual(6 * 20 - 0.01)
    expect(h).toBeLessThanOrEqual(rowHeight + 0.01)
    expect(x).toBeGreaterThan(0)
    expect(w).toBeGreaterThan(0)
  })
  it('a picture object in a cell (a card, not a picture) adds no drawing', async () => {
    const doc = await parseXlsx(await OfficePackage.load(new Uint8Array(readFileSync(join(__dirname, 'fixtures', 'xlsx-python', 'excel-mac-16.118.xlsx')))))
    expect((doc.sheets[0]!.drawings ?? []).filter(d => d.source.treePath === 'python/D5')).toHaveLength(0)
  })
  it('agrees with row 7 in both the page renderer and interactive geometry when sheetFormatPr sets defaultRowHeight="30"', async () => {
    const doc = await variant(async zip => {
      const xml = await zip.file('xl/worksheets/sheet1.xml')!.async('string')
      expect(xml).toContain('defaultRowHeight="15"')
      const edited = xml
        .replace('defaultRowHeight="15"', 'defaultRowHeight="30"')
        .replace(/(<row\b[^>]*?)\s+ht="[^"]*"/g, '$1')
      expect(edited).toContain('defaultRowHeight="30"')
      expect(edited).not.toMatch(/<row\b[^>]*\bht=/)
      zip.file('xl/worksheets/sheet1.xml', edited)
    })
    const sheet = doc.sheets[0]!
    expect(sheet.defaultRowHeightPt).toBe(30)
    expect(sheet.rows.every(r => r.heightPt === undefined)).toBe(true)

    const picture = (sheet.drawings ?? []).find(d => d.source.element === 'pythonCellPicture' && d.source.treePath === 'python/D7')!
    expect(picture).toBeDefined()
    const EMU = 9525
    const picY = picture.yEmu / EMU
    const picH = picture.heightEmu / EMU

    // Page renderer (src/xlsx/render.ts): metrics and actual painted gridline/image coordinates.
    const metrics = computeMetrics(sheet)
    const pageRowY = metrics.rowHeightsPx.slice(0, 6).reduce((a, b) => a + b, 0)
    const pageRowH = metrics.rowHeightsPx[6]!
    const stack: Array<{ tx: number; ty: number }> = []
    let tx = 0, ty = 0
    let curX = 0, curY = 0
    const horizontalLines: number[] = []
    const drawnImages: Array<{ y: number; h: number }> = []
    const ctx = {
      canvas: { ownerDocument: { createElement: () => ({ width: 0, height: 0, getContext: () => ({ font: '', measureText: (t: string) => ({ width: t.length * 7 }) }) }) } },
      fillStyle: '', strokeStyle: '', lineWidth: 1, font: '', globalAlpha: 1, textBaseline: 'alphabetic',
      save() { stack.push({ tx, ty }) },
      restore() { const s = stack.pop(); if (s) { tx = s.tx; ty = s.ty } },
      translate(dx: number, dy: number) { tx += dx; ty += dy },
      scale() {},
      rotate() {},
      beginPath() {},
      rect() {},
      clip() {},
      fillRect() {},
      fillText() {},
      setLineDash() {},
      measureText: (t: string) => ({ width: t.length * 7 }),
      getTransform: () => ({ a: 1, b: 0, c: 0, d: 1, e: tx, f: ty }),
      moveTo(x: number, y: number) { curX = x + tx; curY = y + ty },
      lineTo(x: number, y: number) {
        const ny = y + ty
        if (Math.abs(ny - curY) < 1e-6 && Math.abs((x + tx) - curX) > 1e-6) horizontalLines.push(ny)
      },
      stroke() {},
      drawImage(_img: unknown, _x: number, y: number, _w: number, h: number) { drawnImages.push({ y: ty + y, h }) },
    } as unknown as CanvasRenderingContext2D
    const images = (doc.images ?? []).map(() => ({ width: 640, height: 480 } as unknown as CanvasImageSource))
    renderSheet(sheet, ctx, metrics, undefined, { images })

    // Interactive geometry (src/xlsx/view/source.ts).
    const source = createObjectWorkbookSource(doc, 'default-row-height-30')
    try {
      const geometry = source.geometry(source.sheets[0]!.sheetId)
      const interactiveRowY = geometry.rows.start(6)
      const interactiveRowH = geometry.rows.size(6)

      // Both renderers paint row 7 at y = 120, height = 20 (defaultRowPt = 30 is carried for CF icons only).
      expect(geometry.defaultRowPt).toBe(30)
      expect(pageRowY).toBe(120)
      expect(pageRowH).toBe(20)
      expect(interactiveRowY).toBe(pageRowY)
      expect(interactiveRowH).toBe(pageRowH)
      expect(horizontalLines).toContain(pageRowY + 0.5)
      expect(horizontalLines).toContain(pageRowY + pageRowH + 0.5)

      // The in-cell picture is placed and painted inside row 7 (1 px inset from each edge, vertically centred).
      expect(picY).toBeGreaterThanOrEqual(pageRowY + 1 - 0.01)
      expect(picY + picH).toBeLessThanOrEqual(pageRowY + pageRowH - 1 + 0.01)
      expect(picY).toBeGreaterThanOrEqual(interactiveRowY + 1 - 0.01)
      expect(picY + picH).toBeLessThanOrEqual(interactiveRowY + interactiveRowH - 1 + 0.01)
      expect(picY + picH / 2).toBeCloseTo(pageRowY + pageRowH / 2, 2)
      expect(picH).toBeGreaterThan(0)
      expect(picH).toBeLessThanOrEqual(pageRowH - 2 + 0.01)

      expect(drawnImages).toHaveLength(1)
      expect(drawnImages[0]!.y).toBeCloseTo(picY, 4)
      expect(drawnImages[0]!.h).toBeCloseTo(picH, 4)
    } finally {
      await source.release()
    }
  })
})

describe('saved pictures', () => {
  it('loads a plot\'s bytes as PNG, and refuses bytes that are not a picture', async () => {
    const path = join(__dirname, 'fixtures', 'xlsx-python', 'excel-mac-16.118.xlsx')
    const doc = await parseXlsx(await OfficePackage.load(new Uint8Array(readFileSync(path))))
    const plot = doc.python!.cells[2].result!
    expect(plot.image).toMatchObject({ mime: 'image/png' })
    expect(plot.image!.data!.length).toBeGreaterThan(1000)
    const zip = await JSZip.loadAsync(readFileSync(path))
    zip.file('xl/media/image1.png', '<svg xmlns="http://www.w3.org/2000/svg"><script>alert(1)</script></svg>')
    const forged = await parseXlsx(await OfficePackage.load(await zip.generateAsync({ type: 'uint8array' })))
    expect(forged.python!.cells[2].result!.image).toEqual({ part: 'xl/media/image1.png' })
  })
})
