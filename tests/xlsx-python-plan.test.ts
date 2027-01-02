import { describe, expect, it } from 'vitest'
import { readFileSync } from 'node:fs'
import { join } from 'node:path'
import JSZip from 'jszip'
import { OfficePackage } from '../src/core/zip'
import { parseXlsx } from '../src/xlsx/parse'
import { PYTHON_CELLS_MAX, PYTHON_NAMESPACE, PYTHON_RELATIONSHIP } from '../src/xlsx/python'
import { pythonPlanInput, pythonRunPlan, type PythonPlan } from '../src/xlsx/pythonPlan'

const MAIN = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'
const REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
const PKG_REL = 'http://schemas.openxmlformats.org/package/2006/relationships'

/** A workbook with the named sheets, each given as its `<row>` markup, and a Python part with the scripts. */
async function open(sheets: Array<[name: string, rows: string]>, scripts: string[] | null, initialization?: string) {
  const zip = new JSZip()
  zip.file('[Content_Types].xml', `<?xml version="1.0"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>${sheets.map((_, i) => `<Override PartName="/xl/worksheets/sheet${i + 1}.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>`).join('')}<Override PartName="/xl/python.xml" ContentType="application/vnd.ms-excel.python+xml"/></Types>`)
  zip.file('_rels/.rels', `<?xml version="1.0"?><Relationships xmlns="${PKG_REL}"><Relationship Id="rId1" Type="${REL}/officeDocument" Target="xl/workbook.xml"/></Relationships>`)
  const escape = (s: string) => s.replace(/&/g, '&amp;').replace(/"/g, '&quot;')
  zip.file('xl/workbook.xml', `<?xml version="1.0"?><workbook xmlns="${MAIN}" xmlns:r="${REL}"><sheets>${sheets.map(([name], i) => `<sheet name="${escape(name)}" sheetId="${i + 1}" r:id="rId${i + 1}"/>`).join('')}</sheets></workbook>`)
  zip.file('xl/_rels/workbook.xml.rels', `<?xml version="1.0"?><Relationships xmlns="${PKG_REL}">${sheets.map((_, i) => `<Relationship Id="rId${i + 1}" Type="${REL}/worksheet" Target="worksheets/sheet${i + 1}.xml"/>`).join('')}<Relationship Id="rIdPy" Type="${PYTHON_RELATIONSHIP}" Target="python.xml"/></Relationships>`)
  sheets.forEach(([, rows], i) => zip.file(`xl/worksheets/sheet${i + 1}.xml`, `<?xml version="1.0"?><worksheet xmlns="${MAIN}"><sheetData>${rows}</sheetData></worksheet>`))
  if (scripts) zip.file('xl/python.xml', `<?xml version="1.0"?><python xmlns="${PYTHON_NAMESPACE}">${initialization === undefined ? '' : `<environmentDefinition id="{0}"><initialization><code>${initialization}</code></initialization></environmentDefinition>`}<pythonScripts>${scripts.map(c => `<pythonScript><code>${c}</code></pythonScript>`).join('')}</pythonScripts></python>`)
  return parseXlsx(await OfficePackage.load(await zip.generateAsync({ type: 'uint8array' })))
}
const py = (ref: string, script: number, args = '', saved?: string, kind = 0) => `<c r="${ref}"${saved?.startsWith('#') ? ' t="e"' : ''}><f>_xlfn._xlws.PY(${script},${kind}${args ? `,${args}` : ''})</f>${saved === undefined ? '' : `<v>${saved}</v>`}</c>`
const planOf = (r: ReturnType<typeof pythonRunPlan>): PythonPlan => { if ('refused' in r) throw new Error(`refused: ${r.refused}`); return r.plan }

describe('pythonRunPlan', () => {
  it('lists the start-up code and every cell in sheet, then row order, with its script and inputs', async () => {
    const doc = await open([
      ['First', `<row r="1"><c r="A1"><v>1</v></c>${py('B1', 1, 'A1', '1')}</row><row r="2">${py('A2', 0, 'A1:A1,Second!B2:A1', '2')}</row>`],
      ['Second', `<row r="1">${py('A1', 1, '', '3', 1)}</row>`],
    ], ['a = xl(%P2%)', 'a'], 'import excel')
    const plan = planOf(pythonRunPlan(doc))
    expect(plan.initialization).toBe('import excel')
    expect(plan.steps).toEqual([
      { id: 0, sheet: 'First', ref: 'B1', code: 'a', returns: 'value', replace: false, inputs: [{ kind: 'range', text: 'A1', sheet: 'First', top: 0, left: 0, bottom: 0, right: 0 }] },
      { id: 1, sheet: 'First', ref: 'A2', code: 'a = xl(%P2%)', returns: 'value', replace: false, inputs: [
        { kind: 'range', text: 'A1:A1', sheet: 'First', top: 0, left: 0, bottom: 0, right: 0 },
        // Corners in any order give the same rectangle.
        { kind: 'range', text: 'Second!B2:A1', sheet: 'Second', top: 0, left: 0, bottom: 1, right: 1 },
      ] },
      { id: 2, sheet: 'Second', ref: 'A1', code: 'a', returns: 'object', replace: false, inputs: [] },
    ])
  })

  it('skips the run when every cell has a saved result, and runs all of them when asked to', async () => {
    const doc = await open([['S', `<row r="1">${py('A1', 0, '', '1')}${py('B1', 0, '', '2')}</row>`]], ['1'])
    expect(planOf(pythonRunPlan(doc)).run).toBe(false)
    const always = planOf(pythonRunPlan(doc, 'always'))
    expect(always.run).toBe(true)
    expect(always.steps.map(s => s.replace)).toEqual([true, true])
  })

  it('replaces only a cell with no saved result, or one Excel never finished', async () => {
    const doc = await open([['S', `<row r="1">${py('A1', 0, '', '1')}${py('B1', 0)}${py('C1', 0, '', '#BUSY!')}${py('D1', 0, '', '#CONNECT!')}${py('E1', 0, '', '#BLOCKED!')}${py('F1', 0, '', '#PYTHON!')}</row>`]], ['1'])
    const plan = planOf(pythonRunPlan(doc))
    expect(plan.run).toBe(true)
    expect(plan.steps.map(s => [s.ref, s.replace])).toEqual([['A1', false], ['B1', true], ['C1', true], ['D1', true], ['E1', true], ['F1', false]])
  })

  it('keeps a reference to a sheet the workbook no longer has as unavailable', async () => {
    const doc = await open([['Shown', `<row r="1">${py('A1', 0, 'Hidden!A1:B2,Shown!A1')}</row>`], ['Hidden', '<row r="1"><c r="A1"><v>7</v></c></row>']], ['xl(%P2%)'])
    // What a content policy does before the plan is built: the hidden sheet is gone from the document.
    const projected = { ...doc, sheets: doc.sheets.filter(s => s.name !== 'Hidden') }
    expect(planOf(pythonRunPlan(projected)).steps[0].inputs).toEqual([
      { kind: 'unavailable', text: 'Hidden!A1:B2', why: 'missing-sheet' },
      { kind: 'range', text: 'Shown!A1', sheet: 'Shown', top: 0, left: 0, bottom: 0, right: 0 },
    ])
  })

  it('has no plan without Python, without readable code, with a missing script, or past the cell limit', async () => {
    expect(pythonRunPlan(await open([['S', '<row r="1"><c r="A1"><v>1</v></c></row>']], ['1']))).toEqual({ refused: 'no-python' })
    expect(pythonRunPlan(await open([['S', `<row r="1">${py('A1', 0)}</row>`]], null))).toEqual({ refused: 'code-unread' })
    expect(pythonRunPlan(await open([['S', `<row r="1">${py('A1', 0)}${py('B1', 3)}</row>`]], ['1']))).toEqual({ refused: 'missing-script' })
    const many = Array.from({ length: PYTHON_CELLS_MAX + 1 }, (_, i) => `<row r="${i + 1}">${py(`A${i + 1}`, 0)}</row>`).join('')
    expect(pythonRunPlan(await open([['S', many]], ['1']))).toEqual({ refused: 'too-many-cells' })
  })

  it('plans the workbook Excel saved: four cells, all with results, so nothing runs', async () => {
    const doc = await parseXlsx(await OfficePackage.load(new Uint8Array(readFileSync(join(__dirname, 'fixtures', 'xlsx-python', 'excel-mac-16.118.xlsx')))))
    const plan = planOf(pythonRunPlan(doc))
    expect(plan.run).toBe(false)
    expect(plan.initialization).toContain('excel.set_xl_array_conversion(excel.convert_to_dataframe)')
    expect(plan.steps.map(s => [s.ref, s.returns, s.inputs.map(i => i.kind === 'range' ? `${i.top},${i.left},${i.bottom},${i.right}` : i.kind)])).toEqual([
      ['D1', 'value', ['0,0,3,1']], ['D3', 'object', ['0,0,3,1']], ['D5', 'object', []], ['D7', 'value', []],
    ])
    expect(plan.steps[0].code).toBe('xl(%P2%, headers=True)["y"].sum()')
    expect(planOf(pythonRunPlan(doc, 'always')).run).toBe(true)
  })
})

describe('pythonPlanInput', () => {
  const sheet = (name: string) => ({ name, rows: [] }) as never
  const sheets = new Map([['data', sheet('Data')], ["it's here", sheet("It's here")]])
  const read = (text: string) => pythonPlanInput(text, 'Data', sheets)

  it('reads cells and rectangles, absolute or not, on the home sheet or a named one', () => {
    expect(read('$B$2')).toEqual({ kind: 'range', text: '$B$2', sheet: 'Data', top: 1, left: 1, bottom: 1, right: 1 })
    expect(read('a1:c3')).toMatchObject({ kind: 'range', sheet: 'Data', top: 0, left: 0, bottom: 2, right: 2 })
    expect(read('DATA!A1')).toMatchObject({ kind: 'range', sheet: 'Data' })
    expect(read("'It''s here'!XFD1048576")).toMatchObject({ kind: 'range', sheet: "It's here", top: 1048575, left: 16383 })
  })

  it('leaves tables, names and connections as names for the host', () => {
    // A cell address past the last column or row is not a cell, so Excel takes it as a name.
    for (const text of ['Sales', 'Table1[#All]', 'Table1[Amount]', '_x.y', 'XFE1', 'A1048577', 'A0']) expect(read(text)).toEqual({ kind: 'name', text })
  })

  it('will not hand over another workbook, a missing sheet, or a form it does not read', () => {
    expect(read('[1]Sheet1!A1')).toMatchObject({ why: 'external' })
    expect(read("'[Book.xlsx]Sheet1'!A1")).toMatchObject({ why: 'external' })
    expect(read('Gone!A1')).toMatchObject({ why: 'missing-sheet' })
    for (const text of ['A:B', '1:3', 'A1#', 'Data!Sales', 'Data!XFE1', "'Data!A1", 'A1:B2:C3', '"text"', '1+1']) expect(read(text)).toMatchObject({ kind: 'unavailable', why: 'unsupported' })
  })
})
