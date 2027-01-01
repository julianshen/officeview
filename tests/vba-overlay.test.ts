import { describe, expect, it } from 'vitest'
import JSZip from 'jszip'
import { OfficePackage } from '../src/core/zip'
import { buildXlsx } from '../src/testdata/ooxml-builders'
import { asVariant } from '../src/testdata/macro-fixtures'
import { parseXlsx } from '../src/xlsx/parse'
import { WorkbookSnapshot } from '../src/xlsx/vba/overlay'
import { sheetCellCount, Wire, SORT_UNSAFE, NUMBER_FORMAT, type Value } from '../src/worker/vba/wire'

const book = async (formula = 'Tax(A1,2,"fee, tax")') => asVariant(await buildXlsx([{
  name: 'Data', rows: [{ r: 1, cells: [{ ref: 'A1', v: 5 }, { ref: 'B1', v: 10, formula }] }],
}]), 'xlsm')
const load = async (data: Uint8Array) => parseXlsx(await OfficePackage.load(data))
function reply(result: Value, changes: [number, number, number, Value][], extra = false) {
  const w = new Wire(new Uint8Array(1024))
  w.write(0)
  w.scalar(result)
  w.write(changes.length)
  for (const [s, r, c, v] of changes) { w.write(s); w.write(r); w.write(c); w.scalar(v) }
  if (extra) w.write(1)
  w.finish()
  return new Wire(w.bytes, true)
}
const target = { sheet: 0, row: 0, col: 1 }
describe('local macro view transaction', () => {
  it('resolves direct UDF inputs, projects edits without mutation and resets by dropping the overlay', async () => {
    const doc = await load(await book())
    const snapshot = new WorkbookSnapshot(doc)
    expect(snapshot.formula(target, new Map())).toEqual({ name: 'Tax', args: [5, 2, 'fee, tax'], cell: target })
    const { overlay } = snapshot.accept(reply(null, [[0, 0, 0, 9], [0, 2, 3, '=1+2']]), new Map())
    expect(snapshot.formula(target, overlay)?.args[0]).toBe(9)
    const after = snapshot.accept(reply(18, []), overlay, target)
    const view = snapshot.view(after.overlay)
    expect(view.sheets[0].rows[0].cells.map(c => c.value)).toEqual([9, 18])
    expect(view.sheets[0].rows[1].cells[0]).toMatchObject({ ref: 'D3', value: '=1+2' })
    expect(view.sheets[0].rows[1].cells[0].formula).toBeUndefined()
    expect(snapshot.view(new Map())).toBe(doc)
    expect(doc.sheets[0].rows[0].cells.map(c => c.value)).toEqual([5, 10])
    const w = new Wire(new Uint8Array(1024))
    snapshot.encode(w, after.overlay, 0)
    w.finish()
    expect(new Wire(w.bytes, true).uint()).toBe(1)
  })
  it('keeps text returned by a formula read-only and distinct from text entered by a Sub', async () => {
    const snapshot = new WorkbookSnapshot(await load(await book()))
    const { overlay } = snapshot.accept(reply('7', []), new Map(), target)
    const w = new Wire(new Uint8Array(1024))
    snapshot.encode(w, overlay, 0)
    w.finish()
    const r = new Wire(w.bytes, true)
    r.uint(); r.uint(); r.text()
    const cells = Array.from({ length: sheetCellCount(r.uint()) }, () => [r.uint(), r.uint(), r.uint(), r.value()])
    expect(cells).toContainEqual([1, 2, 1, '7'])
    r.done()
  })
  it('marks a whole-day date and refuses a serial that is not one', async () => {
    const doc = await load(await book())
    const cell = doc.sheets[0].rows[0].cells[0]
    cell.style = { ...cell.style!, numFmtId: 14, formatCode: undefined }
    const w = new Wire(new Uint8Array(1024))
    new WorkbookSnapshot(doc).encode(w, new Map(), 0)
    w.finish()
    const r = new Wire(w.bytes, true)
    expect([r.uint(), r.uint(), r.text(), r.uint()]).toEqual([1, 0, 'Data', 2])
    expect([r.uint(), r.uint(), r.uint(), r.value()]).toEqual([1, 1, 4 | SORT_UNSAFE | NUMBER_FORMAT, 5])
    cell.value = 5.5
    expect(() => new WorkbookSnapshot(doc)).toThrow('MacroProtectionError')
  })
  it('rejects forged coordinates, duplicate patches, formula writes and trailing data atomically', async () => {
    const snapshot = new WorkbookSnapshot(await load(await book()))
    const overlay = new Map()
    for (const patch of [[0, 0, 0, 2], [0, 0, 1, 2], [1, 0, 0, 2], [0, 1048576, 0, 2], [0, 0, 16384, 2]] as [number, number, number, Value][]) {
      expect(() => snapshot.accept(reply(null, [[0, 0, 0, 1], patch]), overlay)).toThrow()
    }
    expect(() => snapshot.accept(reply(null, [[0, 0, 0, 0]], true), overlay)).toThrow()
    expect(() => snapshot.accept(reply(3, [[0, 0, 0, 9]]), overlay, target)).toThrow()
    expect(overlay.size).toBe(0)
  })
  it.each(['Tax(A1)+1', 'Tax(A1,)', 'Tax(A1:B1)', 'Tax(Tax(A1))', 'Tax([Other]Data!A1)', 'SUM(A1)'])('refuses %s as a UDF entry', async formula => {
    const snapshot = new WorkbookSnapshot(await load(await book(formula)))
    expect(snapshot.formula(target, new Map())).toBeUndefined()
  })
  it.each([false, true])('keeps a confirmed UDF result readable and read-only after an absent or error cache (%s)', async error => {
    const doc = await load(await book())
    const original = doc.sheets[0].rows[0].cells[1]
    Object.assign(original, { value: error ? '#VALUE!' : null, valueIsError: error, hasCachedValue: error })
    const snapshot = new WorkbookSnapshot(doc)
    const { overlay } = snapshot.accept(reply(42, []), new Map(), target)
    const w = new Wire(new Uint8Array(1024))
    snapshot.encode(w, overlay, 0)
    w.finish()
    const r = new Wire(w.bytes, true)
    expect([r.uint(), r.uint(), r.text(), r.uint()]).toEqual([1, 0, 'Data', 2])
    expect([r.uint(), r.uint(), r.uint(), r.value()]).toEqual([1, 1, 0, 5])
    expect([r.uint(), r.uint(), r.uint(), r.value()]).toEqual([1, 2, 1, 42])
    r.done()
    expect(() => snapshot.accept(reply(null, [[0, 0, 1, 0]]), overlay)).toThrow('MacroProtectionError')
  })
  it('refuses a pivot relationship even if the definition is missing', async () => {
    const zip = await JSZip.loadAsync(await book())
    zip.file('xl/worksheets/_rels/sheet1.xml.rels', '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
      '<Relationship Id="rIdP" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/pivotTable" Target="../pivotTables/pivotTable1.xml"/></Relationships>')
    const doc = await load(await zip.generateAsync({ type: 'uint8array' }))
    expect(doc.sheets[0].pivotTables).toBeUndefined()
    expect(doc.sheets[0].diagnostics?.some(d => d.feature === 'pivot-location-unreadable')).toBe(true)
    expect(() => new WorkbookSnapshot(doc)).toThrow('MacroProtectionError')
  })
  it('refuses a pivot relationship without an ID even when the relationship map drops it', async () => {
    const zip = await JSZip.loadAsync(await book())
    zip.file('xl/worksheets/_rels/sheet1.xml.rels', '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
      '<Relationship Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/pivotTable" Target="../pivotTables/pivotTable1.xml"/></Relationships>')
    const doc = await load(await zip.generateAsync({ type: 'uint8array' }))
    expect(() => new WorkbookSnapshot(doc)).toThrow('MacroProtectionError')
  })
  it.each(['<row r="9" ht="0.1"/>', '<row r="9" ht="-1"/>', '<col min="2" max="2" width="abc"/>'])('refuses invalid or invisible geometry %s', async element => {
    const zip = await JSZip.loadAsync(await book())
    const path = 'xl/worksheets/sheet1.xml'
    const xml = await zip.file(path)!.async('string')
    zip.file(path, element.startsWith('<row') ? xml.replace('</sheetData>', element + '</sheetData>') :
      xml.replace('<sheetData>', '<cols>' + element + '</cols><sheetData>'))
    const doc = await load(await zip.generateAsync({ type: 'uint8array' }))
    expect(() => new WorkbookSnapshot(doc)).toThrow('MacroProtectionError')
  })
  it('does not infer permission from a detached or protected workbook or hidden sheet', async () => {
    const doc = await load(await book())
    expect(() => new WorkbookSnapshot({ ...doc })).toThrow()
    for (const [path, from, to] of [
      ['xl/worksheets/sheet1.xml', '<sheetData>', '<sheetFormatPr defaultColWidth="0"/><sheetData>'],
      ['xl/worksheets/sheet1.xml', '<sheetData>', '<cols><col min="1" max="2" width="0.01"/></cols><sheetData>'],
      ['xl/worksheets/sheet1.xml', '</worksheet>', '<pivotTableParts count="1"><pivotTablePart id="p"/></pivotTableParts></worksheet>'],
      ['xl/worksheets/sheet1.xml', '</worksheet>', '<sheetProtection sheet="1"/></worksheet>'],
      ['xl/workbook.xml', '<sheet ', '<sheet state="hidden" '],
      ['xl/workbook.xml', '</workbook>', '<workbookProtection lockStructure="1"/></workbook>'],
    ]) {
      const zip = await JSZip.loadAsync(await book())
      const xml = await zip.file(path)!.async('string')
      expect(xml).toContain(from)
      zip.file(path, xml.replace(from, to))
      const blocked = await load(await zip.generateAsync({ type: 'uint8array' }))
      expect(() => new WorkbookSnapshot(blocked)).toThrow('MacroProtectionError')
    }
  })
})
