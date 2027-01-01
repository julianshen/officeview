import JSZip from 'jszip'
import { expect, it } from 'vitest'
import { OfficePackage } from '../src/core/zip'
import { DEFAULT_NUMBER_FORMAT, ROW_OPERATIONS_DISABLED, sheetCellCount, TABLE_ROWS_ONLY, TABLES, Wire } from '../src/worker/vba/wire'
import { parseXlsx } from '../src/xlsx/parse'
import { WorkbookSnapshot, type Overlay } from '../src/xlsx/vba/overlay'
import { VBA_CASES, buildVbaCase } from './helpers/vba-cases'

const bytes = buildVbaCase(VBA_CASES.find(item => item.id === 'F17-ordinary')!)
const sheet = 'xl/worksheets/sheet1.xml', rels = 'xl/worksheets/_rels/sheet1.xml.rels'
const table = 'xl/tables/table1.xml', types = '[Content_Types].xml'
type Edit = (xml: string) => string
async function open(edits: Record<string, Edit> = {}, source?: JSZip) {
  const zip = source ?? await JSZip.loadAsync(await bytes)
  for (const [path, edit] of Object.entries(edits)) {
    const xml = await zip.file(path)!.async('string')
    const next = edit(xml)
    expect(next).not.toBe(xml)
    if (next) zip.file(path, next)
    else zip.remove(path)
  }
  return new WorkbookSnapshot(await parseXlsx(await OfficePackage.load(await zip.generateAsync({ type: 'uint8array' }))))
}

function wire(fill: (w: Wire) => void) {
  const w = new Wire(new Uint8Array(4096))
  fill(w)
  w.finish()
  return new Wire(w.bytes, true)
}
function encoded(snap: WorkbookSnapshot, overlay: Overlay = new Map()) {
  const r = wire(w => snap.encode(w, overlay, 0))
  expect([r.uint(), r.uint() & ~DEFAULT_NUMBER_FORMAT, r.text()]).toEqual([1, 0, 'Data'])
  const word = r.uint()
  const count = snap.view(overlay).sheets[0].rows.reduce((n, row) => n + row.cells.length, 0)
  expect(sheetCellCount(word)).toBe(count)
  for (let i = 0; i < count; i++) { r.uint(); r.uint(); r.uint(); r.value() }
  const tables = r.remaining ? [r.uint(), r.uint()] : []
  return { flag: word - count, tables }
}

// Reply coordinates are zero-based. Orders covers A1:B4, including the header.
const full = [0, 0, 0, 3, 1]
function reply(rect?: number[], hidden: number[] = [], writes: number[][] = []) {
  return wire(w => {
    w.write(0); w.scalar(null); w.write(writes.length)
    for (const [row, col, value] of writes) { w.write(0); w.write(row); w.write(col); w.scalar(value) }
    if (rect) for (const n of [1, ...rect, hidden.length, ...hidden]) w.write(n)
  })
}
const edit = [1, 0, 42]
function disabled(snap: WorkbookSnapshot, overlay: Overlay = new Map()) {
  expect(encoded(snap, overlay).flag).toBe(ROW_OPERATIONS_DISABLED)
  expect(() => snap.accept(reply(full), overlay)).toThrow('MacroProtectionError')
  expect(() => snap.accept(reply([0, 0, 4, 3, 5]), overlay)).toThrow('MacroProtectionError')
}

it('encodes a single plain table and publishes only a full-table filter, preserving edits on clear', async () => {
  const snap = await open()
  expect(TABLE_ROWS_ONLY).toBe(0x40000000)
  expect(encoded(snap)).toEqual({ flag: TABLE_ROWS_ONLY, tables: [TABLES, 1] })
  const { overlay } = snap.accept(reply(full, [1, 3], [edit]), new Map())
  const view = snap.view(overlay).sheets[0]
  expect(view.rows.filter(r => r.hidden).map(r => r.index)).toEqual([1, 3])
  expect(view.rows[1].cells[0].value).toBe(42)
  expect(() => encoded(snap, overlay)).toThrow('MacroProtectionError')
  expect(() => snap.accept(reply(), overlay)).toThrow('MacroProtectionError')
  const cleared = snap.clearFilter(overlay)
  expect(snap.filter(cleared)).toBeUndefined()
  expect(snap.filter(overlay)?.hidden).toEqual([1, 3])
  expect(snap.view(cleared).sheets[0].rows.some(r => r.hidden)).toBe(false)
  expect(snap.view(cleared).sheets[0].rows[1].cells[0].value).toBe(42)
  expect(encoded(snap, cleared).flag).toBe(TABLE_ROWS_ONLY)
  const second = snap.accept(reply(full), cleared).overlay
  expect(snap.filter(second)?.hidden).toEqual([])
  expect(snap.view(new Map())).toBe(snap.doc)
  expect(snap.doc.sheets[0].rows[1].cells[0].value).toBe(125)
})

it('validates the absolute bounds and hidden row indices of an offset table', async () => {
  const snap = await open({
    [sheet]: s => s.replace('</sheetData>', '<row r="6"><c r="D6" t="s"><v>0</v></c><c r="E6" t="s"><v>1</v></c></row></sheetData>'),
    [table]: s => s.replace(/A1:B4/g, 'D6:E9'),
  })
  const rect = [0, 5, 3, 8, 4]
  const { overlay } = snap.accept(reply(rect, [6, 8]), new Map())
  expect(snap.view(overlay).sheets[0].rows.filter(r => r.hidden).map(r => r.index)).toEqual([6, 8])
  expect(() => snap.accept(reply(rect, [5]), new Map())).toThrow('MacroProtectionError')
  expect(() => snap.accept(reply(full, [1]), new Map())).toThrow('MacroProtectionError')
})

it('rejects other rectangles and malformed hidden rows without publishing staged edits', async () => {
  const snap = await open()
  const prior = snap.accept(reply(undefined, [], [[2, 1, 99]]), new Map()).overlay
  for (const rect of [[0, 0, 0, 3, 0], [0, 1, 0, 3, 1], [0, 0, 0, 2, 1], [0, 0, 1, 3, 2],
    [0, 1, 0, 4, 1], [0, 0, 0, 4, 1], [0, 0, 0, 3, 2], [0, 0, 4, 3, 5], [1, 0, 0, 3, 1]])
    expect(() => snap.accept(reply(rect, [], [edit]), prior)).toThrow('MacroProtectionError')
  for (const hidden of [[0], [4], [1, 1], [3, 2], [1, 2, 3, 4]])
    expect(() => snap.accept(reply(full, hidden, [edit]), prior)).toThrow('MacroProtectionError')
  expect(snap.filter(prior)).toBeUndefined()
  expect([...prior.keys()]).toEqual(['0/2/1'])
  expect(snap.view(prior).sheets[0].rows[1].cells[0].value).toBe(125)
})

it.each([[4, 0], [0, 2]])('refuses filters during and after a table edge edit at %i,%i until reset', async (row, col) => {
  const snap = await open(), empty = new Map()
  const edge = [row, col, 7]
  expect(() => snap.accept(reply(full, [2], [edit, edge]), empty)).toThrow('MacroProtectionError')
  expect(empty.size).toBe(0)
  const { overlay } = snap.accept(reply(undefined, [], [edge]), empty)
  disabled(snap, overlay)
  expect(encoded(snap, overlay).tables).toEqual([])
  for (const col of [0, 1])
    expect(() => snap.accept(reply(undefined, [], [edit, [0, col, 8]]), overlay)).toThrow('MacroProtectionError')
  expect(overlay.size).toBe(1)
  expect(encoded(snap, empty).flag).toBe(TABLE_ROWS_ONLY)
  expect(snap.filter(snap.accept(reply(full, [2]), empty).overlay)?.hidden).toEqual([2])
})

it.each<[string, string, Edit]>([
  ['worksheet filter', sheet, s => s.replace('</sheetData>', '</sheetData><autoFilter ref="D1:F4"/>')],
  ['sort state', sheet, s => s.replace('</sheetData>', '</sheetData><sortState ref="A1:B4"/>')],
  ['conditional formatting', sheet, s => s.replace('</sheetData>', '</sheetData><conditionalFormatting sqref="A1:B4"/>')],
  ['styled row', sheet, s => s.replace('<row r="2"', '<row customFormat="1" r="2"')],
  ['styled column', sheet, s => s.replace('<sheetData>', '<cols><col min="1" max="2" style="1"/></cols><sheetData>')],
  ['frozen pane', sheet, s => s.replace('<sheetData>',
    '<sheetViews><sheetView workbookViewId="0"><pane state="frozen" ySplit="1"/></sheetView></sheetViews><sheetData>')],
  ['formatted default style', 'xl/styles.xml', s => s.replace(/<cellXfs[^>]*>\s*<xf numFmtId="0"/, xf => xf.replace('"0"', '"2"'))],
  ['missing table', table, () => ''],
  ['missing relationship', rels, () => ''],
  ['orphan relationship', sheet, s => s.replace(/<tableParts.*<\/tableParts>/, '')],
  ['extra ambiguous table relationship', rels, s => s.replace(/<Relationship Id="tbl".*?\/>/,
    link => link + link.replace('"tbl"', '"extra"').replace('/table"', '/TABLE"'))],
  ['invalid table', table, s => s.replace('ref=', 'insertRow="1" ref=')],
  ['stale header', table, s => s.replace('Amount', 'Cost')],
  ['missing header', sheet, s => s.replace(/<c r="B1".*?<\/c>/, '')],
  ['formula header', sheet, s => s.replace(/<c r="A1".*?<\/c>/, '<c r="A1" t="str"><f>"Amount"</f><v>Amount</v></c>')],
])('disables all row operations on a sheet with %s', async (_, path, change) => {
  disabled(await open({ [path]: change }))
})

it('keeps a sheet with two admitted tables disabled even when an edge edit withholds just one', async () => {
  const zip = await JSZip.loadAsync(await bytes)
  const second = (await zip.file(table)!.async('string')).replace('id="1"', 'id="2"')
    .replace(/Orders/g, 'Returns').replace(/A1:B4/g, 'G1:H4')
  zip.file('xl/tables/table2.xml', second)
  const snap = await open({
    [sheet]: s => s.replace('</row>', '<c r="G1" t="s"><v>0</v></c><c r="H1" t="s"><v>1</v></c></row>')
      .replace('<tableParts count="1">', '<tableParts count="2">').replace('</tableParts>', '<tablePart r:id="tbl2"/></tableParts>'),
    [rels]: s => s.replace(/<Relationship Id="tbl".*?\/>/, link => link + link.replace('"tbl"', '"tbl2"').replace('table1', 'table2')),
    [types]: s => s.replace(/<Override PartName="\/xl\/tables\/table1.xml".*?\/>/, part => part + part.replace('table1', 'table2')),
  }, zip)
  expect(encoded(snap).tables).toEqual([TABLES, 2])
  disabled(snap)
  const { overlay } = snap.accept(reply(undefined, [], [[4, 6, 5]]), new Map())
  expect(encoded(snap, overlay).tables).toEqual([TABLES, 1])
  disabled(snap, overlay)
})

it('retains ordinary filtering on a plain sheet without tables', async () => {
  const snap = await open({
    [sheet]: s => s.replace(/<tableParts.*<\/tableParts>/, ''),
    [rels]: () => '', [table]: () => '',
    [types]: s => s.replace(/<Override PartName="\/xl\/tables\/table1.xml".*?\/>/, ''),
  })
  expect(encoded(snap)).toEqual({ flag: 0, tables: [] })
  const { overlay } = snap.accept(reply([0, 0, 0, 2, 0], [1]), new Map())
  expect(snap.filter(overlay)?.hidden).toEqual([1])
})
