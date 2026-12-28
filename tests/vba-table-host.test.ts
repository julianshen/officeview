import { expect, it } from 'vitest'
import JSZip from 'jszip'
import { OfficePackage } from '../src/core/zip'
import { parseXlsx } from '../src/xlsx/parse'
import { WorkbookSnapshot, type Overlay } from '../src/xlsx/vba/overlay'
import { sheetCellCount, TABLES, Wire } from '../src/worker/vba/wire'
import { VBA_CASES, buildVbaCase } from './helpers/vba-cases'

const bytes = buildVbaCase(VBA_CASES.find(item => item.id === 'F17-ordinary')!)
const table = 'xl/tables/table1.xml', sheet = 'xl/worksheets/sheet1.xml', rels = 'xl/worksheets/_rels/sheet1.xml.rels'
const book = 'xl/workbook.xml'
async function open(path?: string, replace?: (xml: string) => string) {
  const zip = await JSZip.loadAsync(await bytes)
  if (path && replace) {
    const xml = await zip.file(path)!.async('string')
    const next = replace(xml)
    expect(next).not.toBe(xml)
    zip.file(path, next)
  }
  const doc = await parseXlsx(await OfficePackage.load(await zip.generateAsync({ type: 'uint8array' })))
  return new WorkbookSnapshot(doc)
}
function review(snapshot: WorkbookSnapshot, overlay: Overlay = new Map()) {
  return snapshot.reviewChain({ sheet: 0, row: 1, col: 2 }, overlay,
    [{ index: 0, fn: true, name: 'NetOrders', rangeArgs: [true, false] }])
}
function pack(snapshot: WorkbookSnapshot, overlay: Overlay = new Map()) {
  const w = new Wire(new Uint8Array(65536))
  snapshot.encode(w, overlay, 0)
  w.finish()
  const r = new Wire(w.bytes, true)
  expect([r.uint(), r.uint(), r.text()]).toEqual([1, 0, 'Data'])
  const grid = []
  for (let i = sheetCellCount(r.uint()); i; i--) grid.push([r.uint(), r.uint(), r.uint(), r.value()])
  return { grid, r }
}

it('exposes the data column, protects both headers, and keeps table identity independent of public metadata', async () => {
  const snap = await open()
  snap.doc.tables![0].name = 'Forged'
  snap.doc.tables![0].extent.firstRow = 100
  const copy = new WorkbookSnapshot(snap.doc)
  expect(review(copy)).toMatchObject({ tableInputs: ['Orders[Amount] (A2:A4)'], inputs: ['A2:A4'], addresses: ['C2'] })
  const { grid, r } = pack(copy)
  expect(grid).toContainEqual([1, 1, 1, 'Amount'])
  expect(grid).toContainEqual([1, 2, 1, 'Posted'])
  expect(grid).toContainEqual([2, 1, 0, 125])
  expect([r.uint(), r.uint(), r.uint(), r.text(), r.uint(), r.uint(), r.uint(), r.uint(), r.text(), r.text()])
    .toEqual([TABLES, 1, 0, 'Orders', 1, 1, 4, 2, 'Amount', 'Posted'])
  r.done()
})

it('discards an entire reply when the final write targets a header', async () => {
  const snapshot = await open(), overlay = new Map()
  const w = new Wire(new Uint8Array(1024))
  w.write(1); w.string('discard'); w.write(0); w.scalar(null); w.write(2)
  for (const row of [1, 0]) { w.write(0); w.write(row); w.write(1); w.scalar(77) }
  w.finish()
  expect(() => snapshot.accept(new Wire(w.bytes, true), overlay)).toThrow('MacroProtectionError')
  expect(overlay.size).toBe(0)
  expect(pack(snapshot).grid).toContainEqual([2, 2, 0, -1])
})

it('keeps table access after recalculating a formula directly beside it', async () => {
  const snap = await open()
  const w = new Wire(new Uint8Array(64))
  w.write(1); w.scalar(234); w.finish()
  const { overlay } = review(snap).accept(new Wire(w.bytes, true))
  expect(overlay.get('0/1/2')?.value).toBe(234)
  expect(review(snap, overlay).tableInputs).toEqual(['Orders[Amount] (A2:A4)'])
  expect(pack(snap, overlay).r.uint()).toBe(TABLES)
})

it.each([[4, 0], [0, 2]])('withholds a table after an adjacent edit at %i,%i until reset', async (row, col) => {
  const snap = await open()
  const overlay = new Map([['0/' + row + '/' + col, { sheet: 0, row, col, value: 1 }]])
  expect(() => review(snap, overlay)).toThrow('MacroUnsupportedError (table reference)')
  const { grid, r } = pack(snap, overlay)
  expect(grid).toContainEqual([1, 1, 1, 'Amount'])
  r.done()
  expect(review(snap).inputs).toEqual(['A2:A4'])
})

it.each<[string, string, (xml: string) => string]>([
  ['alias', table, s => s.replace('name="Orders"', 'name="Other"')],
  ['cell reference', table, s => s.replace(/Orders/g, 'A1')],
  ['qualified name', table, s => s.replace('displayName=', 'xmlns:q="urn:x" q:displayName=')],
  ['foreign column', table, s => s.replace('<tableColumn ', '<tableColumn xmlns="urn:foreign" ')],
  ['no header', table, s => s.replace('ref=', 'headerRowCount="0" ref=')],
  ['insert row', table, s => s.replace('ref=', 'insertRow="1" ref=')],
  ['qualified insert row', table, s => s.replace('ref=', 'xmlns:q="urn:x" q:insertRow="0" ref=')],
  ['totals', table, s => s.replace('ref=', 'totalsRowCount="1" ref=')],
  ['empty body', table, s => s.replace(/A1:B4/g, 'A1:B1')],
  ['reversed corners', table, s => s.replace(/A1:B4/g, 'B4:A1')],
  ['width mismatch', table, s => s.replace(/A1:B4/g, 'A1:C4')],
  ['stale title', table, s => s.replace('Amount', 'Cost')],
  ['duplicate ID', table, s => s.replace('id="2"', 'id="1"')],
  ['duplicate title', table, s => s.replace('Amount', 'posted')],
  ['query', table, s => s.replace('name="Orders"', 'connectionId="2" name="Orders"')],
  ['calculated column', table, s => s.replace('name="Posted"/>', 'name="Posted"><calculatedColumnFormula>1</calculatedColumnFormula></tableColumn>')],
  ['filter', table, s => s.replace('<autoFilter ref="A1:B4"/>', '<autoFilter ref="A1:B4"><filterColumn colId="0"/></autoFilter>')],
  ['processing instruction', table, s => s.replace('</tableColumns>', '<?x name="Posted"?></tableColumns>')],
  ['oversize part', table, s => s + ' '.repeat(65536)],
  ['foreign id', sheet, s => s.replace('r:id="tbl"', 'xmlns:x="urn:wrong" x:id="tbl"')],
  ['unqualified id', sheet, s => s.replace('r:id=', 'id=')],
  ['external', rels, s => s.replace('Id="tbl"', 'Id="tbl" TargetMode="External"')],
  ['lookalike relationship', rels, s => s.replace('relationships/table', 'relationships/unknown/table')],
  ['wrong content type', '[Content_Types].xml', s => s.replace('spreadsheetml.table+xml', 'spreadsheetml.sheet+xml')],
  ['shadowing name', book, s => s.replace('</workbook>', '<definedNames><definedName name="ORDERS" hidden="1">0</definedName></definedNames></workbook>')],
])('withholds tables but preserves ordinary cells on %s', async (_, path, replace) => {
  const snap = await open(path, replace)
  expect(() => review(snap)).toThrow('MacroUnsupportedError (table reference)')
  const { grid, r } = pack(snap)
  expect(grid).toContainEqual([2, 1, 0, 125])
  r.done()
})
