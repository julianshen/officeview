import { expect, it } from 'vitest'
import JSZip from 'jszip'
import { OfficePackage } from '../src/core/zip'
import { sheetCellCount, Wire, type Value } from '../src/worker/vba/wire'
import { parseXlsx } from '../src/xlsx/parse'
import { WorkbookSnapshot } from '../src/xlsx/vba/overlay'
import { calculatedOrders, product } from './helpers/vba-calculated'

const bytes = calculatedOrders()
const table = 'xl/tables/table1.xml', sheet = 'xl/worksheets/sheet1.xml'
async function open(rewrite?: (xml: string, path: string) => string) {
  const zip = await JSZip.loadAsync(await bytes)
  let changed = false
  if (rewrite) {
    for (const path of [table, sheet]) {
      const xml = await zip.file(path)!.async('string')
      const next = rewrite(xml, path)
      if (xml !== next) { changed = true; zip.file(path, next) }
    }
    expect(changed).toBe(true)
  }
  return new WorkbookSnapshot(await parseXlsx(await OfficePackage.load(await zip.generateAsync({ type: 'uint8array' }))))
}
function wire(fill: (w: Wire) => void) {
  const w = new Wire(new Uint8Array(4096))
  fill(w)
  w.finish()
  return new Wire(w.bytes, true)
}
function filter(snapshot: WorkbookSnapshot, value: Value = 12.5, hidden = [2]) {
  return snapshot.accept(wire(w => {
    w.write(0); w.scalar(null); w.write(1)
    w.write(0); w.write(1); w.write(1); w.scalar(value)
    for (const n of [1,0,0,0,4,3,hidden.length,...hidden]) w.write(n)
  }), new Map()).overlay
}
const reply = (...values: Value[]) => wire(w => { w.write(values.length); for (const v of values) w.scalar(v) })
it('plans visible products once, ignores caches, rolls back and clears to the edited price', async () => {
  const snapshot = await open(), overlay = filter(snapshot)
  const plan = snapshot.reviewBatch(1, 'A1:C1', overlay)
  expect(plan.tableInputs).toEqual(["Orders[Total] ('Data'!D2:D5)"])
  expect(plan.calculations).toEqual(['Orders[Total] = [@Price] * [@Quantity]'])
  expect(plan.edited).toEqual(["'Data'!B2"])
  expect(plan.addresses).toEqual(["'Data'!D2", "'Data'!D4", "'Data'!D5", "'Dashboard'!A1", "'Dashboard'!B1", "'Dashboard'!C1"])
  expect(() => plan.accept(reply(25,-6,0,19,3,null))).toThrow()
  expect(overlay.size).toBe(1)
  const next = plan.accept(reply(25,-6,0,19,3,38)).overlay
  expect(next.has('0/2/3')).toBe(false)
  expect(snapshot.reviewBatch(1, 'A1:C1', next).addresses).toEqual(plan.addresses)
  expect(snapshot.clearFilter(next)).toEqual(overlay)
  expect(overlay.get('0/1/1')?.value).toBe(12.5)
})
it('withholds calculated caches from the procedure and protects every formula', async () => {
  const snapshot = await open()
  const r = wire(w => snapshot.encode(w, new Map(), 0))
  expect([r.uint(), r.uint(), r.text()]).toEqual([2, 0, 'Data'])
  const grid = []
  for (let i = sheetCellCount(r.uint()); i; i--) grid.push([r.uint(), r.uint(), r.uint(), r.value()])
  for (let row = 2; row <= 5; row++) expect(grid).toContainEqual([row,4,2,null])
  expect(() => snapshot.accept(wire(w => {
    w.write(0); w.scalar(null); w.write(1)
    w.write(0); w.write(1); w.write(3); w.scalar(42)
  }), new Map())).toThrow('MacroProtectionError')
})
it('never reads hidden prices or schedules a wholly hidden calculation', async () => {
  const snapshot = await open(), overlay = filter(snapshot, 'bad', [1,2,3,4])
  const plan = snapshot.reviewBatch(1,'A1:C1',overlay)
  expect(plan.calculations).toEqual([])
  expect(plan.addresses).toHaveLength(3)
})
it.each(['bad', null, true])('rejects a visible nonnumeric price %s', async value => {
  const snapshot = await open()
  expect(() => snapshot.reviewBatch(1,'A1:C1',filter(snapshot, value))).toThrow('MacroUnsupportedError')
})
it.each(['[@Price]*[@Quantity]', 'Orders[@Price] * Orders[@Quantity]', '[@Price]\t*\t[@Quantity]'])('recognizes %s only within its table', async expr => {
  const snapshot = await open(xml => xml.split(product).join(expr))
  expect(snapshot.reviewBatch(1,'A1:C1',filter(snapshot)).addresses).toHaveLength(6)
})
it.each([
  'Other[@Price]*[@Quantity]', '[@Price]*[@Missing]', '[@Price]*[@Total]', 'B2*C2',
  '[@Price]*[@Quantity]+A1', '[@Price]*RAND()', 'SUM(Orders[Price])', 'Orders[Price]*Orders[Quantity]',
])('withholds invalid definition %s', async expr => {
  const snapshot = await open(xml => xml.split(product).join(expr))
  expect(() => filter(snapshot)).toThrow('MacroProtectionError')
})
it.each([
  [table, product, '[@Price]*[@Price]'],
  [table, '<calculatedColumnFormula>', '<calculatedColumnFormula array="1">'],
  [table, '<calculatedColumnFormula>', '<calculatedColumnFormula xmlns="urn:other">'],
  [table, product, product + '</calculatedColumnFormula><calculatedColumnFormula>' + product],
  [sheet, '<f>' + product + '</f><v>-12', '<v>-12'],
  [sheet, '<f>' + product + '</f><v>-12', '<f>1/0</f><v>-12'],
  [sheet, '<f>', '<f>1</f><f>'],
  [sheet, '<f>', '<f xmlns="urn:other">'],
])('withholds an ambiguous or inconsistent table in %s at %s', async (file, from, to) => {
  const snapshot = await open((xml, path) => path === file ? xml.replace(from, to) : xml)
  expect(() => filter(snapshot)).toThrow('MacroProtectionError')
})

it('can recalculate on Data and only while the verified filter is active', async () => {
  const snapshot = await open((xml, path) => path === sheet
    ? xml.replace('</row>', '<c r="F1"><f>SUBTOTAL(109,Orders[Total])</f><v>-1</v></c></row>') : xml)
  const overlay = filter(snapshot)
  const plan = snapshot.reviewDependent({ sheet: 0, row: 0, col: 5 }, overlay)
  expect(plan.addresses).toEqual(['D2', 'D4', 'D5', 'F1'])
  expect(() => snapshot.reviewDependent({ sheet: 0, row: 1, col: 3 },snapshot.clearFilter(overlay)))
    .toThrow('calculated column')
})
it('does not treat a second formula cache as a numeric factor', async () => {
  const snapshot = await open(xml => xml.replace('<v>2</v></c><c r="D2"', '<f>1+1</f><v>2</v></c><c r="D2"'))
  expect(() => snapshot.reviewBatch(1,'A1:C1',filter(snapshot))).toThrow('calculated input')
})
it('accepts visible products without saved results', async () => {
  const snapshot = await open(xml => xml.replace('</f><v>-11</v>', '</f>'))
  expect(snapshot.reviewBatch(1,'A1:C1',filter(snapshot)).addresses).toHaveLength(6)
})

it('discloses repeated shipping charges and rolls back a malformed multi-output reply', async () => {
  const snapshot = new WorkbookSnapshot(await parseXlsx(await OfficePackage.load(await calculatedOrders(true))))
  const overlay = snapshot.accept(wire(w => {
    w.write(0); w.scalar(null); w.write(1)
    w.write(0); w.write(1); w.write(1); w.scalar(12.5)
    for (const n of [1,0,0,0,4,6,1,2]) w.write(n)
  }),new Map()).overlay
  const review = snapshot.reviewBatch(1,'A6:F6',overlay)
  expect(review.subtotalGroups).toEqual([
    ["'Data'!D2:D5","'Data'!E2:E5"],
    ["'Data'!D2:D5","'Data'!F2:F5"],
    ["'Data'!D2:E5","'Data'!E2:E5"],
    ["'Data'!D2:D5","'Data'!E2:E5","'Data'!G2:G5"],
    ["'Data'!E2:E5","'Data'!E2:E5"],
  ])
  expect(review.subtotalInputs).toEqual(["'Data'!D2","'Data'!D4:D5"])
  expect(() => review.accept(reply(25,-6,0,23.5,23.5,20,28,23.5,null))).toThrow()
  expect(overlay.size).toBe(1)
  const updated = review.accept(reply(25,-6,0,23.5,23.5,20,28,23.5,9)).overlay
  expect(updated.size).toBe(10)
  expect(updated.has('0/2/3')).toBe(false)
  expect(snapshot.clearFilter(updated)).toEqual(overlay)
})
