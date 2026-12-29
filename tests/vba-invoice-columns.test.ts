import JSZip from 'jszip'
import { expect, it } from 'vitest'
import { OfficePackage } from '../src/core/zip'
import { Wire, sheetCellCount, type Value } from '../src/worker/vba/wire'
import { parseXlsx } from '../src/xlsx/parse'
import { acyclic, calculatedColumn } from '../src/xlsx/vba/calculatedColumn'
import { WorkbookSnapshot } from '../src/xlsx/vba/overlay'
import { invoiceOrders } from './helpers/vba-invoice'
import { fields } from './helpers/vba-invoice-layout'

const bytes = invoiceOrders()
async function open(rewrite?: (xml: string, sheet: boolean) => string) {
  const zip = await JSZip.loadAsync(await bytes)
  if (rewrite) {
    let changed = false
    for (const path of ['xl/tables/table1.xml', 'xl/worksheets/sheet1.xml']) {
      const xml = await zip.file(path)!.async('string')
      const next = rewrite(xml, path.endsWith('sheet1.xml'))
      if (next !== xml) { changed = true; zip.file(path, next) }
    }
    expect(changed).toBe(true)
  }
  const pkg = await OfficePackage.load(await zip.generateAsync({type: 'uint8array'}))
  return new WorkbookSnapshot(await parseXlsx(pkg))
}
function wire(fill: (w: Wire) => void) {
  const w = new Wire(new Uint8Array(8192))
  fill(w)
  w.finish()
  return new Wire(w.bytes, true)
}
function filter(snapshot: WorkbookSnapshot, price: Value = 12.5, hidden = [2]) {
  return snapshot.accept(wire(w => {
    w.write(0); w.scalar(null); w.write(1)
    w.write(0); w.write(1); w.write(1); w.scalar(price)
    for (const n of [1,0,0,0,5,7,hidden.length,...hidden]) w.write(n)
  }), new Map()).overlay
}
const tax = { sheet: 1, row: 0, col: 2 }

it('rebuilds all visible prerequisites for tax alone in dependency order and shares them in a batch', async () => {
  const s = await open(), overlay = filter(s)
  const plan = s.reviewDependent(tax, overlay)
  expect(plan.calculations).toEqual([
    'Orders[Gross] = [@Price] * [@Quantity]',
    'Orders[Net] = ROUND([@Gross] * (1 - [@Discount]), 2)',
    'Orders[Tax] = ROUND([@Net] * [@TaxRate], 2)',
  ])
  expect(plan.edited).toEqual(["'Data'!B2"])
  const lines = [2,4,5,6].flatMap(r => [...'FGH'].map(c => "'Data'!" + c + r))
  expect(plan.addresses).toEqual([...lines, "'Dashboard'!C1"])
  const batch = s.reviewBatch(1,'A1:F1',overlay)
  expect(batch.addresses.slice().sort()).toEqual([...lines,...[...'ABCDEF'].map(c => "'Dashboard'!" + c + '1')].sort())
  const reply = (last: Value) => wire(w => {
    w.write(13)
    for (const v of [37.5,31.88,3.19,-12.5,-10.63,-1.06,0,0,0,1.25,0.63,0.32,last]) w.scalar(v)
  })
  expect(() => plan.accept(reply(null))).toThrow('MacroProtectionError')
  expect(overlay.size).toBe(1)
  const next = plan.accept(reply(2.45)).overlay
  expect(next.get('0/5/7')?.value).toBe(0.32)
  expect(next.has('0/2/5')).toBe(false)
  expect(s.reviewDependent(tax,next).addresses).toEqual(plan.addresses)
  expect(s.clearFilter(next)).toEqual(overlay)
})

it('withholds all calculated caches from procedure reads', async () => {
  const s = await open()
  const w = wire(w => s.encode(w,new Map(),0))
  expect([w.uint(),w.uint(),w.text()]).toEqual([2,0,'Data'])
  const grid = []
  for (let i = sheetCellCount(w.uint()); i; i--) grid.push([w.uint(),w.uint(),w.uint(),w.value()])
  for (const row of [2,3,4,5,6]) for (const col of [6,7,8]) expect(grid).toContainEqual([row,col,2,null])
})

it.each(['[@Gross]', '[@Tax]*2', '[@Net]+1','Other[@Price]', 'B2*2', '[@Price] [@Quantity]',
  '[@Price]+[Quantity]', 'ROUND([@Price],16)', 'ROUND([@Price],[@Quantity])', 'TODAY()+[@Price]',
  '[@Price]+1E3', '[@Price]+1&amp;2', '2', '[@Price]+', '[@Price])', '('.repeat(40)+'[@Price]'+')'.repeat(40),
])('withholds a cyclic or unsupported declaration %s', async expr => {
  const s = await open(xml => xml.split(fields[0]).join(expr))
  expect(() => filter(s)).toThrow('MacroProtectionError')
})

it('rejects a single exception in the hidden row', async () => {
  const s = await open((xml,sheet) => sheet ? xml.replace(fields[1] + '</f><v>-21', '1</f><v>-21') : xml)
  expect(() => filter(s)).toThrow('MacroProtectionError')
})

it('only accepts numeric leaves and ignores the same bad input when filtered out', async () => {
  const s = await open()
  expect(() => s.reviewDependent(tax,filter(s,'12.5'))).toThrow('calculated input')
  expect(s.reviewDependent(tax,filter(s,'bad',[1,2])).addresses).toHaveLength(10)
  expect(s.reviewDependent(tax,filter(s,'bad',[1,2,3,4,5])).calculations).toEqual([])
})

it('follows a forward reference and keeps grouping, unary signs and decimal literals', async () => {
  const s = await open(xml => xml.split(fields[0]).join('Orders[@Net]*2')
    .split(fields[1]).join('round(([@Price]+1.5)/-2, 2)'))
  const plan = s.reviewDependent({sheet: 1,row: 0,col: 0}, filter(s))
  expect(plan.calculations).toEqual([
    'Orders[Net] = ROUND(([@Price] + 1.5) / -2, 2)',
    'Orders[Gross] = [@Net] * 2',
  ])
  expect(plan.addresses.slice(0,2)).toEqual(["'Data'!G2", "'Data'!F2"])
  expect(plan.addresses).toHaveLength(9)
})

it('supports a calculated expression containing a scalar adjustment', async () => {
  const s = await open(xml => xml.split(fields[0]).join('[@Price]*[@Quantity]+1'))
  const plan = s.reviewDependent(tax, filter(s))
  expect(plan.calculations[0]).toBe('Orders[Gross] = [@Price] * [@Quantity] + 1')
})

it('detects a cycle even when every row is filtered out', async () => {
  const s = await open(xml => xml.split(fields[1]).join('[@Tax]*2'))
  expect(() => filter(s,12.5,[1,2,3,4,5])).toThrow('MacroProtectionError')
})

it('does not read an unrelated formula as an input to a downstream field', async () => {
  const s = await open((xml,sheet) => sheet ? xml.replace('<v>0.1</v>', '<f>1/10</f><v>0.1</v>') : xml)
  const overlay = filter(s)
  expect(() => s.reviewDependent(tax,overlay)).toThrow('calculated input')
  expect(s.reviewDependent({ ...tax, col: 1 },overlay).calculations).toHaveLength(2)
})

it('ignores missing and stale error caches on declared intermediate columns', async () => {
  const s = await open((xml,sheet) => sheet ? xml.replace('</f><v>-10</v>', '</f>')
    .replace('<c r="G2"', '<c t="e" r="G2"').replace('</f><v>-20</v>', '</f><v>#DIV/0!</v>') : xml)
  expect(s.reviewDependent(tax,filter(s)).addresses).toHaveLength(13)
})

it('charges repeated ROUND calls against the shared batch budget', async () => {
  const s = await open(xml => xml.split(fields[0]).join('ROUND('.repeat(6) + '[@Price]' + ',2)'.repeat(6)))
  const overlay = filter(s)
  expect(() => s.reviewDependent(tax,overlay)).toThrow('MacroLimitError')
  expect(overlay.size).toBe(1)
})

it('agrees with iterative resolution for all 512 dependency graphs on three calculated fields', () => {
  const names = ['Gross', 'Net', 'Tax', 'Price']
  for (let mask = 0; mask < 512; mask++) {
    const deps = [0,1,2].map(i => [0,1,2].filter(j => mask & (1 << (3 * i + j))))
    const columns = deps.map((refs, i) => {
      const formula = [...refs, 3].map(j => '[@' + names[j] + ']').join('+')
      return calculatedColumn(formula, i, 'Orders', names)!
    })
    // Price is given. Three passes suffice for any acyclic three-field graph.
    let ready = [false, false, false]
    for (let pass = 0; pass < 3; pass++) ready = deps.map(refs => refs.every(j => ready[j]))
    expect(acyclic(columns), 'edge mask ' + mask).toBe(ready.every(Boolean))
  }
})
