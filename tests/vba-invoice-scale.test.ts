import { expect, it } from 'vitest'
import { OfficePackage } from '../src/core/zip'
import { ChainOp, TABLE_BATCH, Wire } from '../src/worker/vba/wire'
import { parseXlsx } from '../src/xlsx/parse'
import { WorkbookSnapshot } from '../src/xlsx/vba/overlay'
import { invoiceOrders } from './helpers/vba-invoice'
import { invoiceLayout, browserInvoices, halfVisible, type InvoiceScale } from './helpers/vba-invoice-layout'

async function filtered(scale: InvoiceScale, badRow?: number) {
  const snapshot = new WorkbookSnapshot(await parseXlsx(await OfficePackage.load(await invoiceOrders(scale))))
  const hidden = invoiceLayout(scale).rows.flatMap(([status], i) => status === 'Paid' ? [i + 1] : [])
  const w = new Wire(new Uint8Array(8192))
  w.write(0); w.scalar(null); w.write(badRow ? 2 : 1)
  w.write(0); w.write(1); w.write(1); w.scalar(12.5)
  if (badRow) {
    w.write(0); w.write(badRow); w.write(4); w.scalar('invalid tax')
  }
  for (const n of [1,0,0,0,scale[0],7,hidden.length,...hidden]) w.write(n)
  w.finish()
  const overlay = snapshot.accept(new Wire(w.bytes,true), new Map()).overlay
  return { snapshot, overlay }
}

for (const scale of browserInvoices) {
  const [size, visible] = scale
  it('reviews the six outputs for ' + visible + ' visible orders out of ' + size, async () => {
    if (size > 1000) {
      await expect(filtered(scale)).rejects.toThrow('MacroProtectionError')
      return
    }
    const { snapshot, overlay } = await filtered(scale)
    const review = () => snapshot.reviewBatch(1,'A1:F1',overlay)
    expect(snapshot.filter(overlay)?.hidden).toHaveLength(size - visible)
    if (visible > 500) {
      expect(review).toThrow('MacroLimitError (table cells)')
    } else {
      const plan = review()
      expect(plan.tableCells).toBe(visible * 3)
      expect(plan.filtered).toMatchObject({visible, total:size})
      expect(plan.addresses).toHaveLength(visible * 3 + 6)
      if (size === 1000) {
        expect(plan.largeSubtotals).toEqual([{ range: "'Data'!G2:H1001", included: 500, total: 2000 }])
        expect(plan.addresses).toContain("'Data'!H998")
        expect(plan.addresses).not.toContain("'Data'!H1001")
      }
    }
    expect(overlay.size).toBe(1)
  })
}

it('reviews 500 visible orders while excluding the other 500 from all three columns', async () => {
  const { snapshot, overlay } = await filtered(halfVisible)
  const plan = snapshot.reviewBatch(1,'A1:F1',overlay)
  expect(plan.filtered).toMatchObject({visible:500, total:1000})
  expect(plan.largeSubtotals).toEqual([{ range: "'Data'!G2:H1001", included: 1000, total: 2000 }])
  const visible = Array.from({length:500}, (_, i) => 2 * i + 2)
  expect(new Set(plan.addresses)).toEqual(new Set([
    ...visible.flatMap(row => [...'FGH'].map(col => "'Data'!" + col + row)),
    ...[...'ABCDEF'].map(col => "'Dashboard'!" + col + '1'),
  ]))
})

it('binds row values again while sending only one copy of each expression', async () => {
  const { snapshot, overlay } = await filtered([100,100])
  const plan = snapshot.reviewBatch(1, 'A1:F1', overlay)
  expect(plan.updateSpans).toEqual(["'Data'!F2:F101","'Data'!G2:G101","'Data'!H2:H101","'Dashboard'!A1:F1"])
  expect(plan.edited).toEqual(["'Data'!B2"])
  const w = new Wire(new Uint8Array(65536))
  plan.encode(w)
  w.finish()
  const r = new Wire(w.bytes,true)
  expect([r.uint(),r.uint(),r.uint()]).toEqual([TABLE_BATCH,306,6])
  expect(Array.from({length:6}, () => r.uint())).toEqual([100,201,302,303,304,305])
  expect([r.uint(),r.uint(),r.uint()]).toEqual([0,0,3])
  expect([r.uint(),r.value(),r.uint(),r.value(),r.uint()]).toEqual([ChainOp.Number,12.5,ChainOp.Number,3,ChainOp.Multiply])
  for (const [,price,qty] of invoiceLayout([100,100]).rows.slice(1))
    expect([r.uint(),r.uint(),r.value(),r.value()]).toEqual([0,0,price,qty])
})

it('keeps a filtered overlay intact on a bad last result or trailing data', async () => {
  const { snapshot, overlay } = await filtered([1000,250])
  const plan = snapshot.reviewBatch(1, 'A1:F1', overlay)
  for (const bad of ['last', 'trailing', 'short']) {
    const w = new Wire(new Uint8Array(16384))
    w.write(756)
    for (let i = 0; i < 755; i++) w.scalar(i)
    if (bad !== 'short') w.scalar(bad === 'last' ? true : 0)
    if (bad === 'trailing') w.scalar(null)
    w.finish()
    expect(() => plan.accept(new Wire(w.bytes,true))).toThrow()
    expect([...overlay.keys()]).toEqual(['0/1/1'])
    expect(snapshot.filter(overlay)?.hidden).toHaveLength(750)
  }
})

it('keeps ordinary limits for a single formula and admits its reviewed batch', async () => {
  const { snapshot, overlay } = await filtered([250,100])
  expect(() => snapshot.reviewDependent({sheet:1,row:0,col:2}, overlay)).toThrow('MacroLimitError')
  expect(() => snapshot.reviewBatch(1, 'A1:G1', overlay)).not.toThrow()
})

it('validates the final visible tax input anew and never reads the same hidden input', async () => {
  const all = await filtered([1000,250],997)
  expect(() => all.snapshot.reviewBatch(1,'A1:F1',all.overlay)).toThrow('calculated input')
  expect(all.overlay.size).toBe(2)
  const sparse = await filtered([1000,250],1000)
  const plan = sparse.snapshot.reviewBatch(1,'A1:F1',sparse.overlay)
  expect(plan.tableCells).toBe(750)
  expect(plan.edited).toEqual(["'Data'!B2"])
  expect(plan.addresses).not.toContain("'Data'!H1001")
})
