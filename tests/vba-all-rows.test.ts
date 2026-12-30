import { expect, it } from 'vitest'
import { OfficePackage } from '../src/core/zip'
import { TABLE_BATCH, Wire, type Value } from '../src/worker/vba/wire'
import { parseXlsx } from '../src/xlsx/parse'
import { WorkbookSnapshot, type Overlay } from '../src/xlsx/vba/overlay'
import { invoiceOrders } from './helpers/vba-invoice'
import { largeInvoices, type InvoiceScale } from './helpers/vba-invoice-layout'

async function open(scale?: InvoiceScale) {
  return new WorkbookSnapshot(await parseXlsx(await OfficePackage.load(await invoiceOrders(scale, false))))
}
function reply(fill: (w: Wire) => void) {
  const w = new Wire(new Uint8Array(65536))
  fill(w)
  w.finish()
  return new Wire(w.bytes, true)
}
function price(s: WorkbookSnapshot, row = 1, col = 1, value: Value = 12.5, previous: Overlay = new Map()) {
  return s.accept(reply(w => {
    w.write(0); w.scalar(null); w.write(1)
    w.write(0); w.write(row); w.write(col); w.scalar(value)
  }), previous).overlay
}

it('requires an edited, current table and explicit all-row review', async () => {
  const s = await open(), overlay = price(s)
  expect(s.canReviewAllRows(new Map())).toBe(false)
  expect(s.canReviewAllRows(overlay)).toBe(true)
  expect(() => s.reviewBatch(1,'A1:F1',overlay)).toThrow('subtotal filter')
  expect(() => s.reviewAllRows(1,'A1:F1',new Map())).toThrow('table edit')
  expect(() => s.reviewAllRows(1,'A1:F1',price(s,6,1,12,overlay))).toThrow('table edit')
  expect(() => s.reviewAllRows(1,'A1:F1',price(s,1,8,12,overlay))).toThrow('table edit')
  expect(() => s.reviewAllRows(1,'A1:F1',price(s,1,0,'Paid'))).toThrow('no edited input')
  expect(() => s.reviewAllRows(1,'A1:F1',price(s,1,4,0.25))).toThrow('no edited input')
  expect(() => s.reviewAllRows(1,'A1:F1',price(s,2,4,'bad',overlay))).toThrow('calculated input')
  expect(() => s.reviewAllRows(0,'F2:H2',overlay)).toThrow()
  expect(() => s.reviewAllRows(1,'A1',overlay)).toThrow()
  const active = s.accept(reply(w => {
    w.write(0); w.scalar(null); w.write(0)
    for (const n of [1,0,0,0,5,7,1,2]) w.write(n)
  }),overlay).overlay
  expect(s.canReviewAllRows(active)).toBe(false)
  expect(() => s.reviewAllRows(1,'A1:F1',active)).toThrow('table edit')
  expect(s.reviewAllRows(1,'A1:F1',s.clearFilter(active)).tableCells).toBe(15)
})

it('includes paid rows, accepts every amount together and leaves no filter', async () => {
  const s = await open(), overlay = price(s)
  const plan = s.reviewAllRows(1,'A1:F1',overlay)
  expect(plan.filtered).toBeUndefined()
  expect(plan.allRows).toMatchObject({name:'Orders',total:5,sheet:0})
  expect(plan.edited).toEqual(["'Data'!B2"])
  expect(plan.addresses).toContain("'Data'!H3")
  expect(plan.tableCells).toBe(15)
  const w = reply(plan.encode)
  expect([w.uint(),w.uint(),w.uint()]).toEqual([TABLE_BATCH,21,6])
  const updated = plan.accept(reply(w => {
    w.write(21)
    for (let i = 0; i < 21; i++) w.scalar(i)
  })).overlay
  expect(updated.size).toBe(22)
  expect(s.filter(updated)).toBeUndefined()
  expect(s.clearFilter(updated)).toBe(updated)
  expect(s.reviewAllRows(1,'A1:F1',updated).addresses).toEqual(plan.addresses)
  expect(s.view(new Map())).toBe(s.doc)
})

it('bounds complete invoices and rejects a malformed final result atomically', async () => {
  const s = await open(largeInvoices[1]), overlay = price(s)
  const plan = s.reviewAllRows(1,'A1:F1',overlay)
  expect(plan.tableCells).toBe(1500)
  expect(plan.addresses).toHaveLength(1506)
  for (const bad of ['last','short','trailing']) {
    expect(() => plan.accept(reply(w => {
      w.write(1506)
      for (let i = 0; i < 1505; i++) w.scalar(i)
      if (bad !== 'short') w.scalar(bad === 'last' ? false : 0)
      if (bad === 'trailing') w.scalar(1)
    }))).toThrow()
    expect([...overlay.keys()]).toEqual(['0/1/1'])
  }
  expect(() => s.reviewAllRows(1,'A1:F1',price(s,500,4,'bad',overlay))).toThrow('calculated input')
  const more = await open([501,501])
  expect(() => more.reviewAllRows(1,'A1:F1',price(more))).toThrow('table cells')
})
