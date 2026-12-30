import { expect, it } from 'vitest'
import { OfficePackage } from '../src/core/zip'
import { Wire } from '../src/worker/vba/wire'
import { parseXlsx } from '../src/xlsx/parse'
import { WorkbookSnapshot } from '../src/xlsx/vba/overlay'
import { invoiceOrders } from './helpers/vba-invoice'
import { invoiceLayout, invoiceScales, type InvoiceScale } from './helpers/vba-invoice-layout'

async function filtered(scale: InvoiceScale) {
  const snapshot = new WorkbookSnapshot(await parseXlsx(await OfficePackage.load(await invoiceOrders(scale))))
  const hidden = invoiceLayout(scale).rows.flatMap(([status], i) => status === 'Paid' ? [i + 1] : [])
  const w = new Wire(new Uint8Array(4096))
  w.write(0); w.scalar(null); w.write(1)
  w.write(0); w.write(1); w.write(1); w.scalar(12.5)
  for (const n of [1,0,0,0,scale[0],7,hidden.length,...hidden]) w.write(n)
  w.finish()
  const overlay = snapshot.accept(new Wire(w.bytes,true), new Map()).overlay
  return { snapshot, overlay }
}

for (const scale of invoiceScales) {
  const [size, visible] = scale
  it('reviews the six outputs for ' + visible + ' visible orders out of ' + size, async () => {
    const { snapshot, overlay } = await filtered(scale)
    const review = () => snapshot.reviewBatch(1,'A1:F1',overlay)
    if (size === 250 && visible === 4) {
      expect(review).toThrow("MacroLimitError (total ops)")
    } else if (visible > 11) {
      expect(review).toThrow('MacroLimitError')
    } else {
      const plan = review()
      expect(plan.filtered).toMatchObject({visible, total:size})
      expect(plan.addresses).toHaveLength(visible * 3 + 6)
    }
    expect(overlay.size).toBe(1)
  })
}
