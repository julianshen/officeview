import JSZip from 'jszip'
import { dashboardFormulas } from './vba-multi-layout'
import { buildVbaCase, VBA_CASES } from './vba-cases'

export const product = 'Orders[[#This Row],[Price]]*Orders[[#This Row],[Quantity]]'

// Stale caches, including the paid row. The procedure corrects a price
// before filtering, giving the same inputs as the macro-free V26 control.
function multiDashboard() {
  const cells = dashboardFormulas()
  return {
    name: 'Dashboard',
    input: { ...Object.fromEntries(cells.map(c => [c.ref, -21])), G1: -24 },
    formulas: { ...Object.fromEntries(cells.map(c => [c.ref, c.formula])), G1: 'A1/0' },
    outputs: cells.map(c => c.ref), expected: {},
  }
}

export async function calculatedOrders(multi = false) {
  const extent = multi ? 'A1:G5' : 'A1:D5'
  const bytes = await buildVbaCase({
    ...VBA_CASES.find(item => item.id === 'B16-ordinary')!,
    entry: 'UnpaidOrders', target: { button: 'Unpaid orders' },
    input: { A1: 'Status', B1: 'Price', C1: 'Quantity', D1: 'Total',
      A2: 'Unpaid', B2: 10, C2: 2, D2: -11, A3: 'Paid', B3: 999, C3: 9, D3: -12,
      A4: 'Unpaid', B4: -2, C4: 3, D4: -13, A5: 'Unpaid', B5: 0, C5: 4, D5: -14,
      ...(multi ? { E1: 'Shipping', E2: 3, E3: 111, E5: 1.5, F1: 'Credits', F2: 2, F3: 900,
        F4: 0, F5: -1, G1: 'Code', G2: 'x', G3: 'hidden', G4: false } : {}) },
    formulas: { D2: product, D3: product, D4: product, D5: product },
    lines: multi ? multiDashboard() : {
      name: 'Dashboard', input: { A1: -21, B1: -22, C1: -23, D1: -24 },
      formulas: { A1: 'SUBTOTAL(109,Orders[Total])', B1: 'SUBTOTAL(102,Orders[Total])', C1: 'A1*2', D1: 'C1/0' },
      outputs: ['A1', 'B1', 'C1'], expected: { A1: 19, B1: 3, C1: 38, D1: -24 },
    },
    source: ['Sub UnpaidOrders()', 'Range("B2").Value2 = 12.5',
      'ActiveSheet.ListObjects("Orders").Range.AutoFilter 1, "Unpaid"', 'End Sub'].join('\r\n'),
  })
  const zip = await JSZip.loadAsync(bytes)
  zip.file('xl/tables/table1.xml', '<table xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" id="1" name="Orders" displayName="Orders" ref="' + extent + '" totalsRowShown="0">' +
    '<autoFilter ref="' + extent + '"/><tableColumns count="' + (multi ? 7 : 4) + '"><tableColumn id="1" name="Status"/><tableColumn id="2" name="Price"/>' +
    '<tableColumn id="3" name="Quantity"/><tableColumn id="4" name="Total"><calculatedColumnFormula>' +
    product + '</calculatedColumnFormula></tableColumn>' +
    (multi ? '<tableColumn id="5" name="Shipping"/><tableColumn id="6" name="Credits"/><tableColumn id="7" name="Code"/>' : '') +
    '</tableColumns></table>', { date: new Date(Date.UTC(2026, 0, 1)) })
  return zip.generateAsync({ type: 'uint8array' })
}
