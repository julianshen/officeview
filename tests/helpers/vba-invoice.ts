import JSZip from 'jszip'
import { buildVbaCase, VBA_CASES, type CellValue } from './vba-cases'
import { fields, headers, invoiceLayout, type InvoiceScale } from './vba-invoice-layout'

// Use the Excel control's formulas but seed every calculation with a stale
// answer. The confirmed button corrects the first price before filtering.
export async function invoiceOrders(scale?: InvoiceScale, filtered = true) {
  const { rows, dashboard } = invoiceLayout(scale)
  const extent = 'A1:H' + (rows.length + 1)
  const input: Record<string, CellValue> = {}, formulas: Record<string, string> = {}
  headers.forEach((name, i) => { input['ABCDEFGH'[i] + '1'] = name })
  rows.forEach((line, i) => {
    line.forEach((value, j) => { input['ABCDE'[j] + (i + 2)] = value })
    fields.forEach((formula, j) => {
      const ref = 'FGH'[j] + (i + 2)
      input[ref] = -10 * (j + 1) - i
      formulas[ref] = formula
    })
  })
  input.B2 = 10
  const bytes = await buildVbaCase({
    ...VBA_CASES.find(item => item.id === 'B16-ordinary')!,
    entry: 'Invoice', target: { button: 'Invoice' }, input, formulas,
    source: ['Sub Invoice()', 'Range("B2").Value2 = 12.5',
      ...(filtered ? ['ActiveSheet.ListObjects("Orders").Range.AutoFilter 1, "Unpaid"'] : []), 'End Sub'].join('\r\n'),
    lines: {
      name: 'Dashboard', formulas: { ...dashboard, G1: 'D1/0' },
      input: { A1: -41, B1: -42, C1: -43, D1: -44, E1: -45, F1: -46, G1: -47 },
      outputs: Object.keys(dashboard), expected: {},
    },
  })
  const zip = await JSZip.loadAsync(bytes)
  const columns = headers.map((name, i) => {
    const formula = fields[i - 5]
    return '<tableColumn id="' + (i + 1) + '" name="' + name + '">' +
      (formula ? '<calculatedColumnFormula>' + formula + '</calculatedColumnFormula>' : '') + '</tableColumn>'
  })
  zip.file('xl/tables/table1.xml', '<table xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" id="1" name="Orders" displayName="Orders" ref="' + extent + '" totalsRowShown="0">' +
    '<autoFilter ref="' + extent + '"/><tableColumns count="8">' + columns.join('') + '</tableColumns></table>',
  { date: new Date(Date.UTC(2026, 0, 1)) })
  return zip.generateAsync({type: 'uint8array'})
}
