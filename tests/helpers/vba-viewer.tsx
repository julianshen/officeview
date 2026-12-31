import { createRoot } from 'react-dom/client'
import { useState } from 'react'
import { OfficeFile } from '../../src/components/OfficeFile'
import { businessWorkbook } from './vba-workbook'
import { literalBook } from './vba-literal'

import { buildVbaCase, caseAction, VBA_CASES as baseline } from './vba-cases'
import { browserInvoices, largeInvoices } from './vba-invoice-layout'
import { invoiceOrders } from './vba-invoice'
import { calculatedOrders } from './vba-calculated'
import baselineHashes from './vba-case-hashes.json'
import { BUSINESS_CASES } from './vba-business-cases'
import { PROSPECTIVE } from './vba-prospective'
import prospectiveHashes from './vba-prospective-hashes.json'
import businessHashes from './vba-business-hashes.json'
import { WorkbookSnapshot } from '../../src/xlsx/vba/overlay'
import { columnToLetters } from '../../src/xlsx/view/coordinates'

const expanded = (window as unknown as { __ovVbaExpanded?: boolean }).__ovVbaExpanded
const prospective = (window as unknown as { __ovVbaProspective?: boolean }).__ovVbaProspective
const VBA_CASES = prospective ? PROSPECTIVE : expanded ? [...baseline, ...BUSINESS_CASES] : baseline
const hashes = { ...baselineHashes, ...businessHashes, ...prospectiveHashes }

// Evidence for the browser script, on request only: every document the macro
// viewer builds from an overlay is described here, from the overlay and the
// built cells themselves. The shipped classes are wrapped, never edited.
type Typed = number | string | boolean | null
interface ObservedView {
  seq: number
  snapshot: number
  shown: string
  hidden: number[]
  changed: { sheet: string; address: string }[]
  sheets: { name: string; values: Record<string, Typed> }[]
}
const observing = window as unknown as { __ovVbaObserve?: boolean; __ovVbaView?: ObservedView }
let shown = ''
if (observing.__ovVbaObserve) {
  const view = WorkbookSnapshot.prototype.view
  const snapshots = new WeakMap<WorkbookSnapshot, number>()
  let made = 0, seq = 0
  WorkbookSnapshot.prototype.view = function (overlay) {
    const doc = view.call(this, overlay)
    if (!snapshots.has(this)) snapshots.set(this, ++made)
    const patched = new Set([...overlay.values()].map(c => [c.sheet, c.row, c.col].join('/')))
    observing.__ovVbaView = {
      seq: ++seq,
      snapshot: snapshots.get(this)!,
      shown,
      hidden: doc.sheets[0].rows.filter(row => row.hidden).map(row => row.index + 1),
      changed: [...overlay.values()].map(c => ({ sheet: doc.sheets[c.sheet].name, address: columnToLetters(c.col) + String(c.row + 1) })),
      sheets: doc.sheets.map((ws, sheet) => {
        const values: Record<string, Typed> = {}
        for (const row of ws.rows) for (const cell of row.cells) {
          const value = cell.value ?? null
          if (value !== null || patched.has([sheet, cell.row, cell.col].join('/'))) values[columnToLetters(cell.col) + String(cell.row + 1)] = value
        }
        return { name: ws.name, values }
      }),
    }
    return doc
  }
}

const ordinary = ['normal', 'signed', 'locked', 'automatic', 'rollback'] as const
// A button exercises the string functions together, independently of
// the pinned business reference set.
const labels = buildVbaCase({
  ...baseline.find(item => item.id === 'B8-ordinary')!,
  entry: 'CleanLabels', target: { button: 'Clean labels' },
  input: { A2: 'sku_07:Paid', B2: 'pending', C2: -1 }, formulas: {},
  source: [
    'Sub CleanLabels()', 'Dim fields() As String',
    'fields = Split(Range("A2").Value2, ":")',
    'fields(0) = UCase(Replace(fields(0), "_", "-"))',
    'fields(1) = LCase(fields(1))',
    'Range("B2").Value2 = Join(fields, "/")',
    'Range("C2").Value2 = InStr(fields(0), "-")',
    'End Sub',
  ].join('\r\n'),
})
// A missing second key must clear the first hit without losing its edit.
const orders = buildVbaCase({
  ...baseline.find(item => item.id === 'B8-ordinary')!,
  entry: 'Ship', target: { button: 'Check orders' },
  input: { A2: 'RED', A3: 'BLUE', B2: 'open', B3: 'open', C2: 'pending' }, formulas: {},
  source: [
    'Sub Ship()', 'Dim keys As Range', 'Dim hit As Range',
    'Set keys = Range("A2:A3")',
    'Set hit = keys.Find("blue", Range("A3"), xlValues, xlWhole, xlByRows, xlNext, False, False, False)',
    'If Not hit Is Nothing Then', 'hit.Offset(0, 1).Value = "sent"', 'End If',
    'Set hit = keys.Find("green", Range("A3"), xlValues, xlWhole, xlByRows, xlNext, False, False, False)',
    'If hit Is Nothing Then', 'Range("C2").Value = "missing"', 'End If', 'End Sub',
  ].join('\r\n'),
})
// Separate from the recorded business cases. Keep tied regions together,
// then exercise filter-only reset and clearing a filter after visible edits.
const rows = buildVbaCase({
  ...baseline.find(item => item.id === 'B8-ordinary')!,
  entry: 'Arrange', target: { button: 'Sort rows' },
  input: {
    A1: 'Amount', B1: 'Code', C1: 'Region',
    A2: 9, B2: 'C', C2: 'West', A3: 4, B3: 'A', C3: 'East', A4: 7, B4: 'B', C4: 'East',
  }, formulas: {},
  source: [
    'Sub Arrange()',
    'Range("A1:C4").Sort Range("C2"),xlAscending,Key2:=Range("A2"),Order2:=xlDescending,Header:=xlYes',
    'End Sub', 'Sub ByCode()',
    'Range("A1:C4").Sort Range("B2"),xlAscending,Header:=xlYes',
    'End Sub', 'Sub OnlySeven()', 'Range("A1:C4").AutoFilter 1, 7', 'End Sub',
    'Sub AdjustVisible()', 'Dim c As Range',
    'Range("A1:C4").AutoFilter 3, "East"',
    'Range("A1:C4").AutoFilter 2, "B",Operator:=xlOr,Criteria2:="C"',
    'For Each c In Range("A2:A4").SpecialCells(xlCellTypeVisible)',
    'c.Value2=c.Value2+1', 'Next c', 'End Sub',
  ].join('\r\n'),
})
const criteria = buildVbaCase({
  ...baseline.find(item => item.id === 'B8-ordinary')!,
  entry: 'Unpaid', target: { button: 'Filter unpaid orders' },
  input: { A1: 'Amount', B1: 'Paid', A2: 99, A3: 100, A4: 150, B4: 'Yes', A5: 499, A6: 500 },
  formulas: {},
  source: [
    'Sub Unpaid()',
    'Range("A1:B6").AutoFilter 1, ">=100", Operator:=xlAnd, Criteria2:="<500"',
    'Range("A1:B6").AutoFilter 2, "="', 'End Sub',
  ].join('\r\n'),
})
// Two outputs share B2. E2 fails at evaluation and F2 is unrelated.
const batch = buildVbaCase({
  ...baseline.find(item => item.id === 'B8-ordinary')!,
  entry: 'SetUnits', target: { button: 'Set units' },
  input: { A2: 3, B2: -1, C2: -2, D2: -3, E2: -4, F2: -5 },
  formulas: { B2: 'A2*10', C2: 'B2+5', D2: 'B2-5', E2: 'A2/0', F2: '10+1' },
  source: 'Sub SetUnits()\r\nRange("A2").Value2 = 7\r\nEnd Sub',
})
const tableRows = buildVbaCase({
  ...baseline.find(item => item.id === 'B16-ordinary')!,
  entry: 'ArrangeTable', target: { button: 'Arrange orders' },
  input: { A1: 'Amount', B1: 'Posted', A2: 5, B2: 10, A3: 8, B3: 20, A4: 5, B4: 30,
    D1: -1, E1: -2, F1: -3, G1: -4 },
  formulas: { D1: 'SUBTOTAL(109,Orders[Posted])', E1: 'D1*2', F1: 'SUBTOTAL(1,B2:B4)', G1: 'D1/0' },
  source: [
    'Sub ArrangeTable()', 'Dim cell As Range', 'Dim data As Range',
    'Set data = ActiveSheet.ListObjects("Orders").Range',
    'data.Sort ActiveSheet.ListObjects("Orders").ListColumns("Amount").DataBodyRange, xlAscending, Header:=xlYes',
    'data.AutoFilter 1, 5',
    'For Each cell In ActiveSheet.ListObjects("Orders").ListColumns("Posted").DataBodyRange.SpecialCells(xlCellTypeVisible)',
    'cell.Value2 = cell.Value2 + 1', 'Next cell', 'End Sub',
  ].join('\r\n'),
})
const subtotalTable = buildVbaCase({
  ...baseline.find(item => item.id === 'B16-ordinary')!,
  entry: 'TotalOrders', target: { button: 'Total orders' },
  input: { A1: 'Amount', B1: 'Posted', A2: 5, B2: 10, A3: 8, B3: 20, A4: 5, B4: 30 }, formulas: {},
  source: [
    'Sub TotalOrders()', 'Dim n As Double',
    'ActiveSheet.ListObjects("Orders").Range.AutoFilter 1, 5',
    'n = WorksheetFunction.Subtotal(109, ActiveSheet.ListObjects("Orders").ListColumns("Posted").DataBodyRange)',
    'ActiveSheet.ShowAllData', 'Range("D2").Value2 = n', 'End Sub',
  ].join('\r\n'),
})
const dashboard = buildVbaCase({
  ...baseline.find(item => item.id === 'B16-ordinary')!,
  entry: 'FilterOrders', target: { button: 'Filter orders' },
  input: { A1: 'Amount', B1: 'Posted', A2: 100, B2: 10, A3: 500, B3: 999, A4: 499, B4: 30, D1: -1 },
  formulas: { D1: 'SUBTOTAL(9,B2:B4)' },
  lines: {
    name: 'Dashboard', input: { A3: -2, B3: -3, C3: -4, D3: -5, E3: 3 },
    formulas: { A3: 'SUBTOTAL(109,Orders[Posted])', B3: 'Data!D1*2', C3: 'SUBTOTAL(9,Data!B2:B4)+E3', D3: 'B3/0' },
    outputs: ['A3', 'B3', 'C3'], expected: { A3: 41, B3: 82, C3: 44, D3: -5, E3: 3 },
  },
  source: [
    'Sub FilterOrders()', 'Dim ordersRange As Range',
    'Set ordersRange = ActiveSheet.ListObjects("Orders").Range',
    'Range("B2").Value2 = 11',
    'ordersRange.AutoFilter 1, ">=100", Operator:=xlAnd, Criteria2:="<500"',
    'ordersRange.AutoFilter 2, "<>"', 'End Sub',
  ].join('\r\n'),
})
const lineTotals = buildVbaCase({
  ...baseline.find(item => item.id === 'B8-ordinary')!,
  entry: 'SelectLines', target: { button: 'Select lines' },
  input: { A1: 'Price', B1: 'Quantity', C1: 'Total', A2: 1, B2: 3, C2: -11,
    A3: 500, B3: 9, C3: -12, A4: 8, B4: 5, C4: -13 },
  formulas: { C2: 'A2*B2', C3: '1/0', C4: 'A4*B4' },
  lines: {
    name: 'Dashboard', input: { A3: -21, B3: -22, C3: -23 },
    formulas: { A3: 'SUBTOTAL(109,Data!C2:C4)', B3: 'SUBTOTAL(101,Data!C2:C4)', C3: 'B3/0' },
    outputs: ['A3', 'B3'], expected: { A3: 46, B3: 23, C3: -23 },
  },
  source: [
    'Sub SelectLines()', 'Range("A2").Value2 = 2', 'Range("A1:C4").AutoFilter 1, "<500"', 'End Sub',
  ].join('\r\n'),
})
const orderCounts = buildVbaCase({
  ...baseline.find(item => item.id === 'B8-ordinary')!,
  entry: 'CountOrders', target: { button: 'Count orders' },
  input: { A1: 'Region', B1: 'Code', A2: 'East', B2: 'SKU-7', A3: 'West', B3: 'Hidden',
    A4: 'East', B4: false, A5: 'East', B5: 0, A6: 'East' },
  formulas: {},
  lines: {
    name: 'Dashboard', input: { A1: -1, B1: -2, C1: -3 },
    formulas: { B1: 'SUBTOTAL(103,Data!B2:B6)', C1: 'SUBTOTAL(102,Data!B2:B6)' },
    outputs: ['A1', 'B1', 'C1'], expected: { A1: 3, B1: 3, C1: 1 },
  },
  source: [
    'Sub CountOrders()', 'Range("A1:B6").AutoFilter 1, "East"',
    'Worksheets("Dashboard").Range("A1").Value2 = WorksheetFunction.Subtotal(3, Range("B2:B6"))',
    'End Sub',
  ].join('\r\n'),
})
const selectedCells = buildVbaCase({
  ...baseline.find(item => item.id === 'B8-ordinary')!,
  entry: 'InspectCells', target: { button: 'Inspect cells' },
  input: { A2: 4, B2: 6, C2: -1, D2: -1 }, formulas: {},
  source: ['Sub InspectCells()', 'Range("C2").Value2 = ActiveCell.Value2',
    'Range("D2").Value2 = WorksheetFunction.Sum(Selection)', 'End Sub'].join('\r\n'),
})
const allRowInvoices = [...largeInvoices, [1001,250]] as const
const cases = [...ordinary, ...VBA_CASES.map(item => item.id), 'orders', 'arrange', 'labels', 'batch', 'table-ops', 'subtotal', 'criteria', 'dashboard', 'line-totals', 'order-counts', 'calculated-orders', 'multi-orders', 'invoice-orders', 'selected-cells', 'literal-precision',
  ...browserInvoices.map(scale => 'invoice-' + scale.join('-')),
  ...allRowInvoices.map(([size]) => 'invoice-all-' + size)]
void Promise.all([...ordinary.map(businessWorkbook), ...VBA_CASES.map(buildVbaCase), orders, rows, labels, batch, tableRows, subtotalTable, criteria, dashboard, lineTotals, orderCounts, calculatedOrders(), calculatedOrders(true), invoiceOrders(), selectedCells, literalBook(),
  ...browserInvoices.map(scale => invoiceOrders(scale)), ...allRowInvoices.map(scale => invoiceOrders(scale, false))]).then(async files => {
  const digests = new Map<string, string>()
  for (const [i, item] of VBA_CASES.entries()) {
    const digest = await crypto.subtle.digest('SHA-256', files[ordinary.length + i].slice())
    const hex = Array.from(new Uint8Array(digest), b => b.toString(16).padStart(2, '0')).join('')
    digests.set(item.id, hex)
    if (hex !== hashes[item.id as keyof typeof hashes]) throw new Error('Workbook changed ' + item.id)
  }
  // B11/F11 start from the same displayed dates in both systems. Their raw
  // serials are pinned separately, including the General cell in B11. Only
  // the F11 function in the 1904 workbook ends on another day: Excel does not
  // shift a returned Date, so the cell lands 1,462 days later.
  // A cell that took Excel's currency format shows $#,##0.00_);($#,##0.00).
  const money = (value: number) => {
    const text = '$' + Math.abs(value).toLocaleString('en-US', { minimumFractionDigits: 2, maximumFractionDigits: 2 })
    return value < 0 ? '(' + text + ')' : text + ' '
  }
  document.body.dataset.workflows = JSON.stringify(VBA_CASES.map(({ id, entry, target, input, expected, lines, dateCells, currencyCells }, i) => ({
    id, entry, target, lines, inputSha256: digests.get(id), chain: caseAction(VBA_CASES[i]) === 'chain',
    input: dateCells ? { ...input, A2: '2/29/2024', B2: '2/28/2024' } : input,
    expected: dateCells ? { ...expected, A2: '2/29/2024', B2: id === 'F11-system-1904' ? '3/2/2028' : '3/1/2024' }
      : { ...expected, ...Object.fromEntries((currencyCells ?? []).map(cell => [cell, money(expected[cell] as number)])) },
  })))
  const originals = files.map(bytes => bytes.slice())
  function Demo() {
    const [index, choose] = useState(0)
    const [copy, allow] = useState(true)
    const [notice, show] = useState(true)
    const [enabled, set] = useState(false)
    shown = cases[index]
    return <>
      <label>Workbook <select value={index} onChange={e => choose(Number(e.target.value))}>
        {cases.map((name,i) => <option key={name} value={i}>{name}</option>)}
      </select></label>
      <button onClick={() => allow(!copy)}>Toggle copy</button>
      <button onClick={() => show(!notice)}>Toggle notice</button>
      <button onClick={() => set(!enabled)}>{enabled ? 'Revoke' : 'Enable'}</button>
      <button onClick={() => {
        document.body.dataset.unchanged = String(originals.every((bytes, index) =>
          bytes.length === files[index].length && bytes.every((byte, i) => files[index][i] === byte)))
      }}>Compare bytes</button>
      <div style={{ height: 740, display: 'flex', flexDirection: 'column' }}>
        <OfficeFile title={cases[index] + ".xlsm"} data={files[index]} allowCopy={copy} macroNotice={notice} interactiveSheets allowMacroExecution={enabled}/>
      </div>
    </>
  }
  createRoot(document.getElementById('demo')!).render(<Demo/>)
})
