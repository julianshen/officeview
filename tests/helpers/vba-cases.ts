import JSZip from 'jszip'
import { asVariant } from '../../src/testdata/macro-fixtures'
import { buildXlsx, type XlsxCellSpec } from '../../src/testdata/ooxml-builders'
import { fixture, metadata } from './vba-fixture'

// D1–D9 and Stage E acceptance workbooks. Expected values were written from the
// plan and the VBA language rules before any implementation ran. Correct an
// expectation only with evidence about VBA, never to agree with the worker.

export type CellValue = string | number | boolean
export type Cells = Readonly<Record<string, CellValue>>
export interface VbaCase {
  /** Unique, e.g. `B1-code-a`. */
  id: string
  /** Inputs of one workflow count once for coverage. */
  workflow: `${'B' | 'F'}${number}`
  /** The procedure to select in module `Book`. */
  entry: string
  /** Sub: the button's accessible label. Function: the cell to select. */
  target: { button: string } | { cell: string }
  formulaAction?: 'direct' | 'chain'
  source: string
  /** Every populated cell of sheet `Data`. A formula cell holds its saved value. */
  input: Cells
  formulas: Readonly<Record<string, string>>
  /** Only the cells that the confirmed action changes. */
  changes: Cells
  /** Every populated cell afterwards, untouched controls included. */
  expected: Cells
  lines?: { name: string; outputs: readonly string[]; input: Cells; formulas: Readonly<Record<string, string>>; expected: Cells }
  date1904?: boolean
  dateCells?: readonly string[]
  /**
   * Saved General cells that the action writes a Currency to through Value.
   * Excel stores the amount rounded to cents and gives the cell its default
   * currency format, `$#,##0.00_);($#,##0.00)`.
   */
  currencyCells?: readonly string[]
  definedNames?: readonly (readonly [string, string])[]
}

/** Conditions shared by every case. Numbers compare exactly. */
export const CASE_CONTEXT = Object.freeze({ sheet: 'Data', module: 'Book', locale: 'en-US', defaultDateSystem: '1900', tolerance: 0 })

type Workflow = Pick<VbaCase, 'workflow' | 'entry' | 'target' | 'source' | 'formulaAction' | 'date1904' | 'dateCells' | 'currencyCells' | 'definedNames'> &
  { formulas?: VbaCase['formulas'] }
const lines = (...text: string[]) => text.join('\r\n') + '\r\n'
export function define(base: Workflow, name: string, input: Cells, changes: Cells): VbaCase {
  return Object.freeze({
    ...base, id: base.workflow + '-' + name, target: Object.freeze(base.target), formulas: Object.freeze({ ...base.formulas }),
    dateCells: base.dateCells ? Object.freeze([...base.dateCells]) : undefined,
    currencyCells: base.currencyCells ? Object.freeze([...base.currencyCells]) : undefined,
    definedNames: base.definedNames ? Object.freeze(base.definedNames.map(pair => Object.freeze([...pair] as const))) : undefined,
    input: Object.freeze(input), changes: Object.freeze(changes), expected: Object.freeze({ ...input, ...changes }),
  })
}

const shipping: Workflow = {
  workflow: 'B1', entry: 'ShipOrder', target: { button: 'Ship order' },
  source: lines(
    'Sub ShipOrder()',
    'Dim code As String',
    'code = Range("A2").Value',
    'Select Case code',
    'Case "A", "B"',
    'Range("B2").Value = "Ground"',
    'Case Else',
    'Range("B2").Value = "Review"',
    'End Select',
    'End Sub',
  ),
}
const order = (code: string): Cells => ({ A1: 'Product', B1: 'Shipping', C1: 'Quantity', A2: code, B2: 'Pending', C2: 12 })

// The overlap makes order observable: 100 is in the range and equals the later
// literal. The helper counts how often the selector is evaluated.
const reconciliation: Workflow = {
  workflow: 'B2', entry: 'Reconcile', target: { button: 'Reconcile' },
  source: lines(
    'Sub Reconcile()',
    'Select Case Amount()',
    'Case 90 To 110',
    'Range("B2").Value = "Range"',
    'Case 100',
    'Range("B2").Value = "Exact"',
    'Case Is > 110',
    'Range("B2").Value = "Over"',
    'Case Else',
    'Range("B2").Value = "Under"',
    'End Select',
    'End Sub',
    'Function Amount() As Double',
    'Range("C2").Value = Range("C2").Value + 1',
    'Amount = Range("A2").Value',
    'End Function',
  ),
}
const ledger = (amount: number): Cells => ({ A1: 'Amount', B1: 'Result', C1: 'Reads', D1: 'Batch', A2: amount, B2: 'Open', C2: 4, D2: 71 })

// Column C is written after the inner End Select, inside the outer selection.
// E2 is the loop counter after the loop: the row of an early exit, else 7.
const batch: Workflow = {
  workflow: 'B3', entry: 'Pack', target: { button: 'Pack batch' },
  source: lines(
    'Sub Pack()',
    'Dim i As Long',
    'Dim n As Long',
    'Dim s As String',
    'For i = 2 To 6',
    'Select Case i',
    'Case 2 To 6',
    's = Cells(i, 1).Value',
    'Select Case s',
    'Case "ship"',
    'n = n + 1',
    'Cells(i, 2).Value = "Done"',
    'Case "stop"',
    'Exit For',
    'End Select',
    'Cells(i, 3).Value = i',
    'End Select',
    'Next i',
    'Range("D2").Value = n',
    'Range("E2").Value = i',
    'End Sub',
  ),
}
const queue = (...actions: [string, string, string, string, string]): Cells => ({
  A1: 'Action', B1: 'State', C1: 'Row', D1: 'Packed', E1: 'Last',
  ...Object.fromEntries(actions.flatMap((action, i) => [['A' + (i + 2), action], ['B' + (i + 2), 'Open'], ['C' + (i + 2), 0]])),
  D2: 99, E2: 99,
})

// Saved values are deliberately wrong, so an unchanged cell cannot pass as a
// calculated one. C2 depends on the result and must keep its stale value.
const discount: Workflow = {
  workflow: 'F1', entry: 'TierDiscount', target: { cell: 'B2' }, formulas: { B2: 'TierDiscount(A2)', C2: 'A2*B2' },
  source: lines(
    'Function TierDiscount(ByVal qty As Double) As Double',
    'Select Case qty',
    'Case Is < 10',
    'TierDiscount = 0',
    'Case 10 To 19',
    'TierDiscount = 0.05',
    'Case Else',
    'TierDiscount = 0.1',
    'End Select',
    'End Function',
  ),
}
const quantity = (qty: number): Cells => ({ A1: 'Quantity', B1: 'Discount', C1: 'Rebate', A2: qty, B2: -1, C2: -50 })

const classifier: Workflow = {
  workflow: 'F2', entry: 'RiskBand', target: { cell: 'B2' }, formulas: { B2: 'RiskBand(A2)', C2: 'LEN(B2)' },
  source: lines(
    'Function RiskBand(ByVal score As Double) As String',
    'RiskBand = "Unrated"',
    'Select Case score',
    'Case 1, 2, 3',
    'RiskBand = "Low"',
    'Case 4 To 6',
    'RiskBand = "Medium"',
    'End Select',
    'End Function',
  ),
}
const score = (value: number): Cells => ({ A1: 'Score', B1: 'Band', C1: 'Total', A2: value, B2: 'Stale', C2: 99 })

// The left operand `ok` must survive a helper with its own selection. The text
// "True" is both an input and a result, and neither may become a Boolean.
const approval: Workflow = {
  workflow: 'F3', entry: 'Approval', target: { cell: 'C2' }, formulas: { C2: 'Approval(A2,B2)' },
  source: lines(
    'Function Approval(ByVal ok As Boolean, ByVal code As String) As String',
    'Select Case ok = Known(code)',
    'Case False',
    'Approval = "Mismatch"',
    'Case True',
    'If Known(code) Then',
    'Approval = "True"',
    'Else',
    'Approval = "False"',
    'End If',
    'End Select',
    'End Function',
    'Function Known(ByVal code As String) As Boolean',
    'Select Case code',
    'Case "True"',
    'Known = True',
    'End Select',
    'End Function',
  ),
}
const request = (ok: boolean, code: string): Cells => ({ A1: 'Approved', B1: 'Code', C1: 'Status', D1: 'Batch', A2: ok, B2: code, C2: 'Stale', D2: true })

const invoice: Workflow = {
  workflow: 'B4', entry: 'InvoiceTax', target: { button: 'Invoice tax' }, currencyCells: ['C2', 'D2', 'E2'],
  source: lines(
    'Sub InvoiceTax()',
    'Dim price As Currency',
    'Dim qty As Currency',
    'Dim net As Currency',
    'Dim rate As Currency',
    'Dim tax As Currency',
    'Dim total As Currency',
    'price = CCur(Range("A2").Value)',
    'qty = CCur(Range("B2").Value)',
    'net = price * qty',
    'If net >= 1000@ Then',
    'rate = 0.1@',
    'Else',
    'rate = 0.07@',
    'End If',
    'tax = Round(net * rate, 2)',
    'total = net + tax + 15',
    'Range("C2").Value = tax',
    'Range("D2").Value = total',
    'Range("E2").Value = total - 50@',
    'End Sub',
  ),
}
const invoiceInput = (price: number, qty: number): Cells => ({ A2: price, B2: qty, C2: -1, D2: -1, E2: -1, F2: 7 })

const fee: Workflow = {
  workflow: 'F4', entry: 'InvoiceFee', target: { cell: 'B2' }, formulas: { B2: 'InvoiceFee(A2)', C2: 'A2+B2' },
  source: lines(
    'Function InvoiceFee(ByVal qty As Double) As Currency',
    'Dim units As Currency',
    'Dim fee As Currency',
    'units = CCur(qty)',
    'fee = Round(units * 0.125@, 2)',
    'If Abs(units) >= 10@ Then',
    'fee = fee - 1',
    'End If',
    'InvoiceFee = fee',
    'End Function',
  ),
}
const feeInput = (qty: number): Cells => ({ A2: qty, B2: -1, C2: -99, D2: 5 })

const quote: Workflow = {
  workflow: 'B5', entry: 'Quote', target: { button: 'Quote' }, formulas: { E2: 'A2*2' }, currencyCells: ['B2', 'C2', 'D2'],
  source: lines(
    'Sub Quote()',
    'Dim a As Currency',
    'a = CCur(Range("A2").Value)',
    'Range("B2").Value = Total(a)',
    'Range("C2").Value = Total(a, 0.2@)',
    'Range("D2").Value = Total(a, 0.2@, 3)',
    'End Sub',
    'Private Function Total(ByVal a As Currency, Optional ByVal r As Variant, Optional ByVal n As Long = 2, Optional ByVal k As Variant = -2) As Currency',
    'Dim d As Currency',
    'If IsMissing(r) Then',
    'd = 0.1@',
    'Else',
    'd = CCur(r)',
    'End If',
    'Total = (a - a * d) * n + CCur(k)',
    'End Function',
  ),
}
const quoteInput = (amount: number): Cells => ({ A2: amount, B2: -1, C2: -1, D2: -1, E2: -99, F2: 7 })

const feeSource = lines(
  'Function Fee(ByVal qty As Double, Optional ByVal pct As Variant) As Variant',
  'Dim rate As Variant',
  'Dim net As Currency',
  'rate = Band(qty)',
  'If IsEmpty(rate) Then',
  'rate = 0.5@',
  'End If',
  'If IsMissing(pct) Then',
  'pct = 10',
  'End If',
  'net = Round(CCur(qty) * CCur(rate), 2)',
  'Fee = net + Round(net * CCur(pct) * 0.01@, 2)',
  'End Function',
  'Private Function Band(ByVal q As Double) As Variant',
  'If q >= 10 Then',
  'Band = 0.4@',
  'End If',
  'End Function',
)
const feeOmitted: Workflow = {
  workflow: 'F5', entry: 'Fee', target: { cell: 'C2' }, formulas: { C2: 'Fee(A2)', D2: 'C2*2' }, source: feeSource,
}
const feeSupplied: Workflow = {
  workflow: 'F5', entry: 'Fee', target: { cell: 'C2' }, formulas: { C2: 'Fee(A2,B2)', D2: 'C2*2' }, source: feeSource,
}
const optionalFeeInput = (qty: number, pct: number): Cells => ({ A2: qty, B2: pct, C2: -1, D2: -99, E2: 5 })

const payment: Workflow = {
  workflow: 'B6', entry: 'Allocate', target: { button: 'Allocate payment' }, formulas: { E2: 'C2+D2' }, currencyCells: ['C2', 'D2'],
  source: lines(
    'Sub Allocate()',
    'Dim balance As Currency',
    'Dim paid As Currency',
    'balance = CCur(Cells(2,1).Value)',
    'Call ApplyCap(balance, paid, CCur(Cells(2,2).Value))',
    'Cells(2,3).Value = balance',
    'Cells(2,4).Value = paid',
    'End Sub',
    'Private Sub ApplyCap(ByRef due As Currency, applied As Currency, ByVal cap As Currency)',
    'If due < cap Then',
    'applied = due',
    'Else',
    'applied = cap',
    'End If',
    'due = due - applied',
    'End Sub',
  ),
}
const paymentInput = (amount: number, cap: number): Cells => ({ A2: amount, B2: cap, C2: -1, D2: -1, E2: -99, F2: 7 })

const settlement: Workflow = {
  workflow: 'F6', entry: 'Settlement', target: { cell: 'B2' }, formulas: { B2: 'Settlement(A2)', C2: 'B2*2' },
  source: lines(
    'Function Settlement(ByVal gross As Currency) As Currency',
    'Dim fee As Currency',
    'Dim ok As Boolean',
    'ok = Compute(gross, fee)',
    'If ok Then',
    'Settlement = gross - fee',
    'Else',
    'Settlement = gross',
    'End If',
    'End Function',
    'Private Function Compute(ByVal n As Currency, ByRef cost As Currency) As Boolean',
    'cost = Round(n * 0.025@, 2)',
    'Compute = n > 0@',
    'End Function',
  ),
}
const settlementInput = (amount: number): Cells => ({ A2: amount, B2: -1, C2: -99, D2: 3 })

// Load the whole batch before computing net receipts so overlapping array
// slots would corrupt an earlier row. D2 keeps its saved total.
const receipts: Workflow = {
  workflow: 'B7', entry: 'NetReceipts', target: { button: 'Net receipts' }, formulas: { D2: 'C2+C3+C4' }, currencyCells: ['C2', 'C3', 'C4'],
  source: lines(
    'Sub NetReceipts()',
    'Dim cash(-1 To 1, 1 To 2) As Currency',
    'Dim i As Long',
    'Dim j As Long',
    'For i = LBound(cash) To UBound(cash)',
    'For j = LBound(cash, 2) To UBound(cash, 2)',
    'cash(i, j) = CCur(Cells(i + 3, j).Value)',
    'Next j',
    'Next i',
    'For i = LBound(cash, 1) To UBound(cash, 1)',
    'Cells(i + 3, 3).Value = cash(i, 1) - cash(i, 2)',
    'Next i',
    'End Sub',
  ),
}
const receiptsInput = (sales: [number, number, number], refunds: [number, number, number]): Cells => ({
  A1: 'Sales', B1: 'Refunds', C1: 'Net', D1: 'Total', E1: 'Batch',
  A2: sales[0], B2: refunds[0], C2: -1, D2: -99, E2: 7,
  A3: sales[1], B3: refunds[1], C3: -1,
  A4: sales[2], B4: refunds[2], C4: -1,
})

// The highest qualifying tier sets the price for every unit in the order.
const tierPrice: Workflow = {
  workflow: 'F7', entry: 'VolumePrice', target: { cell: 'B2' }, formulas: { B2: 'VolumePrice(A2)', C2: 'B2+5' },
  source: lines(
    'Function VolumePrice(ByVal qty As Long) As Currency',
    'Dim minimum(1 To 3) As Long',
    'Dim unitPrice(1 To 3) As Currency',
    'Dim i As Long',
    'minimum(1) = 1',
    'minimum(2) = 10',
    'minimum(3) = 50',
    'unitPrice(1) = 2.5@',
    'unitPrice(2) = 2.3@',
    'unitPrice(3) = 2.1@',
    'For i = LBound(minimum) To UBound(minimum)',
    'If qty >= minimum(i) Then',
    'VolumePrice = qty * unitPrice(i)',
    'End If',
    'Next i',
    'End Function',
  ),
}
const tierInput = (qty: number): Cells => ({
  A1: 'Units', B1: 'Subtotal', C1: 'With shipping', A2: qty, B2: -1, C2: -99,
})

const deposits: Workflow = {
  workflow: 'B8', entry: 'DepositTotal', target: { button: 'Total deposits' }, formulas: { D2: 'C2*2' },
  source: lines(
    'Sub DepositTotal()',
    'Dim cell As Range',
    'Dim total As Currency',
    'With Worksheets("Data")',
    'For Each cell In .Range("A2:A4")',
    'total = total + CCur(cell.Value2)',
    'Next cell',
    '.Range("C2").Value2 = total',
    'End With',
    'End Sub',
  ),
}
const depositsInput = (amounts: [number, number, number]): Cells => ({
  A1: 'Deposit', C1: 'Total', D1: 'Double',
  A2: amounts[0], A3: amounts[1], A4: amounts[2], C2: -1, D2: -99, E2: 7,
})

const basket: Workflow = {
  workflow: 'F8', entry: 'BasketTotal', target: { cell: 'B2' }, formulas: { B2: 'BasketTotal(A2)', C2: 'B2+5' },
  source: lines(
    'Function BasketTotal(ByVal qty As Long) As Currency',
    'Dim amounts(1 To 3) As Long',
    'Dim item As Variant',
    'Dim total As Currency',
    'amounts(1) = 5',
    'amounts(2) = 10',
    'amounts(3) = 20',
    'For Each item In amounts',
    'total = total + qty * item',
    'Next item',
    'BasketTotal = total',
    'End Function',
  ),
}
const basketInput = (qty: number): Cells => ({
  A1: 'Sets', B1: 'Total', C1: 'With tax', A2: qty, B2: -1, C2: -99,
})

const transactions: Workflow = {
  workflow: 'B9', entry: 'Process', target: { button: 'Process batch' }, formulas: { E2: 'C2*2' },
  source: lines(
    'Sub Process()',
    'Dim amounts() As Currency',
    'Dim n As Long',
    'Dim i As Long',
    'Dim total As Currency',
    'n = Cells(2, 1).Value',
    'If n > 0 Then',
    'ReDim amounts(1 To n)',
    'For i = 1 To n',
    'amounts(i) = CCur(Cells(i + 2, 1).Value)',
    'Next i',
    'End If',
    'ReDim Preserve amounts(1 To n + 1)',
    'For i = 1 To n',
    'total = total + amounts(i)',
    'Next i',
    'amounts(n + 1) = total',
    'Range("C2").Value2 = amounts(n + 1)',
    'Range("D2").Value = UBound(amounts)',
    'Erase amounts',
    'End Sub',
  ),
}
const transactionsInput = (amounts: readonly number[]): Cells => ({
  A1: 'Amount', C1: 'Total', D1: 'Rows including total', E1: 'Double',
  A2: amounts.length, ...Object.fromEntries(amounts.map((value, index) => ['A' + (index + 3), value])),
  C2: -1, D2: -1, E2: -99, F2: 7,
})

const table: Workflow = {
  workflow: 'F9', entry: 'TableTotal', target: { cell: 'B2' }, formulas: { B2: 'TableTotal(A2)', C2: 'B2+5' },
  source: lines(
    'Function TableTotal(ByVal qty As Long) As Currency',
    'Dim t() As Currency',
    'Dim i As Long',
    'Dim total As Currency',
    'If qty > 0 Then',
    'ReDim t(1 To 2, 1 To qty)',
    'For i = 1 To qty',
    't(1, i) = 2.5@',
    't(2, i) = 0.5@',
    'Next i',
    'End If',
    'ReDim Preserve t(1 To 2, 1 To qty + 1)',
    't(1, qty + 1) = 10@',
    't(2, qty + 1) = 1@',
    'For i = 1 To qty + 1',
    'total = total + t(1, i) + t(2, i)',
    'Next i',
    'Erase t',
    'TableTotal = total',
    'End Function',
  ),
}
const tableInput = (qty: number): Cells => ({
  A1: 'Sets', B1: 'Total', C1: 'With tax', A2: qty, B2: -1, C2: -99,
})

const dueDate: Workflow = {
  workflow: 'B10', entry: 'DueDate', target: { button: 'Due date' }, formulas: { G2: 'D2*2' },
  source: lines(
    'Sub DueDate()',
    'Dim y As Long',
    'Dim m As Long',
    'Dim d As Long',
    'Dim due As Date',
    'y = Cells(2, 1).Value',
    'm = Cells(2, 2).Value',
    'd = Cells(2, 3).Value',
    'due = DateAdd("m", 1, DateSerial(y, m, d))',
    'Range("D2").Value = Year(due)',
    'Range("E2").Value = Month(due)',
    'Range("F2").Value = Day(due)',
    'End Sub',
  ),
}
const dueDateInput = (year: number, month: number, day: number): Cells => ({
  A1: 'Year', B1: 'Month', C1: 'Day', D1: 'Due year', E1: 'Due month', F1: 'Due day', G1: 'Double', H1: 'Batch',
  A2: year, B2: month, C2: day, D2: -1, E2: -1, F2: -1, G2: -99, H2: 7,
})

const aging: Workflow = {
  workflow: 'F10', entry: 'AgeDays', target: { cell: 'G2' },
  formulas: { G2: 'AgeDays(A2,B2,C2,D2,E2,F2)', H2: 'G2*2' },
  source: lines(
    'Function AgeDays(ByVal y1 As Long, ByVal m1 As Long, ByVal d1 As Long, ByVal y2 As Long, ByVal m2 As Long, ByVal d2 As Long) As Long',
    'AgeDays = DateDiff("d", DateSerial(y1, m1, d1), DateSerial(y2, m2, d2))',
    'End Function',
  ),
}
const agingInput = (y1: number, m1: number, d1: number, y2: number, m2: number, d2: number): Cells => ({
  A1: 'Start year', B1: 'Start month', C1: 'Start day', D1: 'End year', E1: 'End month', F1: 'End day',
  G1: 'Age', H1: 'Double', I1: 'Batch',
  A2: y1, B2: m1, C2: d1, D2: y2, E2: m2, F2: d2, G2: -1, H2: -99, I2: 7,
})

const tomorrowSource = lines(
  'Sub Tomorrow()',
  'Dim d As Date',
  'd = Range("A2").Value',
  'Range("B2").Value = DateAdd("d", 1, d)',
  'Range("C2").Value2 = Range("A2").Value2',
  'End Sub',
)
const tomorrow1900: Workflow = {
  workflow: 'B11', entry: 'Tomorrow', target: { button: 'Tomorrow' }, formulas: { D2: 'B2+1' },
  dateCells: ['A2', 'B2'], source: tomorrowSource,
}
const tomorrow1904: Workflow = { ...tomorrow1900, date1904: true }
const tomorrowInput = (serial: number): Cells => ({
  A1: 'Date', B1: 'Tomorrow', C1: 'Raw serial', D1: 'Double',
  A2: serial, B2: serial - 1, C2: -1, D2: -99, E2: 7,
})

const tomorrowValueSource = lines(
  'Function Tomorrow(ByVal startDay As Date) As Date',
  'Tomorrow = DateAdd("d", 1, startDay)',
  'End Function',
)
const tomorrowValue1900: Workflow = {
  workflow: 'F11', entry: 'Tomorrow', target: { cell: 'B2' },
  formulas: { B2: 'Tomorrow(A2)', C2: 'B2+1' }, dateCells: ['A2', 'B2'], source: tomorrowValueSource,
}
const tomorrowValue1904: Workflow = { ...tomorrowValue1900, date1904: true }
const tomorrowValueInput = (serial: number): Cells => ({
  A1: 'Date', B1: 'Tomorrow', C1: 'Double',
  A2: serial, B2: serial - 1, C2: -99, D2: 7,
})

const collect: Workflow = {
  workflow: 'B12', entry: 'Collect', target: { button: 'Collect deposits' }, formulas: { D2: 'B2*2' },
  source: lines(
    'Sub Collect()',
    'Dim q As New Collection',
    'Dim v As Variant',
    'Dim total As Currency',
    'q.Add CCur(Cells(2, 1).Value), "first"',
    'q.Add CCur(Cells(3, 1).Value), "second"',
    'q.Add CCur(Cells(4, 1).Value), "third"',
    'q.Remove "second"',
    'For Each v In q',
    'total = total + CCur(v)',
    'Next v',
    'Range("B2").Value2 = total',
    'Range("C2").Value = q.Count',
    'Set q = Nothing',
    'End Sub',
  ),
}
const collectInput = (amounts: [number, number, number]): Cells => ({
  A1: 'Deposit', B1: 'Total', C1: 'Entries', D1: 'Double',
  A2: amounts[0], A3: amounts[1], A4: amounts[2], B2: -1, C2: -1, D2: -99, E2: 7,
})

const basketMath: Workflow = {
  workflow: 'F12', entry: 'BasketMath', target: { cell: 'B2' },
  formulas: { B2: 'BasketMath(A2)', C2: 'B2+5' },
  source: lines(
    'Function BasketMath(ByVal amount As Long) As Long',
    'Dim q As Collection',
    'Set q = New Collection',
    'Call q.Add(amount, "base")',
    'Call q.Add(amount + 10, "extra")',
    'Call q.Add(amount + 100, "fees")',
    'BasketMath = q.Item("base") + q(2) + q.Item("fees")',
    'Set q = Nothing',
    'End Function',
  ),
}
const basketMathInput = (amount: number): Cells => ({
  A1: 'Amount', B1: 'Total', C1: 'With tax',
  A2: amount, B2: -1, C2: -99, D2: 7,
})

const scaledRows: Workflow = {
  workflow: 'B13', entry: 'ScaleRows', target: { button: 'Scale rows' }, formulas: { E2: 'D2*2' },
  source: lines(
    'Sub ScaleRows()',
    'Dim data() As Variant',
    'Dim r As Long',
    'data = Range("A2:B4").Value2',
    'For r = 1 To 3',
    'data(r, 2) = data(r, 1) * data(r, 2)',
    'Next r',
    'Range("C2:D4").Value2 = data',
    'End Sub',
  ),
}
const scaledRowsInput = (prices: [number, number, number], qtys: [number, number, number]): Cells => ({
  A1: 'Unit price', B1: 'Qty', C1: 'Price', D1: 'Line total', E1: 'Double', F1: 'Batch',
  A2: prices[0], B2: qtys[0], A3: prices[1], B3: qtys[1], A4: prices[2], B4: qtys[2],
  C2: -1, D2: -1, E2: -99, F2: 7,
})

const feeChain: Workflow = {
  workflow: 'F13', entry: 'AddFee', target: { cell: 'E2' },
  formulas: { C2: 'A2*B2', D2: 'AddFee(C2)', E2: 'SUM(C2:D2)', G2: 'E2*2' },
  source: lines(
    'Function AddFee(ByVal amount As Double) As Double',
    'AddFee = amount / 10',
    'End Function',
  ),
}
const feeChainInput = (units: number, price: number): Cells => ({
  A1: 'Units', B1: 'Price', C1: 'Subtotal', D1: 'Fee', E1: 'Total', F1: 'Batch',
  A2: units, B2: price, C2: -1, D2: -1, E2: -1, F2: 7, G2: -99,
})

const balanceDue: Workflow = {
  workflow: 'B14', entry: 'Balance', target: { button: 'Balance deposits' }, formulas: { C2: 'B2*2' },
  definedNames: [['Deposits', 'Data!$A$2:$A$4'], ['BalanceDue', 'Data!$B$2']],
  source: lines(
    'Sub Balance()',
    'Dim cell As Range',
    'Dim total As Currency',
    'For Each cell In Range("Deposits")',
    'total = total + CCur(cell.Value2)',
    'Next cell',
    'Range("BalanceDue").Value2 = total',
    'End Sub',
  ),
}
const balanceInput = (amounts: [number, number, number]): Cells => ({
  A1: 'Deposit', B1: 'Balance due', C1: 'Double', D1: 'Batch',
  A2: amounts[0], A3: amounts[1], A4: amounts[2], B2: -1, C2: -99, D2: 7,
})

const namedFee: Workflow = {
  workflow: 'F14', entry: 'Fee', target: { cell: 'D2' },
  formulas: { B2: 'SUM(Deposits)', C2: 'Fee(B2,FeeRate)', D2: 'B2+C2', E2: 'D2*2' },
  definedNames: [['Deposits', 'Data!$A$2:$A$4'], ['FeeRate', 'Data!$G$2']],
  source: lines(
    'Function Fee(ByVal amount As Currency, ByVal rate As Currency) As Currency',
    'Fee = Round(amount * rate, 2)',
    'End Function',
  ),
}
const namedFeeInput = (amounts: [number, number, number], rate: number): Cells => ({
  A1: 'Deposit', B1: 'Deposits sum', C1: 'Fee', D1: 'Total due', E1: 'Double', F1: 'Batch', G1: 'Fee rate',
  A2: amounts[0], A3: amounts[1], A4: amounts[2], B2: -1, C2: -1, D2: -1, E2: -99, F2: 7, G2: rate,
})

const reconcileBatch: Workflow = {
  workflow: 'B15', entry: 'PostBatch', target: { button: 'Post batch' },
  formulas: { F2: 'C2*2' },
  source: lines(
    'Sub PostBatch()',
    'Dim n As Long',
    'Dim cell As Range',
    'Dim total As Currency',
    'n = Range("A1").CurrentRegion.Rows.Count - 1',
    'If n > 0 Then',
    'For Each cell In Range("A1").Offset(1, 0).Resize(n, 1)',
    'total = total + CCur(cell.Value2)',
    'Next cell',
    'End If',
    'Range("C2").Value2 = total',
    'Range("D2").Value2 = n',
    'Range("E2").Value2 = ActiveSheet.UsedRange.Columns.Count',
    'End Sub',
  ),
}
const batchRows = (rows: Cells): Cells => ({ A1: 'Receipts', ...rows, C2: -1, D2: -1, E2: -1, F2: -99, G2: 7 })

const netDeposits: Workflow = {
  workflow: 'F15', entry: 'NetDeposits', target: { cell: 'C2' },
  formulas: { C2: 'NetDeposits(A2:A4,B2)', D2: 'C2*2' },
  source: lines(
    'Function NetDeposits(ByVal items As Range, ByVal fee As Currency) As Currency',
    'Dim cell As Range',
    'Dim total As Currency',
    'For Each cell In items',
    'total = total + CCur(cell.Value2)',
    'Next cell',
    'NetDeposits = total - fee',
    'End Function',
  ),
}
const netDepositsInput = (amounts: [number, number, number], fee: number): Cells => ({
  A1: 'Deposit', B1: 'Fee', C1: 'Net', D1: 'Double', E1: 'Batch',
  A2: amounts[0], A3: amounts[1], A4: amounts[2], B2: fee, C2: -1, D2: -99, E2: 7,
})

const crossSheetInvoice: Workflow = {
  workflow: 'F16', entry: 'LineTotal', target: { cell: 'D2' },
  formulas: { C2: "LineTotal('Order Lines'!A2:A3)", D2: 'C2+B2', E2: 'D2*2' },
  source: lines(
    'Function LineTotal(ByVal amounts As Range) As Currency',
    'Dim item As Range',
    'Dim total As Currency',
    'For Each item In amounts',
    'total = total + CCur(item.Value2)',
    'Next item',
    'LineTotal = total',
    'End Function',
  ),
}
function invoiceCase(name: string, price: number, second: number, shipping: number,
  firstLine: number, secondLine: number, subtotal: number, due: number): VbaCase {
  const input = Object.freeze({ A2: -2, A3: -3, B2: 2, B3: 3, C2: -99 })
  return Object.freeze({
    ...define(crossSheetInvoice, name, { A2: price, A3: second, B2: shipping, C2: -1, D2: -1, E2: -99, F2: 7 }, { C2: subtotal, D2: due }),
    lines: Object.freeze({
      name: 'Order Lines', outputs: Object.freeze(['A2', 'A3']), input, expected: Object.freeze({ ...input, A2: firstLine, A3: secondLine }),
      formulas: Object.freeze({ A2: 'Data!$A$2*B2', A3: 'Data!A3*B3', C2: 'A2+A3' }),
    }),
  })
}

const postOrders: Workflow = {
  workflow: 'B16', entry: 'PostOrders', target: { button: 'Post orders' },
  formulas: { E2: 'D2*2' },
  source: lines(
    'Sub PostOrders()',
    'With Worksheets("Data")',
    '.ListObjects("Orders").ListColumns("Posted").DataBodyRange.Value2 = .ListObjects("Orders").ListColumns("Amount").DataBodyRange.Value2',
    'Range("D2").Value = .ListObjects("Orders").DataBodyRange.Rows.Count',
    'End With',
    'End Sub',
  ),
}
const netOrders: Workflow = {
  workflow: 'F17', entry: 'NetOrders', target: { cell: 'C2' },
  formulas: { C2: 'NetOrders(Orders[Amount],D2)', E2: 'C2*2' },
  source: lines(
    'Function NetOrders(ByVal items As Range, ByVal fee As Currency) As Currency',
    'Dim item As Range',
    'Dim total As Currency',
    'For Each item In items',
    'total = total + CCur(item.Value2)',
    'Next item',
    'NetOrders = total - fee',
    'End Function',
  ),
}
const orderRows = (A2: number, A3: number, A4: number, D2 = -1) =>
  ({ A1: 'Amount', B1: 'Posted', A2, A3, A4, B2: -1, B3: -1, B4: -1, C2: -1, D2, E2: -99, F2: 7 })

const dispatchOrder: Workflow = {
  workflow: 'B17', entry: 'DispatchOrder', target: { button: 'Dispatch order' },
  formulas: { F2: 'D2*2' },
  source: lines(
    'Sub DispatchOrder()',
    'Range("E2").Value = Range("A1048576").End(xlUp).Row',
    'With Range("A2:A5").Find(Range("C2").Value2, Range("A5"), xlValues, xlWhole, xlByRows, xlNext, False, False, False)',
    'Range("D2").Value = .Row',
    '.Offset(0, 1).Value = "Sent"',
    'End With',
    'End Sub',
  ),
}
const dispatchRows = (C2: string, A5?: string) => ({
  A2: 'AX', A3: 'BY', A4: 'CZ', ...(A5 ? { A5 } : {}), B2: 'Hold', B3: 'Hold', B4: 'Hold', B5: 'Hold',
  C2, D2: -1, E2: -1, F2: -99, G2: 7,
})
const rankedAward: Workflow = {
  workflow: 'F18', entry: 'Award', target: { cell: 'F2' },
  formulas: { D2: 'MATCH(C2,A2:A5,0)', E2: 'VLOOKUP(C2,A2:B5,2,FALSE)', F2: 'Award(D2,E2)', G2: 'F2*2' },
  source: lines(
    'Function Award(ByVal position As Long, ByVal amount As Currency) As Currency',
    'Award = amount',
    'If position = 1 Then',
    'Award = amount + 10@',
    'End If',
    'End Function',
  ),
}
const awards = (C2: number, A5 = 17) => ({
  A2: 31, A3: 10, A4: 0, A5, B2: 100, B3: 25.5, B4: 0, B5: 500, C2, D2: -1, E2: -1, F2: -1, G2: -99, H2: 7,
})

const priceLookup: Workflow = {
  workflow: 'B18', entry: 'LookupPrice', target: { button: 'Lookup price' }, formulas: { F2: 'D2*2' },
  source: lines(
    'Sub LookupPrice()',
    'Dim pos As Long',
    'pos = WorksheetFunction.Match(Range("C2").Value2, Range("A2:A5"), 0)',
    'Range("D2").Value = pos',
    'Range("E2").Value2 = WorksheetFunction.VLookup(Range("C2").Value2, Range("A2:B5"), 2, False)',
    'End Sub',
  ),
}
const priceLookupInput = (skus: [string, string, string, string], prices: [number, number, number, number], key: string): Cells => ({
  A1: 'SKU', B1: 'Price', C1: 'Lookup key', D1: 'Position', E1: 'Price found', F1: 'Double', G1: 'Batch',
  A2: skus[0], A3: skus[1], A4: skus[2], A5: skus[3],
  B2: prices[0], B3: prices[1], B4: prices[2], B5: prices[3],
  C2: key, D2: -1, E2: -1, F2: -99, G2: 7,
})

const rankedLookup: Workflow = { ...rankedAward, workflow: 'F19' }
const rankedLookupInput = (...args: Parameters<typeof priceLookupInput>): Cells => ({
  ...priceLookupInput(...args), F1: 'Award', G1: 'Double', H1: 'Batch', F2: -1, G2: -99, H2: 7,
})

const aggregateButton: Workflow = {
  workflow: 'B19', entry: 'PostTotals', target: { button: 'Post totals' }, formulas: { I2: 'E2*2' },
  source: lines(
    'Sub PostTotals()',
    'Range("E2").Value2 = WorksheetFunction.SumIf(Range("A2:A5"), Range("D2").Value2, Range("B2:B5"))',
    'Range("F2").Value2 = WorksheetFunction.CountIf(Range("A2:A5"), Range("D2").Value2)',
    'Range("G2").Value2 = WorksheetFunction.SumIfs(Range("B2:B5"), Range("A2:A5"), Range("D2").Value2, Range("C2:C5"), "Paid", Range("B2:B5"), ">0")',
    'Range("H2").Value2 = WorksheetFunction.CountIfs(Range("A2:A5"), Range("D2").Value2, Range("C2:C5"), "Paid", Range("B2:B5"), ">0")',
    'End Sub',
  ),
}
const aggregateInput = (regions: [string, string, string, string], amounts: [number, number, number, number],
  statuses: [string, string, string, string], key: string): Cells => ({
  A1: 'Region', B1: 'Amount', C1: 'Status', D1: 'Region key', E1: 'Region sum', F1: 'Region count',
  G1: 'Paid positive sum', H1: 'Paid positive count', I1: 'Double', J1: 'Batch',
  A2: regions[0], A3: regions[1], A4: regions[2], A5: regions[3],
  B2: amounts[0], B3: amounts[1], B4: amounts[2], B5: amounts[3],
  C2: statuses[0], C3: statuses[1], C4: statuses[2], C5: statuses[3],
  D2: key, E2: -1, F2: -1, G2: -1, H2: -1, I2: -99, J2: 7,
})

const aggregateChain: Workflow = {
  workflow: 'F20', entry: 'NetOf', target: { cell: 'I2' },
  formulas: {
    E2: 'SUMIF(A2:A5,D2,B2:B5)', F2: 'COUNTIF(A2:A5,D2)',
    G2: 'SUMIFS(B2:B5,A2:A5,D2,C2:C5,"Paid",B2:B5,">0")',
    H2: 'COUNTIFS(A2:A5,D2,C2:C5,"Paid",B2:B5,">0")',
    I2: 'NetOf(E2,F2,G2,H2)', J2: 'I2*2',
  },
  source: lines(
    'Function NetOf(ByVal total As Currency, ByVal records As Long, ByVal paid As Currency, ByVal settled As Long) As Currency',
    'NetOf = total - paid + (records - settled)',
    'End Function',
  ),
}
const aggregateChainInput = (regions: [string, string, string, string], amounts: [number, number, number, number],
  statuses: [string, string, string, string], key: string): Cells => ({
  ...aggregateInput(regions, amounts, statuses, key),
  I1: 'Net', J1: 'Double', K1: 'Batch', I2: -1, J2: -99, K2: 7,
})

const statisticsButton: Workflow = {
  workflow: 'B20', entry: 'PostAverages', target: { button: 'Post averages' }, formulas: { I2: 'E2*2' },
  source: lines(
    'Sub PostAverages()',
    'Range("E2").Value2 = WorksheetFunction.AverageIf(Range("A2:A5"), Range("D2").Value2, Range("B2:B5"))',
    'Range("F2").Value2 = WorksheetFunction.AverageIfs(Range("B2:B5"), Range("A2:A5"), Range("D2").Value2, Range("C2:C5"), "Paid", Range("B2:B5"), ">0")',
    'Range("G2").Value2 = WorksheetFunction.MinIfs(Range("B2:B5"), Range("A2:A5"), Range("D2").Value2, Range("C2:C5"), "Paid")',
    'Range("H2").Value2 = WorksheetFunction.MaxIfs(Range("B2:B5"), Range("A2:A5"), Range("D2").Value2)',
    'End Sub',
  ),
}
const statisticsInput = (regions: [string, string, string, string], amounts: [number, number, number, number],
  statuses: [string, string, string, string], key: string): Cells => ({
  ...aggregateInput(regions, amounts, statuses, key),
  E1: 'Region average', F1: 'Paid positive average', G1: 'Paid minimum', H1: 'Region maximum',
})

const statisticsChain: Workflow = {
  workflow: 'F21', entry: 'Summary', target: { cell: 'I2' },
  formulas: {
    E2: 'AVERAGEIF(A2:A5,D2,B2:B5)',
    F2: 'AVERAGEIFS(B2:B5,A2:A5,D2,C2:C5,"Paid",B2:B5,">0")',
    G2: '_xlfn.MINIFS(B2:B5,A2:A5,D2,C2:C5,"Paid")',
    H2: '_xlfn.MAXIFS(B2:B5,A2:A5,D2)',
    I2: 'Summary(E2,F2,G2,H2)', J2: 'I2*2',
  },
  source: lines(
    'Function Summary(ByVal avgRegion As Currency, ByVal avgPaid As Currency, ByVal low As Currency, ByVal high As Currency) As Currency',
    'Summary = avgRegion + avgPaid + high - low',
    'End Function',
  ),
}
const statisticsChainInput = (regions: [string, string, string, string], amounts: [number, number, number, number],
  statuses: [string, string, string, string], key: string): Cells => ({
  ...aggregateChainInput(regions, amounts, statuses, key),
  E1: 'Region average', F1: 'Paid positive average', G1: 'Paid minimum', H1: 'Region maximum',
})

const priceLookupButton: Workflow = {
  workflow: 'B21', entry: 'LookupPrice', target: { button: 'Lookup price' }, formulas: { G2: 'E2*2' },
  source: lines(
    'Sub LookupPrice()',
    'Range("E2").Value2 = WorksheetFunction.Index(Range("B2:B5"), WorksheetFunction.Match(Range("D2").Value2, Range("C2:C5"), 0))',
    'Range("F2").Value2 = WorksheetFunction.XLookup(Range("D2").Value2, Range("C2:C4"), Range("A2:A4"), 0, 0, 1)',
    'End Sub',
  ),
}
const discountInput = (skus: [string, string, string, string], prices: [number, number, number, number],
  discounts: [number, number, number, number], key: string): Cells => ({
  A1: 'Discount', B1: 'Price', C1: 'SKU', D1: 'Lookup key', E1: 'Price found', F1: 'Discount found', G1: 'Double', H1: 'Batch',
  C2: skus[0], C3: skus[1], C4: skus[2], C5: skus[3],
  B2: prices[0], B3: prices[1], B4: prices[2], B5: prices[3],
  A2: discounts[0], A3: discounts[1], A4: discounts[2], A5: discounts[3],
  D2: key, E2: -1, F2: -999, G2: -99, H2: 7,
})

const finalPrice: Workflow = {
  workflow: 'F22', entry: 'FinalPrice', target: { cell: 'G2' },
  formulas: {
    E2: 'INDEX(B2:B5,MATCH(D2,C2:C5,0))',
    F2: '_xlfn.XLOOKUP(D2,C2:C4,A2:A4,0,0,1)',
    G2: 'FinalPrice(E2,F2)', H2: 'G2*2',
  },
  source: lines(
    'Function FinalPrice(ByVal price As Currency, ByVal discount As Currency) As Currency',
    'FinalPrice = price - discount',
    'End Function',
  ),
}
const finalPriceInput = (skus: [string, string, string, string], prices: [number, number, number, number],
  discounts: [number, number, number, number], key: string): Cells => ({
  ...discountInput(skus, prices, discounts, key),
  G1: 'Final price', H1: 'Double', I1: 'Batch', G2: -1, H2: -99, I2: 7,
})

const weightedButton: Workflow = {
  workflow: 'B22', entry: 'PostAverages', target: { button: 'Post averages' }, formulas: { E2: 'C2*2' },
  source: lines(
    'Sub PostAverages()',
    'Range("C2").Value2 = WorksheetFunction.SumProduct(Range("A2:A5"), Range("B2:B5"))',
    'Range("D2").Value2 = Range("C2").Value2 / WorksheetFunction.Sum(Range("B2:B5"))',
    'End Sub',
  ),
}
const weightedInput = (prices: [number, number, number, number], qtys: [number, number, number, number]): Cells => ({
  A1: 'Price', B1: 'Qty', C1: 'Total', D1: 'Weighted average', E1: 'Double', F1: 'Batch',
  A2: prices[0], A3: prices[1], A4: prices[2], A5: prices[3],
  B2: qtys[0], B3: qtys[1], B4: qtys[2], B5: qtys[3],
  C2: -1, D2: -1, E2: -99, F2: 7,
})

const weightedChain: Workflow = {
  workflow: 'F23', entry: 'Settle', target: { cell: 'E2' },
  formulas: { C2: 'SUMPRODUCT(A2:A5,B2:B5)', D2: 'C2/SUM(B2:B5)', E2: 'Settle(C2,D2)', F2: 'E2*2' },
  source: lines(
    'Function Settle(ByVal total As Currency, ByVal average As Currency) As Currency',
    'Settle = total + average',
    'End Function',
  ),
}
const weightedChainInput = (prices: [number, number, number, number], qtys: [number, number, number, number]): Cells => ({
  A1: 'Price', B1: 'Qty', C1: 'Total', D1: 'Weighted average', E1: 'Settled', F1: 'Double', G1: 'Batch',
  A2: prices[0], A3: prices[1], A4: prices[2], A5: prices[3],
  B2: qtys[0], B3: qtys[1], B4: qtys[2], B5: qtys[3],
  C2: -1, D2: -1, E2: -1, F2: -99, G2: 7,
})

const roundingButton: Workflow = {
  workflow: 'B23', entry: 'PostRounds', target: { button: 'Post rounds' }, formulas: { F2: 'C2*2' },
  source: lines(
    'Sub PostRounds()',
    'Range("C2").Value2 = WorksheetFunction.Round(Range("A2").Value2, Range("B2").Value2)',
    'Range("D2").Value2 = WorksheetFunction.RoundUp(Range("A2").Value2, Range("B2").Value2)',
    'Range("E2").Value2 = WorksheetFunction.RoundDown(Range("A2").Value2, Range("B2").Value2)',
    'End Sub',
  ),
}
const roundingInput = (amount: number, digits: number): Cells => ({
  A1: 'Amount', B1: 'Digits', C1: 'Round', D1: 'Round up', E1: 'Round down', F1: 'Double', G1: 'Batch',
  A2: amount, B2: digits, C2: -1, D2: -1, E2: -1, F2: -99, G2: 7,
})

const roundingChain: Workflow = {
  workflow: 'F24', entry: 'Invoice', target: { cell: 'F2' },
  formulas: { C2: 'ROUND(A2,B2)', D2: 'ROUNDUP(A2,B2)', E2: 'ROUNDDOWN(A2,B2)', F2: 'Invoice(C2,D2,E2)', G2: 'F2*2' },
  source: lines(
    'Function Invoice(ByVal rounded As Currency, ByVal up As Currency, ByVal down As Currency) As Currency',
    'Invoice = rounded + up - down',
    'End Function',
  ),
}
const roundingChainInput = (amount: number, digits: number): Cells => ({
  A1: 'Amount', B1: 'Digits', C1: 'Round', D1: 'Round up', E1: 'Round down', F1: 'Invoice', G1: 'Double', H1: 'Batch',
  A2: amount, B2: digits, C2: -1, D2: -1, E2: -1, F2: -1, G2: -99, H2: 7,
})

const summaryButton: Workflow = {
  workflow: 'B24', entry: 'PostStats', target: { button: 'Post stats' }, formulas: { F2: 'B2*2' },
  source: lines(
    'Sub PostStats()',
    'Range("B2").Value2 = WorksheetFunction.Average(Range("A2:A5"))',
    'Range("C2").Value2 = WorksheetFunction.Min(Range("A2:A5"))',
    'Range("D2").Value2 = WorksheetFunction.Max(Range("A2:A5"))',
    'Range("E2").Value2 = WorksheetFunction.Count(Range("A2:A5"))',
    'End Sub',
  ),
}
const summaryInput = (amounts: readonly (number | string | undefined)[]): Cells => ({
  A1: 'Amount', B1: 'Average', C1: 'Minimum', D1: 'Maximum', E1: 'Count', F1: 'Double', G1: 'Batch',
  ...Object.fromEntries(amounts.flatMap((value, index) => value === undefined ? [] : [['A' + (index + 2), value]])),
  B2: -1, C2: -1, D2: -1, E2: -1, F2: -99, G2: 7,
})

const summaryChain: Workflow = {
  workflow: 'F25', entry: 'Report', target: { cell: 'F2' },
  formulas: {
    B2: 'AVERAGE(A2:A5)', C2: 'MIN(A2:A5)', D2: 'MAX(A2:A5)', E2: 'COUNT(A2:A5)',
    F2: 'Report(B2,C2,D2,E2)', G2: 'F2*2',
  },
  source: lines(
    'Function Report(ByVal mean As Double, ByVal low As Double, ByVal high As Double, ByVal qty As Double) As Double',
    'Report = mean + high - low + qty',
    'End Function',
  ),
}
const summaryChainInput = (amounts: readonly (number | string | undefined)[]): Cells => ({
  ...summaryInput(amounts),
  F1: 'Report', G1: 'Double', H1: 'Batch', F2: -1, G2: -99, H2: 7,
})

export const VBA_CASES: readonly VbaCase[] = Object.freeze([
  define(shipping, 'code-a', order('A'), { B2: 'Ground' }),
  define(shipping, 'code-b', order('B'), { B2: 'Ground' }),
  define(shipping, 'unknown', order('Z'), { B2: 'Review' }),
  // Module default is Option Compare Binary.
  define(shipping, 'lowercase', order('a'), { B2: 'Review' }),

  define(reconciliation, 'overlap', ledger(100), { B2: 'Range', C2: 5 }),
  define(reconciliation, 'over', ledger(125), { B2: 'Over', C2: 5 }),
  define(reconciliation, 'fallback', ledger(40), { B2: 'Under', C2: 5 }),

  define(batch, 'loop-exit', queue('ship', 'hold', 'ship', 'stop', 'ship'),
    { B2: 'Done', C2: 2, C3: 3, B4: 'Done', C4: 4, D2: 2, E2: 5 }),
  define(batch, 'complete', queue('ship', 'hold', 'ship', 'hold', 'ship'),
    { B2: 'Done', C2: 2, C3: 3, B4: 'Done', C4: 4, C5: 5, B6: 'Done', C6: 6, D2: 3, E2: 7 }),

  define(discount, '9', quantity(9), { B2: 0 }),
  define(discount, '10', quantity(10), { B2: 0.05 }),
  define(discount, '19', quantity(19), { B2: 0.05 }),
  define(discount, '20', quantity(20), { B2: 0.1 }),

  define(classifier, 'no-match', score(7), { B2: 'Unrated' }),
  define(classifier, 'list', score(2), { B2: 'Low' }),

  define(approval, 'both-true', request(true, 'True'), { C2: 'True' }),
  define(approval, 'both-false', request(false, 'Other'), { C2: 'False' }),
  define(approval, 'mismatch', request(false, 'True'), { C2: 'Mismatch' }),

  define(invoice, 'bulk-tie-down', invoiceInput(200.01, 5), { C2: 100, D2: 1115.05, E2: 1065.05 }),
  define(invoice, 'bulk-tie-up', invoiceInput(200.03, 5), { C2: 100.02, D2: 1115.17, E2: 1065.17 }),
  define(invoice, 'threshold', invoiceInput(200, 5), { C2: 100, D2: 1115, E2: 1065 }),
  define(invoice, 'small-tie-even', invoiceInput(175.1, 5), { C2: 61.28, D2: 951.78, E2: 901.78 }),
  define(invoice, 'small-tie-odd', invoiceInput(166.5, 5), { C2: 58.28, D2: 905.78, E2: 855.78 }),
  define(invoice, 'credit-tie-even', invoiceInput(-175.1, 5), { C2: -61.28, D2: -921.78, E2: -971.78 }),
  define(invoice, 'credit-tie-odd', invoiceInput(-166.5, 5), { C2: -58.28, D2: -875.78, E2: -925.78 }),

  define(fee, 'tie-even-down', feeInput(1), { B2: 0.12 }),
  define(fee, 'tie-even-up', feeInput(3), { B2: 0.38 }),
  define(fee, 'tie-six', feeInput(5), { B2: 0.62 }),
  define(fee, 'tie-eight', feeInput(7), { B2: 0.88 }),
  define(fee, 'bulk', feeInput(10), { B2: 0.25 }),
  define(fee, 'credit-tie', feeInput(-3), { B2: -0.38 }),
  define(fee, 'credit-bulk', feeInput(-11), { B2: -2.38 }),

  define(quote, 'plain', quoteInput(50), { B2: 88, C2: 78, D2: 118 }),
  define(quote, 'fraction', quoteInput(19.95), { B2: 33.91, C2: 29.92, D2: 45.88 }),
  define(quote, 'credit', quoteInput(-19.95), { B2: -37.91, C2: -33.92, D2: -49.88 }),
  define(quote, 'tiny', quoteInput(0.05), { B2: -1.91, C2: -1.92, D2: -1.88 }),

  define(feeOmitted, 'tie-down', optionalFeeInput(2.5, 15), { C2: 1.37 }),
  define(feeOmitted, 'bulk', optionalFeeInput(12, 15), { C2: 5.28 }),
  define(feeOmitted, 'credit-tie', optionalFeeInput(-2.5, 15), { C2: -1.37 }),

  define(feeSupplied, 'fifteen', optionalFeeInput(4, 15), { C2: 2.3 }),
  define(feeSupplied, 'zero', optionalFeeInput(12, 0), { C2: 4.8 }),
  define(feeSupplied, 'negative', optionalFeeInput(12, -25), { C2: 3.6 }),

  define(payment, 'partial', paymentInput(120.25, 35.15), { C2: 85.1, D2: 35.15 }),
  define(payment, 'full', paymentInput(120, 120), { C2: 0, D2: 120 }),
  define(payment, 'unused', paymentInput(19.95, 30), { C2: 0, D2: 19.95 }),
  // Written through Value as a Currency, so Excel stores it rounded to cents (V58).
  define(payment, 'zero', paymentInput(7.125, 0), { C2: 7.13, D2: 0 }),

  define(settlement, 'ordinary', settlementInput(99.99), { B2: 97.49 }),
  define(settlement, 'tie-even', settlementInput(5), { B2: 4.88 }),
  define(settlement, 'tie-odd', settlementInput(15), { B2: 14.62 }),
  define(settlement, 'refund', settlementInput(-30), { B2: -30 }),

  define(receipts, 'ordinary', receiptsInput([125, 80, 49], [5, 12, 3]), { C2: 120, C3: 68, C4: 46 }),
  define(receipts, 'cents', receiptsInput([19.95, 8.04, 3.5], [0.05, 1.99, 0.75]), { C2: 19.9, C3: 6.05, C4: 2.75 }),
  define(receipts, 'refunds', receiptsInput([0, 10, 4], [7, 12.5, 4.25]), { C2: -7, C3: -2.5, C4: -0.25 }),
  define(receipts, 'offset', receiptsInput([15, 0, 20], [15, 20, 0]), { C2: 0, C3: -20, C4: 20 }),

  define(tierPrice, 'zero', tierInput(0), { B2: 0 }),
  define(tierPrice, '9', tierInput(9), { B2: 22.5 }),
  define(tierPrice, '10', tierInput(10), { B2: 23 }),
  define(tierPrice, '49', tierInput(49), { B2: 112.7 }),
  define(tierPrice, '50', tierInput(50), { B2: 105 }),

  define(deposits, 'ordinary', depositsInput([125, 80, 49]), { C2: 254 }),
  define(deposits, 'cents', depositsInput([19.95, 8.04, 3.5]), { C2: 31.49 }),
  define(deposits, 'credits', depositsInput([0, -12.5, 4.25]), { C2: -8.25 }),
  define(deposits, 'zero', depositsInput([0, 0, 0]), { C2: 0 }),

  define(basket, 'zero', basketInput(0), { B2: 0 }),
  define(basket, 'two', basketInput(2), { B2: 70 }),
  define(basket, 'seven', basketInput(7), { B2: 245 }),
  define(basket, 'credit', basketInput(-3), { B2: -105 }),
  define(basket, 'dozen', basketInput(12), { B2: 420 }),

  define(transactions, 'ordinary', transactionsInput([125, 80, 49]), { C2: 254, D2: 4 }),
  define(transactions, 'cents', transactionsInput([19.95, 8.04, 3.5]), { C2: 31.49, D2: 4 }),
  define(transactions, 'credits', transactionsInput([0, -12.5]), { C2: -12.5, D2: 3 }),
  define(transactions, 'zero', transactionsInput([]), { C2: 0, D2: 1 }),

  define(table, 'zero', tableInput(0), { B2: 11 }),
  define(table, 'one', tableInput(1), { B2: 14 }),
  define(table, 'four', tableInput(4), { B2: 23 }),
  define(table, 'nine', tableInput(9), { B2: 38 }),

  define(dueDate, 'year-end', dueDateInput(2026, 12, 15), { D2: 2027, E2: 1, F2: 15 }),
  define(dueDate, 'leap-jan31', dueDateInput(2024, 1, 31), { D2: 2024, E2: 2, F2: 29 }),
  define(dueDate, 'century-1900', dueDateInput(1900, 1, 31), { D2: 1900, E2: 2, F2: 28 }),
  define(dueDate, 'month-zero', dueDateInput(2026, 0, 15), { D2: 2026, E2: 1, F2: 15 }),

  define(aging, 'leap-span', agingInput(2024, 1, 1, 2024, 3, 1), { G2: 60 }),
  define(aging, 'century-span', agingInput(1900, 1, 1, 1900, 3, 1), { G2: 59 }),
  define(aging, 'year-transition', agingInput(2026, 12, 15, 2027, 1, 15), { G2: 31 }),
  define(aging, 'negative', agingInput(2027, 3, 1, 2027, 1, 31), { G2: -29 }),

  define(tomorrow1900, 'system-1900', tomorrowInput(45351), { B2: 45352, C2: 45351 }),
  define(tomorrow1904, 'system-1904', tomorrowInput(43889), { B2: 43890, C2: 43889 }),

  define(tomorrowValue1900, 'system-1900', tomorrowValueInput(45351), { B2: 45352 }),
  // Excel does not shift a function's returned Date into the 1904 system (V58).
  define(tomorrowValue1904, 'system-1904', tomorrowValueInput(43889), { B2: 45352 }),

  define(collect, 'ordinary', collectInput([125, 80, 49]), { B2: 174, C2: 2 }),
  define(collect, 'cents', collectInput([19.95, 8.04, 3.5]), { B2: 23.45, C2: 2 }),
  define(collect, 'credits', collectInput([0, -12.5, 4.25]), { B2: 4.25, C2: 2 }),
  define(collect, 'boundary', collectInput([0.0001, 42, 0.0002]), { B2: 0.0003, C2: 2 }),

  define(basketMath, 'ordinary', basketMathInput(25), { B2: 185 }),
  define(basketMath, 'zero', basketMathInput(0), { B2: 110 }),
  define(basketMath, 'credit', basketMathInput(-40), { B2: -10 }),
  define(basketMath, 'boundary', basketMathInput(715827845), { B2: 2147483645 }),

  define(scaledRows, 'ordinary', scaledRowsInput([125, 80, 49], [2, 3, 4]),
    { C2: 125, C3: 80, C4: 49, D2: 250, D3: 240, D4: 196 }),
  define(scaledRows, 'cents', scaledRowsInput([12.25, 8.5, 3.75], [2, 1, 4]),
    { C2: 12.25, C3: 8.5, C4: 3.75, D2: 24.5, D3: 8.5, D4: 15 }),
  define(scaledRows, 'credits', scaledRowsInput([10, 20, 5], [2, -1, 3]),
    { C2: 10, C3: 20, C4: 5, D2: 20, D3: -20, D4: 15 }),
  define(scaledRows, 'zero', scaledRowsInput([12.5, 0, 5], [0, 7, 0]),
    { C2: 12.5, C3: 0, C4: 5, D2: 0, D3: 0, D4: 0 }),

  define(feeChain, 'ordinary', feeChainInput(12, 10), { C2: 120, D2: 12, E2: 132 }),
  define(feeChain, 'zero', feeChainInput(0, 99), { C2: 0, D2: 0, E2: 0 }),
  define(feeChain, 'credit', feeChainInput(-40, 5), { C2: -200, D2: -20, E2: -220 }),
  define(feeChain, 'boundary', feeChainInput(123456789, 10), { C2: 1234567890, D2: 123456789, E2: 1358024679 }),

  define(balanceDue, 'ordinary', balanceInput([125, 80, 49]), { B2: 254 }),
  define(balanceDue, 'cents', balanceInput([19.95, 8.04, 3.5]), { B2: 31.49 }),
  define(balanceDue, 'credits', balanceInput([0, -12.5, 4.25]), { B2: -8.25 }),
  define(balanceDue, 'zero', balanceInput([0, 0, 0]), { B2: 0 }),

  define(namedFee, 'ordinary', namedFeeInput([100, 80, 70], 0.1), { B2: 250, C2: 25, D2: 275 }),
  define(namedFee, 'cents', namedFeeInput([10.25, 8.5, 3.75], 0.4), { B2: 22.5, C2: 9, D2: 31.5 }),
  define(namedFee, 'zero', namedFeeInput([0, 0, 0], 0.1), { B2: 0, C2: 0, D2: 0 }),
  define(namedFee, 'boundary', namedFeeInput([100000, 200000, 300000], 0.1), { B2: 600000, C2: 60000, D2: 660000 }),

  define(reconcileBatch, 'ordinary', batchRows({ A2: 125, A3: 80, A4: 49 }), { C2: 254, D2: 3, E2: 7 }),
  define(reconcileBatch, 'cents', batchRows({ A2: 19.95, A3: 8.04 }), { C2: 27.99, D2: 2, E2: 7 }),
  define(reconcileBatch, 'gap', batchRows({ A2: -5, A4: 300 }), { C2: -5, D2: 1, E2: 7 }),
  define(reconcileBatch, 'empty', batchRows({}), { C2: 0, D2: 0, E2: 7 }),

  define(netDeposits, 'ordinary', netDepositsInput([125, 80, 49], 20), { C2: 234 }),
  define(netDeposits, 'cents', netDepositsInput([19.95, 8.04, 3.5], 1.49), { C2: 30 }),
  define(netDeposits, 'zero', netDepositsInput([0, 0, 0], 5), { C2: -5 }),
  define(netDeposits, 'boundary', netDepositsInput([1000000, 2000000, 3000000], 0.5), { C2: 5999999.5 }),

  invoiceCase('ordinary', 12, 10, 5, 24, 30, 54, 59),
  invoiceCase('cents', 1.25, 2.5, 0.5, 2.5, 7.5, 10, 10.5),
  invoiceCase('credit', -20, 5, 1, -40, 15, -25, -24),
  invoiceCase('zero', 0, 0, 0, 0, 0, 0, 0),

  define(postOrders, 'ordinary', orderRows(125, 80, 49), { B2: 125, B3: 80, B4: 49, D2: 3 }),
  define(postOrders, 'cents', orderRows(19.95, 8.04, 3.5), { B2: 19.95, B3: 8.04, B4: 3.5, D2: 3 }),
  define(postOrders, 'credit', orderRows(0, -12.5, 4.25), { B2: 0, B3: -12.5, B4: 4.25, D2: 3 }),
  define(postOrders, 'zero', orderRows(0, 0, 0), { B2: 0, B3: 0, B4: 0, D2: 3 }),

  define(netOrders, 'ordinary', orderRows(125, 80, 49, 20), { C2: 234 }),
  define(netOrders, 'cents', orderRows(19.95, 8.04, 3.5, 1.49), { C2: 30 }),
  define(netOrders, 'credit', orderRows(0, -12.5, 4.25, 1), { C2: -9.25 }),
  define(netOrders, 'zero', orderRows(0, 0, 0, 5), { C2: -5 }),

  define(dispatchOrder, 'ordinary', dispatchRows('CZ', 'DW'), { B4: 'Sent', D2: 4, E2: 5 }),
  define(dispatchOrder, 'duplicate', dispatchRows('by', 'BY'), { B3: 'Sent', D2: 3, E2: 5 }),
  define(dispatchOrder, 'short', dispatchRows('ax'), { B2: 'Sent', D2: 2, E2: 4 }),
  define(dispatchOrder, 'wrap', dispatchRows('DW', 'DW'), { B5: 'Sent', D2: 5, E2: 5 }),

  define(rankedAward, 'ordinary', awards(17), { D2: 4, E2: 500, F2: 500 }),
  define(rankedAward, 'first', awards(31), { D2: 1, E2: 100, F2: 110 }),
  define(rankedAward, 'duplicate', awards(10, 10), { D2: 2, E2: 25.5, F2: 25.5 }),
  define(rankedAward, 'zero', awards(0), { D2: 3, E2: 0, F2: 0 }),

  define(priceLookup, 'ordinary', priceLookupInput(['SKU-1', 'SKU-2', 'SKU-3', 'SKU-4'], [10, 20, 30, 40], 'SKU-3'), { D2: 3, E2: 30 }),
  define(priceLookup, 'duplicate', priceLookupInput(['Apple', 'apple', 'APPLE', 'Banana'], [100, 200, 300, 400], 'APPLE'), { D2: 1, E2: 100 }),
  define(priceLookup, 'leading-zero', priceLookupInput(['007', '070', '700', '7'], [11, 22, 33, 44], '007'), { D2: 1, E2: 11 }),
  define(priceLookup, 'credit', priceLookupInput(['SKU-1', 'SKU-2', 'SKU-3', 'SKU-4'], [10, -5, 30, 40], 'sku-2'), { D2: 2, E2: -5 }),

  define(rankedLookup, 'ordinary', rankedLookupInput(['SKU-1', 'SKU-2', 'SKU-3', 'SKU-4'], [10, 20, 30, 40], 'SKU-3'), { D2: 3, E2: 30, F2: 30 }),
  define(rankedLookup, 'duplicate', rankedLookupInput(['Apple', 'apple', 'APPLE', 'Banana'], [100, 200, 300, 400], 'APPLE'), { D2: 1, E2: 100, F2: 110 }),
  define(rankedLookup, 'leading-zero', rankedLookupInput(['007', '070', '700', '7'], [11, 22, 33, 44], '007'), { D2: 1, E2: 11, F2: 21 }),
  define(rankedLookup, 'credit', rankedLookupInput(['SKU-1', 'SKU-2', 'SKU-3', 'SKU-4'], [10, -5, 30, 40], 'sku-2'), { D2: 2, E2: -5, F2: -5 }),

  define(aggregateButton, 'ordinary', aggregateInput(['North', 'South', 'North', 'East'], [100, 50, 25.5, 10], ['Paid', 'Pending', 'Paid', 'Paid'], 'North'),
    { E2: 125.5, F2: 2, G2: 125.5, H2: 2 }),
  define(aggregateButton, 'case-insensitive', aggregateInput(['north', 'NORTH', 'North', 'south'], [10, 20, 30, 40], ['paid', 'Paid', 'PENDING', 'Paid'], 'NoRtH'),
    { E2: 60, F2: 3, G2: 30, H2: 2 }),
  define(aggregateButton, 'credits', aggregateInput(['West', 'West', 'East', 'East'], [-50, 25, -10, 0], ['Paid', 'Paid', 'Paid', 'Pending'], 'West'),
    { E2: -25, F2: 2, G2: 25, H2: 1 }),
  define(aggregateButton, 'no-match', aggregateInput(['North', 'South', 'East', 'West'], [100, 50, 25, 10], ['Paid', 'Paid', 'Paid', 'Paid'], 'Central'),
    { E2: 0, F2: 0, G2: 0, H2: 0 }),

  define(aggregateChain, 'ordinary', aggregateChainInput(['North', 'South', 'North', 'East'], [100, 50, 25.5, 10], ['Paid', 'Pending', 'Paid', 'Paid'], 'North'),
    { E2: 125.5, F2: 2, G2: 125.5, H2: 2, I2: 0 }),
  define(aggregateChain, 'case-insensitive', aggregateChainInput(['north', 'NORTH', 'North', 'south'], [10, 20, 30, 40], ['paid', 'Paid', 'PENDING', 'Paid'], 'NoRtH'),
    { E2: 60, F2: 3, G2: 30, H2: 2, I2: 31 }),
  define(aggregateChain, 'credits', aggregateChainInput(['West', 'West', 'East', 'East'], [-50, 25, -10, 0], ['Paid', 'Paid', 'Paid', 'Pending'], 'West'),
    { E2: -25, F2: 2, G2: 25, H2: 1, I2: -49 }),
  define(aggregateChain, 'no-match', aggregateChainInput(['North', 'South', 'East', 'West'], [100, 50, 25, 10], ['Paid', 'Paid', 'Paid', 'Paid'], 'Central'),
    { E2: 0, F2: 0, G2: 0, H2: 0, I2: 0 }),

  define(statisticsButton, 'ordinary', statisticsInput(['North', 'South', 'North', 'East'], [100, 50, 25.5, 10], ['Paid', 'Pending', 'Paid', 'Paid'], 'North'),
    { E2: 62.75, F2: 62.75, G2: 25.5, H2: 100 }),
  define(statisticsButton, 'case-insensitive', statisticsInput(['north', 'NORTH', 'North', 'south'], [10, 20, 30, 40], ['paid', 'Paid', 'PENDING', 'Paid'], 'NoRtH'),
    { E2: 20, F2: 15, G2: 10, H2: 30 }),
  define(statisticsButton, 'credits', statisticsInput(['West', 'West', 'East', 'East'], [-50, 25, -10, 0], ['Paid', 'Paid', 'Paid', 'Pending'], 'West'),
    { E2: -12.5, F2: 25, G2: -50, H2: 25 }),
  define(statisticsButton, 'zero', statisticsInput(['North', 'South', 'North', 'East'], [0, 50, 10, 10], ['Paid', 'Pending', 'Paid', 'Paid'], 'North'),
    { E2: 5, F2: 10, G2: 0, H2: 10 }),

  define(statisticsChain, 'ordinary', statisticsChainInput(['North', 'South', 'North', 'East'], [100, 50, 25.5, 10], ['Paid', 'Pending', 'Paid', 'Paid'], 'North'),
    { E2: 62.75, F2: 62.75, G2: 25.5, H2: 100, I2: 200 }),
  define(statisticsChain, 'case-insensitive', statisticsChainInput(['north', 'NORTH', 'North', 'south'], [10, 20, 30, 40], ['paid', 'Paid', 'PENDING', 'Paid'], 'NoRtH'),
    { E2: 20, F2: 15, G2: 10, H2: 30, I2: 55 }),
  define(statisticsChain, 'credits', statisticsChainInput(['West', 'West', 'East', 'East'], [-50, 25, -10, 0], ['Paid', 'Paid', 'Paid', 'Pending'], 'West'),
    { E2: -12.5, F2: 25, G2: -50, H2: 25, I2: 87.5 }),
  define(statisticsChain, 'zero', statisticsChainInput(['North', 'South', 'North', 'East'], [0, 50, 10, 10], ['Paid', 'Pending', 'Paid', 'Paid'], 'North'),
    { E2: 5, F2: 10, G2: 0, H2: 10, I2: 25 }),

  define(priceLookupButton, 'ordinary', discountInput(['SKU-1', 'SKU-2', 'SKU-3', 'SKU-4'], [100, 50, 25.5, 10], [5, 2.5, 1, 0.5], 'SKU-3'),
    { E2: 25.5, F2: 1 }),
  define(priceLookupButton, 'duplicate', discountInput(['Apple', 'apple', 'APPLE', 'Banana'], [100, 200, 300, 400], [10, 20, 30, 40], 'APPLE'),
    { E2: 100, F2: 10 }),
  define(priceLookupButton, 'leading-zero', discountInput(['007', '070', '700', '7'], [11, 22, 33, 44], [1, 2, 3, 4], '007'),
    { E2: 11, F2: 1 }),
  define(priceLookupButton, 'credit', discountInput(['SKU-1', 'SKU-2', 'SKU-3', 'SKU-4'], [10, -5, 30, 40], [0, -1, 3, 4], 'sku-2'),
    { E2: -5, F2: -1 }),

  // Only the first three products are eligible for a discount.
  define(priceLookupButton, 'no-discount', discountInput(['SKU-1', 'SKU-2', 'SKU-3', 'SKU-4'], [10, 20, 30, 40], [1, 2, 3, 4], 'SKU-4'),
    { E2: 40, F2: 0 }),

  define(finalPrice, 'ordinary', finalPriceInput(['SKU-1', 'SKU-2', 'SKU-3', 'SKU-4'], [100, 50, 25.5, 10], [5, 2.5, 1, 0.5], 'SKU-3'),
    { E2: 25.5, F2: 1, G2: 24.5 }),
  define(finalPrice, 'duplicate', finalPriceInput(['Apple', 'apple', 'APPLE', 'Banana'], [100, 200, 300, 400], [10, 20, 30, 40], 'APPLE'),
    { E2: 100, F2: 10, G2: 90 }),
  define(finalPrice, 'leading-zero', finalPriceInput(['007', '070', '700', '7'], [11, 22, 33, 44], [1, 2, 3, 4], '007'),
    { E2: 11, F2: 1, G2: 10 }),
  define(finalPrice, 'credit', finalPriceInput(['SKU-1', 'SKU-2', 'SKU-3', 'SKU-4'], [10, -5, 30, 40], [0, -1, 3, 4], 'sku-2'),
    { E2: -5, F2: -1, G2: -4 }),
  define(finalPrice, 'no-discount', finalPriceInput(['SKU-1', 'SKU-2', 'SKU-3', 'SKU-4'], [10, 20, 30, 40], [1, 2, 3, 4], 'SKU-4'),
    { E2: 40, F2: 0, G2: 40 }),

  define(weightedButton, 'ordinary', weightedInput([100, 50, 20, 10], [2, 3, 4, 1]), { C2: 440, D2: 44 }),
  define(weightedButton, 'fractional', weightedInput([12.25, 8.5, 3.75, 2], [2, 1, 4, 3]), { C2: 54, D2: 5.4 }),
  define(weightedButton, 'credits', weightedInput([10, -5, 30, 40], [2, 2, -1, 1]), { C2: 20, D2: 5 }),
  define(weightedButton, 'zero-weight', weightedInput([10, 99, 5, 20], [0, 2, 0, 2]), { C2: 238, D2: 59.5 }),

  define(weightedChain, 'ordinary', weightedChainInput([100, 50, 20, 10], [2, 3, 4, 1]), { C2: 440, D2: 44, E2: 484 }),
  define(weightedChain, 'fractional', weightedChainInput([12.25, 8.5, 3.75, 2], [2, 1, 4, 3]), { C2: 54, D2: 5.4, E2: 59.4 }),
  define(weightedChain, 'credits', weightedChainInput([10, -5, 30, 40], [2, 2, -1, 1]), { C2: 20, D2: 5, E2: 25 }),
  define(weightedChain, 'zero-weight', weightedChainInput([10, 99, 5, 20], [0, 2, 0, 2]), { C2: 238, D2: 59.5, E2: 297.5 }),

  define(roundingButton, 'ordinary', roundingInput(12.345, 2), { C2: 12.35, D2: 12.35, E2: 12.34 }),
  define(roundingButton, 'credit', roundingInput(-12.341, 2), { C2: -12.34, D2: -12.35, E2: -12.34 }),
  define(roundingButton, 'tens', roundingInput(125, -1), { C2: 130, D2: 130, E2: 120 }),
  define(roundingButton, 'zero', roundingInput(0, 2), { C2: 0, D2: 0, E2: 0 }),

  define(roundingChain, 'ordinary', roundingChainInput(12.345, 2), { C2: 12.35, D2: 12.35, E2: 12.34, F2: 12.36 }),
  define(roundingChain, 'credit', roundingChainInput(-12.341, 2), { C2: -12.34, D2: -12.35, E2: -12.34, F2: -12.35 }),
  define(roundingChain, 'tens', roundingChainInput(125, -1), { C2: 130, D2: 130, E2: 120, F2: 140 }),
  define(roundingChain, 'zero', roundingChainInput(0, 2), { C2: 0, D2: 0, E2: 0, F2: 0 }),

  define(summaryButton, 'ordinary', summaryInput([10, 20, 30, 40]), { B2: 25, C2: 10, D2: 40, E2: 4 }),
  define(summaryButton, 'credits', summaryInput([-10, -20, -30, -40]), { B2: -25, C2: -40, D2: -10, E2: 4 }),
  define(summaryButton, 'sparse', summaryInput([0, undefined, 'pending', 10]), { B2: 5, C2: 0, D2: 10, E2: 2 }),
  define(summaryButton, 'fractional', summaryInput([1.25, 2.75, 0, 2]), { B2: 1.5, C2: 0, D2: 2.75, E2: 4 }),

  define(summaryChain, 'ordinary', summaryChainInput([10, 20, 30, 40]), { B2: 25, C2: 10, D2: 40, E2: 4, F2: 59 }),
  define(summaryChain, 'credits', summaryChainInput([-10, -20, -30, -40]), { B2: -25, C2: -40, D2: -10, E2: 4, F2: 9 }),
  define(summaryChain, 'sparse', summaryChainInput([0, undefined, 'pending', 10]), { B2: 5, C2: 0, D2: 10, E2: 2, F2: 17 }),
  define(summaryChain, 'fractional', summaryChainInput([1.25, 2.75, 0, 2]), { B2: 1.5, C2: 0, D2: 2.75, E2: 4, F2: 8.25 }),
])

const REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
// JSZip stores the UTC fields, so the bytes do not depend on the time zone.
const ZIP_DATE = new Date(Date.UTC(2026, 0, 1))

function rowsOf(item: Pick<VbaCase, 'input' | 'formulas' | 'dateCells'>, strings: string[]) {
  const rows = new Map<number, XlsxCellSpec[]>()
  for (const ref of Object.keys(item.input).sort()) {
    const value = item.input[ref], r = Number(ref.slice(1)), formula = item.formulas[ref]
    const cell: XlsxCellSpec = { ref, ...(formula === undefined ? {} : { formula }), ...(item.dateCells?.includes(ref) ? { style: 2 } : {}) }
    if (typeof value === 'number') cell.v = value
    else if (typeof value === 'boolean') Object.assign(cell, { t: 'b', v: Number(value) })
    else if (formula !== undefined) Object.assign(cell, { t: 'str', v: value })
    else {
      if (!strings.includes(value)) strings.push(value)
      Object.assign(cell, { t: 's', v: strings.indexOf(value) })
    }
    rows.set(r, [...rows.get(r) ?? [], cell])
  }
  return [...rows].sort(([a], [b]) => a - b).map(([r, cells]) => ({ r, cells }))
}

export function caseAction(c: VbaCase) {
  return 'button' in c.target ? 'button' : c.formulaAction ?? (Number(c.workflow.slice(1)) >= 13 ? 'chain' : 'direct')
}

export function caseTable(c: VbaCase) {
  return c.workflow === 'B16' || c.workflow === 'F17' ? { name: 'Orders', ref: 'A1:B4' } : null
}

/** The case as an XLSM. The same case always gives the same bytes. */
export async function buildVbaCase(item: VbaCase): Promise<Uint8Array> {
  const strings: string[] = []
  const rows = rowsOf(item, strings)
  const sheets = [{ name: CASE_CONTEXT.sheet as string, rows }]
  if (item.lines) sheets.push({ name: item.lines.name, rows: rowsOf(item.lines, strings) })
  const base = await buildXlsx(sheets, strings)
  const parts: Record<string, string | Uint8Array> = {
    'xl/vbaProject.bin': fixture(metadata.replace('Document=Book/&H00000000', 'Module=Book'), 3, 1252, item.source),
  }
  if (item.dateCells?.length || item.date1904 || item.definedNames?.length) {
    const zip = await JSZip.loadAsync(base)
    if (item.dateCells?.length) {
      const styles = await zip.file('xl/styles.xml')!.async('string')
      parts['xl/styles.xml'] = styles.replace('<xf numFmtId="2"', '<xf numFmtId="14"')
    }
    if (item.date1904 || item.definedNames?.length) {
      let workbook = await zip.file('xl/workbook.xml')!.async('string')
      if (item.date1904) workbook = workbook.replace(/<workbook[^>]*>/, match => match + '<workbookPr date1904="1"/>')
      if (item.definedNames?.length) {
        const names = item.definedNames.map(([name, ref]) => `<definedName name="${name}">${ref}</definedName>`).join('')
        workbook = workbook.replace('</workbook>', `<definedNames>${names}</definedNames></workbook>`)
      }
      parts['xl/workbook.xml'] = workbook
    }
  }
  if ('button' in item.target) {
    const path = 'xl/worksheets/sheet1.xml'
    const sheet = await (await JSZip.loadAsync(base)).file(path)!.async('string')
    parts[path] = sheet.replace('<worksheet ', `<worksheet xmlns:r="${REL}" `)
      .replace('</worksheet>', '<legacyDrawing r:id="b"/></worksheet>')
    parts['xl/worksheets/_rels/sheet1.xml.rels'] = '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
      `<Relationship Id="b" Type="${REL}/vmlDrawing" Target="../drawings/vmlDrawing1.vml"/></Relationships>`
    parts['xl/drawings/vmlDrawing1.vml'] = '<xml xmlns:v="urn:schemas-microsoft-com:vml" xmlns:x="urn:schemas-microsoft-com:office:excel">' +
      `<v:shape id="${item.target.button}" style="position:absolute;margin-left:20pt;margin-top:120pt;width:90pt;height:24pt">` +
      `<x:ClientData ObjectType="Button"><x:FmlaMacro>[0]!${item.entry}</x:FmlaMacro></x:ClientData></v:shape></xml>`
  }
  let tableType = ''
  if (caseTable(item)) {
    const path = 'xl/worksheets/sheet1.xml', rels = 'xl/worksheets/_rels/sheet1.xml.rels'
    const sheet = parts[path] ?? (await (await JSZip.loadAsync(base)).file(path)!.async('string'))
      .replace('<worksheet ', `<worksheet xmlns:r="${REL}" `)
    parts[path] = String(sheet).replace('</worksheet>', '<tableParts count="1"><tablePart r:id="tbl"/></tableParts></worksheet>')
    const links = parts[rels] ?? '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"></Relationships>'
    parts[rels] = String(links).replace('</Relationships>', `<Relationship Id="tbl" Type="${REL}/table" Target="../tables/table1.xml"/></Relationships>`)
    parts['xl/tables/table1.xml'] = '<table xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" id="1" name="Orders" displayName="Orders" ref="A1:B4" totalsRowShown="0">' +
      '<autoFilter ref="A1:B4"/><tableColumns count="2"><tableColumn id="1" name="Amount"/><tableColumn id="2" name="Posted"/></tableColumns></table>'
    tableType = '<Override PartName="/xl/tables/table1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.table+xml"/>'
  }
  const source = await JSZip.loadAsync(await asVariant(base, 'xlsm', {
    parts, contentTypes: tableType + '<Default Extension="vml" ContentType="application/vnd.openxmlformats-officedocument.vmlDrawing"/>',
  }))
  const zip = new JSZip()
  for (const path of Object.keys(source.files).sort()) {
    if (!source.files[path].dir) zip.file(path, await source.files[path].async('uint8array'), { date: ZIP_DATE, createFolders: false })
  }
  // Stored, not deflated: the bytes do not depend on the compressor's version.
  return zip.generateAsync({ type: 'uint8array', compression: 'STORE', platform: 'DOS' })
}
