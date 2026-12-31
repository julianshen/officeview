// Supplemental OfficeView scenarios. Freeze both input sets and independent
// arithmetic expectations before running a browser. Never regenerate expected
// outcomes from the observations or treat them as native VBA evidence.
import { define, type CellValue, type VbaCase } from './vba-cases'

type Sample = readonly [a: CellValue, b: CellValue, c: CellValue, result: CellValue]
type Pair = readonly [standard: Sample, challenge: Sample]
type Workflow = Pick<VbaCase, 'workflow' | 'entry' | 'target' | 'source' | 'formulas' | 'formulaAction'>

function pair(work: Workflow, examples: Pair): VbaCase[] {
  return examples.map(([A2, B2, C2, D2], i) => define(work, i ? 'challenge' : 'standard',
    { A2, B2, C2, D2: -999, E2: 'Keep', F2: 7 }, { D2 }))
}

function button(workflow: `B${number}`, entry: string, caption: string, body: string, examples: Pair) {
  return pair({
    workflow, entry, target: { button: caption }, formulas: {},
    source: ['Sub ' + entry + '()', ...body.split('\n'), 'End Sub', ''].join('\r\n'),
  }, examples)
}

function udf(workflow: `F${number}`, entry: string, parameters: string, result: string, body: string,
  examples: Pair, args = 'A2,B2,C2') {
  const signature = parameters.split(', ').map(p => 'ByVal ' + p).join(', ')
  return pair({
    workflow, entry, target: { cell: 'D2' }, formulaAction: args.includes(':') ? 'chain' : 'direct',
    formulas: { D2: entry + '(' + args + ')' },
    source: [`Function ${entry}(${signature}) As ${result}`, ...body.split('\n'), 'End Function', ''].join('\r\n'),
  }, examples)
}

const buttons = [
  // Identifiers and routing. Values with leading zeros are stored as text.
  ...button('B25', 'NormalizePart', 'Normalize part',
    `Range("D2").Value2 = UCase(Replace(Trim(Range("A2").Value2), " ", "-"))`,
    [['  box 007 ', 3, 2, 'BOX-007'], [' zz 09 b ', 5, 1, 'ZZ-09-B']]),
  ...button('B26', 'RouteMail', 'Route mail',
    `Dim address As String
Dim separator As Long
address = Range("A2").Value2
separator = InStr(address, "@")
If separator > 1 Then
Range("D2").Value2 = LCase(Mid(address, separator + 1))
Else
Range("D2").Value2 = "Review"
End If`,
    [['Ann@Store.Example', 1, 2, 'store.example'], ['missing', 4, 3, 'Review']]),
  ...button('B27', 'MaskAccount', 'Mask account',
    `Dim account As String
account = Range("A2").Value2
If Len(account) > 4 Then
Range("D2").Value2 = "****" & Right(account, 4)
Else
Range("D2").Value2 = "Redacted"
End If`,
    [['12340017', 2, 3, '****0017'], ['1234', 3, 4, 'Redacted']]),
  ...button('B28', 'FormatConsignment', 'Format consignment',
    `Dim parts() As String
parts = Split(Range("A2").Value2, "/")
parts(0) = UCase(parts(0))
Range("D2").Value2 = Join(parts, "-")`,
    [['sea/021/ab', 2, 3, 'SEA-021-ab'], ['air//X', 0, 1, 'AIR--X']]),
  ...button('B29', 'MapTerritory', 'Map territory',
    `Select Case UCase(Left(Range("A2").Value2, 2))
Case "JP", "TW"
Range("D2").Value2 = "Pacific"
Case "DE", "FR"
Range("D2").Value2 = "Europe"
Case Else
Range("D2").Value2 = "Manual"
End Select`,
    [['tw-150', 8, 0, 'Pacific'], ['ZA-12', 0, 4, 'Manual']]),
  // Operations and inventory.
  ...button('B30', 'Replenish', 'Replenish',
    `Dim needed As Long
needed = Range("B2").Value2 - Range("A2").Value2 - Range("C2").Value2
If needed < 0 Then
needed = 0
End If
Range("D2").Value2 = needed`,
    [[12, 35, 8, 15], [20, 10, 1, 0]]),
  ...button('B31', 'PackPallets', 'Pack pallets',
    `Dim pending As Long
Dim packed As Long
pending = Range("A2").Value2
Do While pending > 0
pending = pending - Range("B2").Value2
packed = packed + 1
Loop
Range("D2").Value2 = packed`,
    [[19, 6, 10, 4], [27, 9, 1, 3]]),
  ...button('B32', 'PickBin', 'Pick bin',
    `Dim bin As Range
Dim chosen As Long
For Each bin In Range("A2:C2")
If bin.Value2 > 0 Then
chosen = bin.Column
Exit For
End If
Next bin
Range("D2").Value2 = chosen`,
    [[0, 5, 8, 2], [-1, 0, 0, 0]]),
  ...button('B33', 'AssignDock', 'Assign dock',
    `Dim chosen As Range
Set chosen = Range("A2:C2").Find("Free", Range("A2"), xlValues, xlWhole, xlByRows, xlNext, False, False, False)
If chosen Is Nothing Then
Range("D2").Value2 = "Queue"
Else
Range("D2").Value2 = chosen.Column
End If`,
    [['Busy', 'Held', 'free', 3], ['Busy', 'Held', 'Busy', 'Queue']]),
  ...button('B34', 'CheckShipment', 'Check shipment',
    `Dim gap As Long
With Range("A2")
gap = Abs(.Value2 - .Offset(0, 1).Value2)
If gap > .Offset(0, 2).Value2 Then
.Offset(0, 3).Value2 = "Hold"
Else
.Offset(0, 3).Value2 = "Accept"
End If
End With`,
    [[96, 100, 3, 'Hold'], [102, 100, 2, 'Accept']]),
  ...button('B35', 'LabelFinalLot', 'Label final lot',
    `Dim lots() As Variant
lots = Range("A2:C2").Value2
Range("D2").Value2 = "Lot-" & lots(1, UBound(lots, 2))`,
    [['X', 'Y', 'Z', 'Lot-Z'], ['X', 'X', '001', 'Lot-001']]),
  ...button('B36', 'CountBackorders', 'Count backorders',
    `Dim item As Range
Dim deficit As Long
For Each item In Range("A2:C2")
If item.Value2 < 0 Then
deficit = deficit - item.Value2
End If
Next
Range("D2").Value2 = deficit`,
    [[-8, 20, -5, 13], [0, 4, 1, 0]]),
  ...button('B37', 'MarkPeak', 'Mark peak',
    `Dim i As Integer
Dim best As Integer
best = 1
For i = 2 To 3
If Cells(2, i).Value2 > Cells(2, best).Value2 Then
best = i
End If
Next i
Range("D2").Value2 = best`,
    [[5, 9, 3, 2], [-2, -3, -2, 1]]),
  ...button('B38', 'ChooseCarrier', 'Choose carrier',
    `Dim offers As New Collection
offers.Add Range("A2").Value2, "air"
offers.Add Range("B2").Value2, "sea"
Range("D2").Value2 = offers.Item(Range("C2").Value2)`,
    [[12, 7, 'sea', 7], [30, 14, 'AIR', 30]]),
  // Payment, reconciliation and close.
  ...button('B39', 'PostCredit', 'Post credit',
    `Dim balance As Currency
balance = CCur(Range("A2").Value2) - CCur(Range("B2").Value2)
If balance < 0@ Then
balance = 0@
End If
Range("D2").Value2 = balance`,
    [[99.95, 10.15, 0, 89.8], [15, 19.5, 5, 0]]),
  ...button('B40', 'EscalateBalance', 'Escalate balance',
    `If Range("A2").Value2 > Range("B2").Value2 And Range("C2").Value2 >= 30 Then
Range("D2").Value2 = "Escalate"
Else
Range("D2").Value2 = "Monitor"
End If`,
    [[210, 100, 35, 'Escalate'], [100, 100, 60, 'Monitor']]),
  ...button('B41', 'SetUnitCost', 'Set unit cost',
    `Dim unitCost As Double
On Error GoTo BadUnits
unitCost = Range("A2").Value2 / Range("B2").Value2
Range("D2").Value2 = unitCost
Exit Sub
BadUnits:
Range("D2").Value2 = "No units"`,
    [[45, 6, 0, 7.5], [16, 0, 2, 'No units']]),
  ...button('B42', 'CashVariance', 'Cash variance',
    `Dim opening As Currency
Dim receipts As Currency
opening = Range("A2").Value2
receipts = Range("B2").Value2
Range("D2").Value2 = CCur(Range("C2").Value2) - (opening + receipts)`,
    [[50, 2.25, 51, -1.25], [25.5, -1, 24.5, 0]]),
  ...button('B43', 'AllocateCents', 'Allocate cents',
    `Dim amount As Currency
amount = Range("A2").Value2
Range("D2").Value2 = Round(amount * CCur(Range("B2").Value2), 2)`,
    [[4.25, 0.5, 0, 2.12], [-4.75, 0.5, 0, -2.38]]),
  ...button('B44', 'ReconcileLedger', 'Reconcile ledger',
    `Dim rowData() As Variant
Dim running As Long
Dim txn As Variant
rowData = Range("A2:C2").Value2
For Each txn In rowData
running = running + txn
If running < 0 Then
Exit For
End If
Next txn
Range("D2").Value2 = running`,
    [[8, -10, 100, -2], [0, 4, -3, 1]]),
  ...button('B45', 'FindUnpaid', 'Find unpaid',
    `Dim flag As Range
Set flag = Range("A2")
Do While flag.Column < 4
If flag.Value2 = "Unpaid" Then
Exit Do
End If
Set flag = flag.Offset(0, 1)
Loop
Range("D2").Value2 = flag.Column - 1`,
    [['Paid', 'Unpaid', 'Paid', 1], ['Paid', 'Paid', 'Paid', 3]]),
  // Calendar cutoffs and reporting.
  ...button('B46', 'ClosingDay', 'Closing day',
    `Dim closing As Date
closing = DateSerial(Range("A2").Value2, Range("B2").Value2 + 1, 0)
Range("D2").Value2 = Day(closing)`,
    [[2024, 2, 1, 29], [2100, 2, 1, 28]]),
  ...button('B47', 'QueueWeekend', 'Queue weekend',
    `Dim stamp As Date
stamp = DateSerial(Range("A2").Value2, Range("B2").Value2, Range("C2").Value2)
Select Case Weekday(stamp)
Case 1, 7
Range("D2").Value2 = "Queue"
Case Else
Range("D2").Value2 = "Send"
End Select`,
    [[2024, 6, 1, 'Queue'], [2024, 6, 3, 'Send']]),
  ...button('B48', 'RenewalMonth', 'Renewal month',
    `Dim due As Date
due = DateAdd("m", Range("C2").Value2, DateSerial(Range("A2").Value2, Range("B2").Value2, 1))
Range("D2").Value2 = CLng(Year(due)) * 100 + Month(due)`,
    [[2025, 12, 2, 202602], [2024, 2, -3, 202311]]),
  ...button('B49', 'MeasureRun', 'Measure run',
    `Dim i As Long
Dim consecutive As Long
For i = 3 To 1 Step -1
If Cells(2, i).Value2 <= 0 Then
Exit For
End If
consecutive = consecutive + 1
Next
Range("D2").Value2 = consecutive`,
    [[0, 1, 2, 2], [10, 7, -2, 0]]),
  ...button('B50', 'ScoreAudit', 'Score audit',
    `Dim records(1 To 3) As Boolean
Dim i As Long
Dim score As Long
For i = 1 To 3
records(i) = Cells(2, i).Value2 = "OK"
If records(i) Then
score = score + i
End If
Next
Range("D2").Value2 = score`,
    [['OK', 'Hold', 'OK', 4], ['Hold', 'OK', 'Hold', 2]]),
]

const functions = [
  // Payroll and benefits.
  ...udf('F26', 'WeeklyWages', 'hours As Long, basePay As Currency, overtime As Currency', 'Currency',
    `If hours > 40 Then
WeeklyWages = 40 * basePay + (hours - 40) * overtime
Else
WeeklyWages = hours * basePay
End If`,
    [[45, 20, 30, 950], [40, 12.5, 18, 500]]),
  ...udf('F27', 'LeaveLeft', 'annual As Long, used As Long, carry As Long', 'Long',
    `If carry > 5 Then
carry = 5
End If
LeaveLeft = annual + carry - used`,
    [[14, 3, 2, 13], [12, 19, 10, -2]]),
  ...udf('F28', 'PensionMatch', 'employee As Currency, wages As Currency, cap As Currency', 'Currency',
    `Dim maximum As Currency
maximum = wages * cap
If employee < maximum Then
PensionMatch = employee
Else
PensionMatch = maximum
End If`,
    [[80, 2000, 0.05, 80], [220, 1500, 0.06, 90]]),
  ...udf('F29', 'MileageDue', 'distance As Long, allowance As Long, rate As Currency', 'Currency',
    `If distance > allowance Then
MileageDue = (distance - allowance) * rate
End If`,
    [[55, 20, 0.6, 21], [20, 20, 0.55, 0]]),
  ...udf('F30', 'GrossBonus', 'rating As Long, salary As Currency, extra As Currency', 'Currency',
    `Select Case rating
Case 5
GrossBonus = salary * 0.1@ + extra
Case 3 To 4
GrossBonus = salary * 0.05@
Case Else
GrossBonus = 0@
End Select`,
    [[5, 1200, 25, 145], [3, 1100, 50, 55]]),
  // Logistics, sourcing and capacity.
  ...udf('F31', 'CartonsNeeded', 'units As Long, perBox As Long, spare As Long', 'Long',
    'CartonsNeeded = -Int(-units / perBox) + spare',
    [[21, 10, 1, 4], [20, 10, 0, 2]]),
  ...udf('F32', 'PalletVolume', 'width As Double, height As Double, depth As Double', 'Double',
    'PalletVolume = width * height * depth',
    [[1.25, 2, 4, 10], [2, 0, 30, 0]]),
  ...udf('F33', 'ShipWeight', 'gross As Double, tare As Double, countUnits As Long', 'Double',
    `If gross < tare Then
ShipWeight = 0
Else
ShipWeight = (gross - tare) * countUnits
End If`,
    [[12.5, 1.25, 4, 45], [1, 1.5, 7, 0]]),
  ...udf('F34', 'FreightBand', 'zones As Long, kilos As Long, premium As Long', 'Long',
    `Dim band(1 To 3) As Long
band(1) = 3
band(2) = 5
band(3) = 9
FreightBand = band(zones) * kilos + premium`,
    [[2, 7, 4, 39], [3, 2, 0, 18]]),
  ...udf('F35', 'ScrapYield', 'made As Long, defective As Long, target As Long', 'Double',
    `On Error GoTo NoTarget
ScrapYield = (made - defective) / target
Exit Function
NoTarget:
ScrapYield = -1`,
    [[100, 5, 80, 1.1875], [12, 2, 0, -1]]),
  ...udf('F36', 'WorkMinutes', 'started As Long, ended As Long, pause As Long', 'Long',
    `If ended < started Then
ended = ended + 1440
End If
WorkMinutes = ended - started - pause`,
    [[540, 1020, 30, 450], [1380, 60, 10, 110]]),
  ...udf('F37', 'ReorderPoint', 'daily As Long, lead As Long, safety As Long', 'Long',
    'ReorderPoint = daily * lead + safety',
    [[20, 6, 12, 132], [50000, 4, 0, 200000]]),
  // Receivables, accounting and tax.
  ...udf('F38', 'DiscountedTax', 'price As Currency, rebate As Currency, tax As Currency', 'Currency',
    'DiscountedTax = Round((price - rebate) * tax, 2)',
    [[105, 5, 0.125, 12.5], [6.5, 0, 0.05, 0.32]]),
  ...udf('F39', 'DeductiblePaid', 'loss As Currency, deductible As Currency, ceiling As Currency', 'Currency',
    `If loss <= deductible Then
Exit Function
End If
DeductiblePaid = loss - deductible
If DeductiblePaid > ceiling Then
DeductiblePaid = ceiling
End If`,
    [[800, 100, 500, 500], [100, 100, 500, 0]]),
  ...udf('F40', 'PeriodicInterest', 'principal As Currency, rate As Currency, periods As Long', 'Currency',
    `Dim balance As Currency
Dim i As Long
balance = principal
For i = 1 To periods
balance = balance + Round(balance * rate, 2)
Next i
PeriodicInterest = balance - principal`,
    [[100, 0.1, 3, 33.1], [190, 0.05, 0, 0]]),
  ...udf('F41', 'LatePenalty', 'daysLate As Long, daily As Currency, grace As Long', 'Currency',
    `If daysLate <= grace Then
LatePenalty = 0@
Else
LatePenalty = (daysLate - grace) * daily
End If`,
    [[12, 2.25, 5, 15.75], [-2, 3, 0, 0]]),
  ...udf('F42', 'EscrowRelease', 'paid As Currency, due As Currency, hold As Currency', 'Currency',
    'EscrowRelease = paid - due - hold',
    [[100.01, 60.02, 10.03, 29.96], [20, 25, 2, -7]]),
  ...udf('F43', 'TermMonths', 'startYear As Long, startMonth As Long, endYear As Long', 'Long',
    'TermMonths = DateDiff("m", DateSerial(startYear, startMonth, 1), DateSerial(endYear, 1, 1))',
    [[2024, 8, 2026, 17], [2025, 4, 2024, -15]]),
  ...udf('F44', 'FiscalPeriod', 'yr As Long, mo As Long, firstMonth As Long', 'Long',
    `Dim offsetMonth As Long
offsetMonth = mo - firstMonth
If offsetMonth < 0 Then
yr = yr - 1
offsetMonth = offsetMonth + 12
End If
FiscalPeriod = yr * 10 + Int(offsetMonth / 3) + 1`,
    [[2026, 5, 4, 20261], [2026, 2, 4, 20254]]),
  ...udf('F45', 'AgingBucket', 'yr As Long, mo As Long, dy As Long', 'Long',
    `Select Case DateDiff("d", DateSerial(yr, mo, dy), #3/1/2024#)
Case Is < 0
AgingBucket = 0
Case 0 To 30
AgingBucket = 1
Case Else
AgingBucket = 2
End Select`,
    [[2024, 1, 31, 1], [2024, 1, 30, 2]]),
  // Read-only data ranges.
  ...udf('F46', 'HighestRise', 'series As Range', 'Long',
    `Dim i As Long
Dim delta As Long
For i = 2 To series.Columns.Count
delta = series.Cells(1, i).Value2 - series.Cells(1, i - 1).Value2
If delta > HighestRise Then
HighestRise = delta
End If
Next i`,
    [[4, 7, 12, 5], [15, 14, 7, 0]], 'A2:C2'),
  ...udf('F47', 'OutstandingCount', 'ledger As Range, threshold As Long', 'Long',
    `Dim cell As Range
For Each cell In ledger
If cell.Value2 > threshold Then
OutstandingCount = OutstandingCount + 1
End If
Next`,
    [[50, 70, 40, 2], [5, 7, 7, 0]], 'A2:B2,C2'),
  ...udf('F48', 'BidSpread', 'bids As Range', 'Double',
    `Dim small As Double
Dim large As Double
Dim bid As Range
small = bids.Cells(1, 1).Value2
large = small
For Each bid In bids
If bid.Value2 < small Then
small = bid.Value2
End If
If bid.Value2 > large Then
large = bid.Value2
End If
Next
BidSpread = large - small`,
    [[10.25, 9, 13.5, 4.5], [3, 3, 3, 0]], 'A2:C2'),
  ...udf('F49', 'FundingGap', 'flows As Range', 'Currency',
    `Dim cash As Currency
Dim item As Range
For Each item In flows
cash = cash + CCur(item.Value2)
If cash < 0@ Then
FundingGap = -cash
Exit For
End If
Next item`,
    [[15, -21, 9, 6], [0, 8, -8, 0]], 'A2:C2'),
  ...udf('F50', 'BlendQuote', 'offers As Range, margin As Currency', 'Currency',
    `Dim quote As Currency
quote = CCur(offers.Cells(1, 1).Value2) * 0.75@ + CCur(offers.Cells(1, 2).Value2) * 0.25@
BlendQuote = quote + margin`,
    [[20, 40, 1.5, 26.5], [-4, 8, 0, -1]], 'A2:B2,C2'),
]

export const BUSINESS_CASES: readonly VbaCase[] = Object.freeze([...buttons, ...functions])
