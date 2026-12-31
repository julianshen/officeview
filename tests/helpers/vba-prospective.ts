// Written after the V49 runtime was frozen. These are synthetic challenge
// cases, kept separate from the development corpus and from owner evidence.
import { define, type CellValue, type VbaCase } from './vba-cases'

type Example = readonly [CellValue, CellValue, CellValue, CellValue]
function pair(workflow: VbaCase['workflow'], title: string, lines: string[], a: Example, b: Example, args?: string) {
  const entry = lines[0].split(' ')[1].split('(')[0]
  const source = lines.join('\r\n') + '\r\n'
  const base = args
    ? { workflow, entry, source, target: { cell: 'D2' }, formulas: { D2: entry + '(' + args + ')' },
      formulaAction: args.includes(':') ? 'chain' as const : 'direct' as const }
    : { workflow, entry, source, target: { button: title } }
  return [a, b].map(([A2, B2, C2, D2], i) => define(base, i ? 'edge' : 'ordinary',
    { A2, B2, C2, D2: -999, E2: 'Keep', F2: 7 }, { D2 }))
}

export const PROSPECTIVE = Object.freeze([
  ...pair('B51', 'Post reserve', [
    'Sub PostReserve()', 'Dim pool As Currency', 'Dim requested As Currency',
    'pool = CCur(Range("A2").Value2) - CCur(Range("B2").Value2)',
    'requested = CCur(Range("C2").Value2)', 'If pool < requested Then',
    'Range("D2").Value2 = "Hold"', 'Else', 'Range("D2").Value2 = pool - requested',
    'End If', 'End Sub',
  ], [120.25, 20.25, 75, 25], [80, 5, 75.01, 'Hold']),
  ...pair('B52', 'Issue badge', [
    'Sub IssueBadge()', 'Dim parts() As String', 'Dim badge As String',
    'parts = Split(Range("A2").Value2, "/")',
    'badge = UCase(Trim(parts(UBound(parts))))',
    'Range("D2").Value2 = badge & "-" & Right(Range("B2").Value2, 3)',
    'End Sub',
  ], ['Zone/ south', 'id007', 1, 'SOUTH-007'], ['hq', 'ab', 2, 'HQ-ab']),
  ...pair('B53', 'Mark threshold', [
    'Sub MarkThreshold()', 'Dim totals() As Variant', 'Dim i As Long', 'Dim running As Long',
    'totals = Range("A2:C2").Value2',
    'For i = 1 To UBound(totals, 2)', 'running = running + totals(1, i)',
    'If running >= 100 Then', 'Exit For', 'End If', 'Next i',
    'Range("D2").Value2 = i', 'End Sub',
  ], [70, 30, -90, 2], [60, -10, 49, 4]),
  ...pair('B54', 'Set renewal', [
    'Sub SetRenewal()', 'Dim due As Date', 'Dim y As Long',
    'due = DateSerial(Range("A2").Value2, Range("B2").Value2, Range("C2").Value2)',
    'due = DateAdd("m", 3, due)', 'y = Year(due)', 'Range("D2").Value2 = y * 10000 + Month(due) * 100 + Day(due)',
    'End Sub',
  ], [2025, 10, 8, 20260108], [2023, 11, 30, 20240229]),
  ...pair('F51', '', [
    'Function ChargeCap(ByVal units As Long, ByVal fee As Currency, ByVal cap As Currency) As Currency',
    'Dim gross As Currency', 'gross = units * fee',
    'If gross > cap Then', 'ChargeCap = cap', 'Else', 'ChargeCap = gross', 'End If', 'End Function',
  ], [5, 2.75, 20, 13.75], [8, 2.75, 20, 20], 'A2,B2,C2'),
  ...pair('F52', '', [
    'Function LateStreak(ByVal delays As Range) As Long', 'Dim cell As Range', 'Dim streak As Long',
    'For Each cell In delays', 'If cell.Value2 > 0 Then', 'streak = streak + 1', 'Else', 'streak = 0', 'End If',
    'If streak > LateStreak Then', 'LateStreak = streak', 'End If', 'Next cell', 'End Function',
  ], [2, 1, -1, 2], [1, 0, 3, 1], 'A2:C2'),
  ...pair('F53', '', [
    'Function CaseCount(ByVal items As Long, ByVal capacity As Long, ByVal loose As Long) As Long',
    'If capacity = 0 Then', 'CaseCount = -1', 'Exit Function', 'End If',
    'CaseCount = -Int(-(items + loose) / capacity)', 'End Function',
  ], [20, 6, 1, 4], [20, 0, 1, -1], 'A2,B2,C2'),
  ...pair('F54', '', [
    'Function SpreadBand(ByVal samples As Range, ByVal tolerance As Long) As Long',
    'Dim delta As Long', 'delta = Abs(samples.Cells(1, 1).Value2 - samples.Cells(1, 2).Value2)',
    'If delta > tolerance Then', 'SpreadBand = delta - tolerance', 'Else', 'SpreadBand = 0',
    'End If', 'End Function',
  ], [85, 103, 5, 13], [7, 3, 4, 0], 'A2:B2,C2'),
])
