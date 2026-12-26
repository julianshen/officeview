// Synthetic E2 bulk range/array fixtures. Run only through
// test-macro-worker's isolated host.
export async function bulkChecks(check, sub) {
  const pure = { pure: true }
  const fn = body => 'Function Main() As Long\n' + body + '\nEnd Function'
  const edit = (...changes) => ({ messages: [], value: null, changes })

  const book = { workbook: [['Data', [[1, 1, 0, 1], [1, 2, 0, 2], [2, 1, 0, 3], [2, 2, 0, 4]]]] }

  // Bulk read then bulk write back, first-write order row-major.
  await check(sub(`Dim data() As Variant
data = Range("A1:B2").Value2
Range("C1:D2").Value2 = data`), edit([0, 0, 2, 1], [0, 0, 3, 2], [0, 1, 2, 3], [0, 1, 3, 4]), book)

  // The B13 shape at fixture scale: transform column 2 in the array, then
  // write the whole array beside the source.
  await check(sub(`Dim data() As Variant
Dim r As Long
data = Range("A1:B2").Value2
For r = 1 To 2
data(r, 2) = data(r, 1) * data(r, 2)
Next r
Range("C1:D2").Value2 = data`), edit([0, 0, 2, 2], [0, 0, 3, 6], [0, 1, 2, 4], [0, 1, 3, 20]),
    { workbook: [['Data', [[1, 1, 0, 2], [1, 2, 0, 3], [2, 1, 0, 4], [2, 2, 0, 5]]]] })

  // A fixed 2D Variant array with nonzero lower bounds writes by shape,
  // and its elements stay readable by absolute subscript.
  await check(sub(`Dim a(0 To 1, 5 To 6) As Variant
a(0, 5) = 7
a(0, 6) = 8
a(1, 5) = 9
a(1, 6) = 10
Range("A1:B2").Value2 = a
Range("C1").Value = a(1, 6)`), edit([0, 0, 0, 7], [0, 0, 1, 8], [0, 1, 0, 9], [0, 1, 1, 10], [0, 0, 2, 10]))

  // Date-styled cells: .Value reads Date elements, .Value2 reads raw serials.
  // The absent B1 cell reads as Empty in both.
  const dated = { workbook: [['Data', [[1, 1, 4, 45351], [2, 1, 0, 4]]]] }
  await check(sub(`Dim data() As Variant
data = Range("A1:B2").Value
Range("C1:D2").Value2 = data
Range("E1").Value = Day(data(1, 1))
Range("E2").Value = IsEmpty(data(1, 2))`),
    edit([0, 0, 2, 45351], [0, 0, 3, null], [0, 1, 2, 4], [0, 1, 3, null], [0, 0, 4, 29], [0, 1, 4, true]), dated)
  await check(sub(`Dim data() As Variant
data = Range("A1:B2").Value2
Range("C1:D2").Value2 = data
Range("E1").Value = data(1, 1)`),
    edit([0, 0, 2, 45351], [0, 0, 3, null], [0, 1, 2, 4], [0, 1, 3, null], [0, 0, 4, 45351]), dated)

  // Exactly 4096 cells read, then the last row is written.
  await check(sub(`Dim data() As Variant
data = Range("A1:A4096").Value2
Range("B4096").Value = UBound(data, 1)`), edit([0, 4095, 1, 4096]))

  // Rollback: a late protected target cell discards the staged bulk write.
  await check(sub(`MsgBox "discard"
Dim data() As Variant
data = Range("A1:B2").Value2
Range("C1:D2").Value2 = data`),
    'MacroProtectionError (read-only cell',
    { workbook: [['Data', [[1, 1, 0, 1], [1, 2, 0, 2], [2, 1, 0, 3], [2, 4, 1, 9]]]] })

  // Limits: a bulk read past 4096 cells, and a bulk write past 1000 cells.
  await check(sub('Dim data() As Variant\ndata = Range("A1:A4097").Value2'), 'MacroLimitError (array elements')
  await check(sub(`Dim data() As Variant
data = Range("A1:A1001").Value2
Range("B1:B1001").Value2 = data`), 'MacroLimitError (writes')

  // Shape mismatches between the array and the target range.
  await check(sub(`Dim data() As Variant
data = Range("A1:B2").Value2
Range("C1:E2").Value2 = data`), 'MacroRuntimeError (array shape', book)
  await check(sub(`Dim data() As Variant
ReDim data(1 To 4)
Range("A1:B2").Value2 = data`), 'MacroRuntimeError (array rank')
  await check(sub(`Dim data(1 To 2, 1 To 3) As Variant
data(1, 1) = 1
Range("A1:B2").Value2 = data`), 'MacroRuntimeError (array shape')

  // Unallocated dynamic arrays cannot be read or written in bulk.
  await check(sub('Dim data() As Variant\nDim x As Long\nx = data(1, 1)'), 'MacroRuntimeError (unallocated array')
  await check(sub('Dim data() As Variant\nRange("A1").Value2 = data'), 'MacroRuntimeError (unallocated array')
  await check(sub('Dim data() As Variant\nDim v As Variant\nFor Each v In data\nNext'), 'MacroRuntimeError (unallocated array')

  // Resizing or replacing a source under For Each is refused at bind time,
  // even in a dead branch (collection in-use refusals mirror this).
  for (const body of [
    'Dim data() As Variant\nDim v As Variant\ndata = Range("A1:B2").Value2\nFor Each v In data\ndata = Range("A1:B2").Value2\nNext',
    'Dim data() As Variant\nDim v As Variant\nReDim data(1 To 2, 1 To 2)\nFor Each v In data\nReDim data(1 To 2, 1 To 2)\nNext',
    'Dim data() As Variant\nDim v As Variant\ndata = Range("A1:B2").Value\nFor Each v In data\nErase data\nNext',
  ]) await check(sub('If False Then\n' + body + '\nEnd If'), 'MacroUnsupportedError (array in use')

  // Pure functions cannot read worksheets in bulk.
  await check(fn('Dim data() As Variant\ndata = Range("A1:B2").Value2\nMain = data(1, 1)'), 'MacroUnsupportedError (unbound member', pure)

  // A rectangle copied to an overlapping destination reads original values.
  // Delivery order follows the first write, which can be bottom-right first.
  for (const [from, to, row, col, reverse] of [
    ['B2:C3', 'B3:C4', 2, 1, true], ['B2:C3', 'C2:D3', 1, 2, true],
    ['B2:C3', 'A3:B4', 2, 0, true], ['B2:C3', 'C1:D2', 0, 2, false],
    ['B2:C3', 'B2:C3', 1, 1, false], ['B2:C3', 'G7:H8', 6, 6, true],
  ]) {
    const cells = [[0, row, col, 3], [0, row, col + 1, 4], [0, row + 1, col, 5], [0, row + 1, col + 1, 6]]
    await check(sub('Range("' + to + '").Value2 = Range("' + from + '").Value2'),
      edit(...(reverse ? cells.reverse() : cells)), { workbook: [['Data', [[2,2,0,3],[2,3,0,4],[3,2,0,5],[3,3,0,6]]]] })
  }
  await check(sub('Worksheets("Out").Range("A1:B2").Value = Range("A1:B2").Value'),
    edit([1,0,0,1], [1,0,1,2], [1,1,0,3], [1,1,1,4]), { workbook: [...book.workbook, ['Out', []]] })
  await check(sub('Cells(Pick(), 2).Value = Range("A1").Value') + '\nFunction Pick() As Long\nRange("A1").Value = 9\nPick = 1\nEnd Function',
    edit([0,0,0,9], [0,0,1,1]), book)
  await check(sub('Range("A1:B2").Value = Range("A1").Value'), edit([0,0,0,1], [0,0,1,1], [0,1,0,1], [0,1,1,1]), book)
  await check(sub('Range("B1:B2").Value = Range("A1:A3").Value'), 'MacroRuntimeError (array shape', book)
  await check(sub('Range("B1:B4097").Value = Range("A1:A4097").Value'), 'MacroLimitError (range elements')
  await check(sub('Dim a() As Variant\na = Range("A1").Value'), 'MacroRuntimeError (array shape', book)
  await check(sub('Dim a() As Long\na = Range("A1:B2").Value'), 'MacroUnsupportedError (assignment', book)
  await check(sub('Dim a(1 To 2, 1 To 2) As Variant\na = Range("A1:B2").Value'), 'MacroUnsupportedError (assignment', book)
  await check(sub('Dim a() As Variant\nRange("C1:D2").Value = a'), 'MacroRuntimeError (unallocated array')
  await check(sub('Range("Z1").Value = 1\nRange("A1:B1").Value = Range("A2:B2").Value'), 'MacroUnsupportedError (unavailable cell',
    { workbook: [['Data', [[2,2,2,null]]]] })
  await check(sub('Dim a() As Variant\na = Range("A1:B1").Value2\nRange("A2:B2").Value = a'), 'MacroUnsupportedError (worksheet date',
    { workbook: [['Data', [[1,2,0,60],[2,2,4,61]]]] })
  await check(sub(`Dim a() As Variant
With Range("A1:B1")
a = .Value
End With
Range("A2:B2").Value = a
Range("A3:B3").Value = a
Range("A4").Value = Day(a(1, 1))
Range("B4").Value = LBound(a, 1) + UBound(a, 2)`),
    edit([0,1,0,43889],[0,1,1,'ok'],[0,2,0,43889],[0,2,1,'ok'],[0,3,0,29],[0,3,1,3]),
    { epoch: 1, workbook: [['Data', [[1,1,4,43889],[1,2,0,'ok']]]] })
  await check(sub(`Dim a() As Variant
Dim b() As Variant
Dim item As Variant
Dim k As Long
a = Range("A1:B2").Value2
b = Range("A1:A2").Value2
For Each item In b
a = Range("A1:B1").Value2
k = k * 10 + item
Next
ReDim Preserve a(1 To 1, 1 To 3)
a(1, 3) = k
Range("D1:F1").Value = a`), edit([0,0,3,1],[0,0,4,2],[0,0,5,13]), book)
  await check(sub('Range("B1:B1000").Value2 = Range("A1:A1000").Value2'),
    edit(...Array.from({ length: 1000 }, (_, i) => [0, 999 - i, 1, null])))
}
