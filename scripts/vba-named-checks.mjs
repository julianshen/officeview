// Synthetic E3 named range fixtures. Run only through test-macro-worker's
// isolated host. Names are [sheet from 0, name, row, column, last row, last column].
export async function namedChecks(run) {
  const sub = body => 'Sub Main()\n' + body + '\nEnd Sub'
  const edit = (...changes) => ({ messages: [], value: null, changes })
  const deposits = [0, 'Deposits', 2, 2, 4, 2], posted = [0, 'Posted', 2, 3, 4, 3], total = [0, 'Total', 2, 4, 2, 4]
  const book = {
    workbook: [['Data', [[1,1,0,5],[2,2,0,10],[3,2,0,20],[4,2,0,30]]], ['Out', [[1,1,0,7]]]],
    named: [deposits, posted, total, [0, 'Rate', 1, 1, 1, 1], [1, 'Rate', 2, 2, 2, 2], [1, 'Summary', 1, 1, 1, 2]],
  }
  const test = (body, expected, options = book) => run(sub(body), expected, options)

  // The deposit button: iterate a named column and write a named cell.
  await test(`Dim c As Range
Dim n As Long
For Each c In Range("Deposits")
n = n + c.Value
Next c
Range("Total").Value = n`, edit([0,1,3,60]))
  // Lookup ignores case on both sides. Every worksheet receiver works.
  for (const owner of ['', 'ActiveSheet.', 'Worksheets(1).', 'Worksheets("data").']) {
    for (const name of ['Total', 'tOTAL']) await test(owner + 'Range("' + name + '").Value2 = 9', edit([0,1,3,9]))
  }
  await test('Range("Total").Value = 1', edit([0,1,3,1]), { ...book, named: [[0, 'tOtAl', 2, 4, 2, 4]] })

  // A name belongs to its receiver sheet, even when another sheet has it.
  await test('Worksheets("Out").Range("Rate").Value = Range("Rate").Value', edit([1,1,1,5]))
  await test('With Worksheets("Out")\n.Range("Rate").Value = 3\n.Range("Summary").Value = 4\nEnd With',
    edit([1,1,1,3], [1,0,0,4], [1,0,1,4]))
  await test('Range("Summary").Value = 1', 'MacroUnsupportedError (range address')
  await test('Worksheets("Out").Range("Deposits").Value = 1', 'MacroUnsupportedError (range address')
  await test('With Worksheets(2)\n.Range("Total").Value = 1\nEnd With', 'MacroUnsupportedError (range address')

  // Captured receivers, counts, scalar fills and clearing.
  await test(`With Range("Deposits")
Range("Total").Value = .Rows.Count * 10 + .Columns.Count
.ClearContents
End With`, edit([0,1,3,31], [0,1,1,null], [0,2,1,null], [0,3,1,null]))
  await test('Range("Posted").Value = "ok"', edit([0,1,2,'ok'], [0,2,2,'ok'], [0,3,2,'ok']))
  await test('Call Range("Total").ClearContents()', edit([0,1,3,null]))

  // Bulk transfers. A column copied one to the right is delivered bottom up.
  await test(`Dim a() As Variant
Dim r As Long
a = Range("Deposits").Value2
For r = 1 To 3
a(r, 1) = a(r, 1) + r
Next r
Range("Posted").Value2 = a`, edit([0,1,2,11], [0,2,2,22], [0,3,2,33]))
  await test('Range("Posted").Value = Range("Deposits").Value', edit([0,3,2,30], [0,2,2,20], [0,1,2,10]))
  await test('Range("Posted").Value = Range("B2:B4").Value', edit([0,3,2,30], [0,2,2,20], [0,1,2,10]))
  await test('Range("Summary").Value = Range("Deposits").Value', 'MacroUnsupportedError (range address')
  await test('Worksheets("Out").Range("Summary").Value = Range("Deposits").Value', 'MacroRuntimeError (array shape')
  await test('MsgBox Range("Deposits").Value', 'MacroUnsupportedError (array read')

  // Names never bypass cell protection, limits or whole-run rollback.
  await test('Range("Total").Value = 1\nRange("Deposits").Value = 2', 'MacroProtectionError (read-only cell',
    { workbook: [['Data', [[4,2,1,30]]]], named: [deposits, total] })
  await test('Range("Total").Value = Range("Rate").Value', 'MacroUnsupportedError (unavailable cell',
    { workbook: [['Data', [[1,1,2,null]]]], named: [total, [0, 'Rate', 1, 1, 1, 1]] })
  const all = { named: [[0, 'Everything', 1, 1, 1048576, 16384]] }
  await test('Dim c As Range\nFor Each c In Range("Everything")\nNext', 'MacroLimitError (range elements', all)
  await test('Range("Everything").ClearContents', 'MacroLimitError', all)
  await test('MsgBox "x"', { messages: ['x'], value: null }, all)

  // Only an exact literal name is accepted, never a formula or reference.
  for (const name of ['Missing', '', ' Deposits', 'Deposits ', '=Deposits', 'Data!Deposits', '[Other]Data!Deposits',
    'Deposits,Total', 'Deposits:Total', 'SUM(Deposits)', 'D'.repeat(65), 'constructor', '__proto__', 'Depo\u017fits']) {
    await test('Range("' + name + '").Value = 1', 'MacroUnsupportedError (range address')
  }
  await test('Range("Deposits").Value = 1', 'MacroUnsupportedError (range address', {})
  await test('Range("Depo" & "sits").Value = 1', 'MacroUnsupportedError')
  await test('Dim x As String\nx = "Deposits"\nRange(x).Value = 1', 'MacroUnsupportedError')
  await run('Function Main() As Double\nMain = Range("Rate").Value\nEnd Function', 'MacroUnsupportedError', { pure: true })

  // The complete table is checked, including entries the macro never uses.
  for (const [entry, reason] of [
    [[0, 'dEPOSITS', 1, 1, 1, 1], 'duplicate name'],
    [[2, 'Other', 1, 1, 1, 1], 'named range'], [[4294967295, 'Other', 1, 1, 1, 1], 'named range'],
    [[0, 'Other', 0, 1, 1, 1], 'named range'], [[0, 'Other', 1, 0, 1, 1], 'named range'],
    [[0, 'Other', 2, 1, 1, 1], 'named range'], [[0, 'Other', 1, 2, 1, 1], 'named range'],
    [[0, 'Other', 1, 1, 1048577, 1], 'named range'], [[0, 'Other', 1, 1, 1, 16385], 'named range'],
    [[0, 'Other', 1, 1, 4294967295, 1], 'named range'],
    [[0, 'A1', 1, 1, 1, 1], 'named range'], [[0, 'Two words', 1, 1, 1, 1], 'named range'], [[0, '', 1, 1, 1, 1], 'named range'],
    // Uppercasing would turn each of these into an ASCII name.
    [[0, 'Gro\u00df', 1, 1, 1, 1], 'named range'], [[0, 'Depo\u017fits', 1, 1, 1, 1], 'named range'], [[0, 'L\u0131st', 1, 1, 1, 1], 'named range'],
  ]) await test('MsgBox "discard"', 'MacroProtectionError (' + reason, { ...book, named: [...book.named, entry] })

  // A full table loads, and repeated lookups do not scan it.
  const names = n => Array.from({ length: n }, (_, i) => [0, 'Name_' + i, i + 1, 1, i + 1, 1])
  await test(`Dim i As Long
Dim n As Long
For i = 1 To 500
n = n + Range("Name_255").Value
Next i
Range("Name_0").Value = n`, edit([0,0,0,1500]), { workbook: [['Data', [[256,1,0,3]]]], named: names(256) })
  await test('MsgBox "discard"', 'MacroProtectionError (named ranges', { named: names(257) })
}
