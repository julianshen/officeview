// ThisWorkbook is a syntactic qualifier for the current snapshot only.
export async function thisWorkbookChecks(check, sub) {
  const book = {
    active: 1,
    workbook: [
      ['Orders', [[1,1,1,'Amount'], [2,1,0,4], [3,1,0,6]]],
      ['Report', [[1,1,0,8]]],
    ],
    named: [[0,'Amounts',2,1,3,1]],
    tables: [[0,'Sales',1,1,3,1,['Amount']]],
  }
  const test = (body, expected) => check(sub(body), expected, book)
  const edits = (...changes) => ({ value: null, messages: [], changes })
  const orders = 'ThisWorkbook.Worksheets("Orders")'
  await test('Range("B1").Value2 = ' + orders + '.Cells(2,1).Value2', edits([1,0,1,4]))
  await test('tHiSwOrKbOoK.WORKSHEETS(1).Range("A3").Value = ActiveSheet.Range("A1").Value', edits([0,2,0,8]))
  await test('With ' + orders + '\n.Range("A2").Value = .Range("A3").Value + 1\nEnd With\n' +
    'Range("A1").Value = ThisWorkbook.Worksheets("orders").Range("A2").Value', edits([0,1,0,7], [1,0,0,7]))
  await test('Range("C1:C2").Value2 = ' + orders + '.Range("Amounts").Value2', edits([1,0,2,4], [1,1,2,6]))
  await test(`Dim r As Range
Dim n As Long
For Each r In ${orders}.ListObjects("Sales").DataBodyRange
n = n + r.Value2
Next r
Range("B1").Value2 = n`, edits([1,0,1,10]))
  await test('Dim r As Range\nSet r = ' + orders + '.Range("A2")\nr.Offset(1,0).ClearContents', edits([0,2,0,null]))
  await test('Range("B1").Value = ' + orders + '.UsedRange.Rows.Count', edits([1,0,1,3]))
  await test('ThisWorkbook.Worksheets("Report").Range("B1").Value2 = WorksheetFunction.Sum(' +
    orders + '.Range("A2:A3"))', edits([1,0,1,10]))
  const staged = 'Range("A1").Value = 9\nMsgBox "discard"\n'
  await test(staged + orders + '.Range("A1").Value = 2', 'MacroProtectionError (read-only cell')
  for (const sheet of ['"Other"', '0', '3']) {
    await test(staged + 'ThisWorkbook.Worksheets(' + sheet + ').Range("A2").Value = 9', 'MacroProtectionError (worksheet')
  }
  for (const root of ['ActiveWorkbook', 'ThisWorkbook()', 'Me', 'Application.ThisWorkbook', '(ThisWorkbook)']) {
    await test(root + '.Worksheets(1).Range("A2").Value = 1', 'MacroUnsupportedError')
  }
  for (const target of ['ThisWorkbook', 'ThisWorkbook.Name', 'ThisWorkbook.Path',
    'ThisWorkbook.ActiveSheet.Range("A1").Value', 'ThisWorkbook.Sheets(1).Range("A1").Value',
    'ThisWorkbook.Worksheets(1,2).Range("A1").Value', 'ThisWorkbook.Worksheets(n).Range("A1").Value',
    'ThisWorkbook.Worksheets("Ord" & "ers").Range("A1").Value']) {
    await test('Dim n As Long\nIf False Then\nMsgBox ' + target + '\nEnd If', 'MacroUnsupportedError')
  }
  await test('Dim ThisWorkbook As Long\n' + orders + '.Range("A2").Value = 1', 'MacroUnsupportedError (ambiguous declaration')
  await test('ThisWorkbook.Save', 'MacroForbiddenError')
  await check('Function Main() As Long\nMain = ' + orders + '.Range("A2").Value\nEnd Function',
    'MacroUnsupportedError', { pure: true })
}
