// All coordinates in the optional selection block are 1-based. The active
// cell need not be the first cell of the selected rectangle.
export async function selectionChecks(check, sub) {
  const workbook = [['Other', [[1,1,0,70]]], ['Data', [[2,2,0,2],[2,3,0,3],[3,2,0,4],[3,3,0,5]]]]
  const grid = { workbook, active: 1, pick: [3,3,2,2,3,3] }
  const test = (body, expected, opts = grid) => check(sub(body), expected, opts)
  const edit = (...changes) => ({ messages: [], value: null, changes })
  await test('Range("A1").Value = ActiveCell.Value2', edit([1,0,0,5]))
  await test('ActiveCell.Value2 = Selection.Count', edit([1,2,2,4]))
  await test('With Selection\nActiveCell.Offset(-1,-1).Value2 = .Row + .Column\nEnd With', edit([1,1,1,4]))
  await test('Selection.Value2 = 9', edit([1,1,1,9],[1,1,2,9],[1,2,1,9],[1,2,2,9]))
  await test('Dim c As Range\nDim n As Long\nFor Each c In Selection\nn = n*10+c.Value2\nNext c\nRange("A1").Value = n',
    edit([1,0,0,2345]))
  await test('Range("A1").Value = WorksheetFunction.Sum(Selection)', edit([1,0,0,14]))
  await test('Dim r As Range\nSet r = ActiveCell\nr.ClearContents', edit([1,2,2,null]))
  await test('Dim a() As Variant\na = Selection.Value2\nActiveCell.Value = a(1,1)', edit([1,2,2,2]))
  await test('Range("A1").Value = Selection.Value2', edit([1,0,0,4]), { ...grid, pick: [3,2,3,2,3,2] })
  await test('Range("A1").Value = 5\nMsgBox "discard"\nSelection.ClearContents', 'MacroProtectionError (read-only cell',
    { ...grid, workbook: [['Other', []],['Data', [[3,3,1,9]]]] })
  for (const pick of [[1,1,2,2,3,3],[1,1,1,1,0,1],[1,1,1,1,1,16385],[1,1,1,1,1048577,1],
    [1,1,0,1,1,1],[2,3,1,4,2,3],[1,1,1,1,4097,1]]) {
    await test('MsgBox "bad"', 'MacroProtectionError (selection', { ...grid, pick })
  }
  for (const root of ['Selection','ActiveCell']) {
    await test(root + '.Value = 3', 'MacroUnsupportedError (selection', { workbook })
    await test('Dim ' + root + ' As Long', 'MacroUnsupportedError (ambiguous declaration')
    await test('ActiveSheet.' + root + '.Value = 7', 'MacroUnsupportedError')
    await test('MsgBox ' + root, 'MacroUnsupportedError')
    await test('If False Then\n' + root + '.Select\nEnd If', 'MacroSyntaxError (identifier')
    await check('Function Main() As Long\nMain = ' + root + '.Value\nEnd Function', 'MacroUnsupportedError', { pure: true })
  }
}
