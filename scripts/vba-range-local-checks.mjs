// Synthetic Range locals for test-macro-worker's isolated host.
export async function rangeLocalChecks(check, sub) {
  const book = { workbook: [['Data', [
    [1, 1, 0, 'Key'], [1, 2, 0, 'Qty'],
    [2, 1, 0, 'red'], [2, 2, 0, 10],
    [3, 1, 0, 'green'], [3, 2, 0, 20],
    [4, 1, 0, 'RED'], [4, 2, 0, 30],
  ]], ['Out', [[2, 2, 0, 9]]]] }
  const edit = (...changes) => ({ messages: [], value: null, changes })
  const local = body => sub('Dim r As Range\n' + body)
  const test = (body, expected, options = book) => check(local(body), expected, options)
  const find = word => `Find("${word}", Range("A2"), xlValues, xlWhole, xlByRows, xlNext, False, False, False)`
  const discard = 'Range("D1").Value = 99\nMsgBox "discard"\n'
  const unsupported = 'MacroUnsupportedError'

  // The two variables share live cells, but replacing or releasing one
  // binding does not move or clear the other.
  await test(`Dim saved As Range
If r Is Nothing Then
Set R = Range("B2")
End If
Set saved = r
Range("B2").Value2 = 11
Set r = r.Offset(1, 0)
r.Value = saved.Value2 + 1
Set r = Nothing
If Not r Is Nothing Then
MsgBox "still bound"
ElseIf Not saved Is Nothing Then
saved.Value2 = saved.Value2 + 5
End If`, edit([0, 1, 1, 16], [0, 2, 1, 12]))
  await test(`Dim unset As Range
Set r = Range("B2")
Set r = unset
If r Is Nothing Then
Range("D1").Value = Range("B2").Value
End If`, edit([0, 0, 3, 10]))

  // The captured sheet survives End With. Each step uses the previous
  // coordinates, and the receiver of With stays fixed across a rebind.
  await test(`With Worksheets("Out")
Set r = .Cells(2, 2)
End With
With r
Set r = Cells(2, 2)
.Value = .Value2 + r.Value
End With
Set r = Worksheets(2).Range("B2").Offset(0, 1)
r.Value2 = Worksheets(2).Range("B2").Value`, edit([1, 1, 1, 19], [1, 1, 2, 19]))
  await test(`Set r = Cells(Rows.Count, 2).End(xlUp)
Range("D1").Value = r.Row * 10 + r.Column
Set r = r.Offset(-2, 0).Resize(3, 1)
Range("D2").Value = r.Rows.Count * 100 + r.Columns.Count * 10 + r.Count
Range("D3").Value2 = WorksheetFunction.Sum(r)
r.ClearContents`, edit([0, 0, 3, 42], [0, 1, 3, 313], [0, 2, 3, 60],
    [0, 1, 1, null], [0, 2, 1, null], [0, 3, 1, null]))
  await test(`Dim dest As Range
Set r = Range("B2:B4")
Set dest = Worksheets("Out").Range("A1:A3")
dest.Value2 = r.Value2`, edit([1, 0, 0, 10], [1, 1, 0, 20], [1, 2, 0, 30]))

  // The loop captures its source once. A saved cell keeps its original
  // coordinates after Next and observes edits made later in the loop.
  await test(`Dim cell As Range
Dim first As Range
Set r = Range("B2:B4")
For Each cell In r
If first Is Nothing Then
Set first = cell
Set r = Nothing
End If
cell.Value = cell.Value + 1
Next cell
first.Value = first.Value2 + 100`, edit([0, 1, 1, 111], [0, 2, 1, 21], [0, 3, 1, 31]))

  // Each recursive activation needs its own r. A later call at the same
  // depth must start empty, even when the previous one returned bound.
  await check(local(`Set r = Worksheets("Out").Range("B2")
Range("D1").Value = Walk(4)
Range("D2").Value = Walk(3)
Range("D3").Value = r.Value2`) + `
Private Function Walk(ByVal n As Long) As Long
Dim r As Range
If Not r Is Nothing Then
Walk = -999
Exit Function
End If
Set r = Cells(n, 2)
If n > 2 Then
Walk = Walk(n - 1)
End If
Walk = Walk + r.Value2
End Function`, edit([0, 0, 3, 60], [0, 1, 3, 30], [0, 2, 3, 9]), book)

  // An unwound frame must not lend a saved Range to its next occupant.
  await check(local(`Dim n As Long
On Error Resume Next
n = Probe(0)
n = Probe(1)
Range("D1").Value2 = n`) + `
Private Function Probe(ByVal divisor As Long) As Long
Dim previous As Range
If previous Is Nothing Then
Set previous = Range("B2")
Probe = previous.Value2 / divisor
Else
Probe = -1
End If
End Function`, edit([0, 0, 3, 10]), book)

  // A direct Set captures a hit or replaces a previous hit with Nothing.
  // Misses do not change Err, discard prior edits, or stop later searches.
  await test(`Dim keys As Range
Set keys = Range("A2:A4")
Set r = keys.${find('red')}
If Not r Is Nothing Then
r.Offset(0, 1).Value = r.Row
End If
Set r = keys.${find('blue')}
If r Is Nothing Then
Range("D1").Value = Err.Number
End If
Range("A3").Value = "blue"
Set r = keys.${find('blue')}
r.Value2 = "found"`, edit([0, 3, 1, 4], [0, 0, 3, 0], [0, 2, 0, 'found']))
  await test(`Dim n As Long
On Error Resume Next
n = 1 / 0
Set r = Range("A2:A4").${find('blue')}
If r Is Nothing Then
Set r = Cells(1, 4)
End If
r.Value = Err.Number`, edit([0, 0, 3, 11]))
  // A fault while evaluating the RHS preserves the previous binding.
  await test(`Set r = Range("B2")
On Error Resume Next
Set r = Cells(1 / 0, 2)
r.Value = Err.Number`, edit([0, 1, 1, 11]))
  for (const body of [
    'On Error Resume Next\nr.Value = 1', 'Set r = Range("B2")\nSet r = Nothing\nRange("D2").Value = r.Value',
    'With r\n.Value = 2\nEnd With', 'Dim cell As Range\nFor Each cell In r\nNext cell',
    `Set r = Range("A2:A4").${find('blue')}\nr.ClearContents`,
  ]) await test(discard + body, 'MacroRuntimeError (range not set')
  await test(discard + `Set r = Range("A2:A4").${find('blue')}.Offset(0, 1)`, 'MacroRuntimeError (search result')
  await test(discard + `On Error Resume Next\nSet r = Range("A2:A4").${find('r*')}`, 'MacroUnsupportedError (search wildcard')
  await test(discard + 'On Error Resume Next\nSet r = Range("B2:B4")\nr.Value2 = 0',
    'MacroProtectionError (read-only cell', { workbook: [['Data', [[3, 2, 1, 20]]]] })
  await test(discard + 'On Error Resume Next\nSet r = Cells(0, 1)', 'MacroProtectionError (range bounds')
  await test('Dim cell As Range\nSet r = Range("A1:A4097")\nFor Each cell In r\nExit For\nNext',
    'MacroLimitError (range elements')

  // Binding must reject misuse even in unchosen branches. A Range cannot
  // pass through a scalar, collection, helper argument or pure snapshot.
  for (const [body, reason] of [
    ['Set r = 1', 'statement'],
    ['Set r = Range("B2").Value', 'range source'],
    ['Set r = ActiveSheet', 'range source'],
    ['Set r = New Collection', 'collection target'],
    ['Dim q As Collection\nSet r = q', 'range source'],
    ['Dim v As Variant\nSet v = r', 'range target'],
    ['Dim n As Long\nIf n Is Nothing Then\nEnd If', 'range test'],
    ['r = 1', 'range value'],
    ['Dim v As Variant\nv = r', 'range value'],
    ['r.Font.Color = 1', 'member'],
    ['Set r = Range("A2:A4").Find("red")', 'range source'],
    ['Dim cell As Range\nFor Each cell In r\nSet cell = Nothing\nNext', 'range target'],
    ['Set r = Range("A2:A4")\nFor Each r In Range("B2:B4")\nNext', 'range target'],
  ]) await test('If False Then\n' + body + '\nEnd If', unsupported + ' (' + reason)
  for (const mode of ['ByVal', 'ByRef'])
    await check(local('Set r = Range("B2")\nCall Take(r)') + `\nPrivate Sub Take(${mode} v As Variant)\nEnd Sub`, unsupported, book)
  await check('Function Main() As Long\nDim r As Range\nSet r = Nothing\nEnd Function',
    'MacroUnsupportedError (range variable', { pure: true })
  await check('Function Main(ByVal data As Range) As Long\nDim r As Range\nSet r = data\nMain = r.Value\nEnd Function',
    unsupported, { chain: [[[0, 5], [8, 1, 1], [2, 'Main', 1]]] })

  // A filter hides row 3 across the sheet. A captured rectangle is still
  // subject to access checks, including after a nested call changes visibility.
  const filter = 'Range("A1:B4").AutoFilter 1, "red"\n'
  const filtered = 'MacroUnsupportedError (filtered sheet'
  const before = 'Set r = Range("B3")\n'
  for (const op of ['r.Value = 0', 'Dim n As Long\nn = r.Value2', 'r.ClearContents',
    'With r\n.Value = 0\nEnd With', 'Dim cell As Range\nFor Each cell In r\ncell.Value = 0\nNext'])
    await test(discard + 'On Error Resume Next\n' + before + filter + op, filtered)
  await check(local(before + 'Set r = r.Offset(Hide(), 0)') +
    '\nPrivate Function Hide() As Long\n' + filter + 'Hide = 0\nEnd Function', filtered, book)
  await check(local('Dim n As Long\nSet r = Range("B2:B4")\nn = WorksheetFunction.Index(r, Hide())') +
    '\nPrivate Function Hide() As Long\n' + filter + 'Hide = 2\nEnd Function', filtered, book)
  await test(before + filter + 'ActiveSheet.ShowAllData\nr.Value = r.Value + 1', edit([0, 2, 1, 21]))
  const visible = `Dim cell As Range
Dim data As Range
Set data = Range("A1:B4")
Set r = Range("B2:B4")
data.AutoFilter 1, "red"
For Each cell In r.SpecialCells(xlCellTypeVisible)
`
  await test(visible + 'cell.Value2 = cell.Value2 + 1\nNext cell', {
    ...edit([0, 1, 1, 11], [0, 3, 1, 31]), filter: [0, 0, 0, 3, 1, 2],
  })
  await test(visible + 'Set r = cell\nNext cell', 'MacroUnsupportedError (range source')
  await test(visible + 'ActiveSheet.ShowAllData\nNext cell', 'MacroUnsupportedError (filter changed')
}
