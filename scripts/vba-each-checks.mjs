// Synthetic D6 fixtures. Run only through test-macro-worker's isolated host.
export async function eachChecks(check, sub) {
  const pure = { pure: true }
  const fn = body => 'Function Main() As Long\n' + body + '\nEnd Function'
  const result = value => ({ messages: [], value })
  const edit = (...changes) => ({ messages: [], value: null, changes })
  const one = 'Dim a(-2 To 0) As Long\nDim v As Variant\na(-2) = 1\na(-1) = 2\na(0) = 3\n'
  await check(fn(one + 'For Each v In a\nMain = Main * 10 + v\nNext v'), result(123), pure)
  await check(fn(one + 'For Each v In a\nNext\nMain = v'), result(3), pure)
  await check(fn(one + 'For Each v In a\nv = 99\nExit For\nNext\nMain = a(-2)'), result(1), pure)
  await check(fn(one + 'For Each v In a\nv = 99\nNext\nMain = v'), result(3), pure)
  await check(fn(one + 'For Each v In a\nv = 99\nExit For\nNext\nMain = v'), result(99), pure)
  await check(fn(`Dim a(-1 To 0, 4 To 6) As Long
Dim v As Variant
Dim i As Long
Dim j As Long
For i = -1 To 0
For j = 4 To 6
a(i, j) = (i + 1) * 3 + j - 3
Next
Next
For Each v In a
Main = Main * 10 + v
Next`), result(142536), pure)
  await check(fn(`Dim a(0 To 2) As Variant
Dim v As Variant
a(1) = "abc"
a(2) = "x"
For Each v In a
If Not IsEmpty(v) Then
Main = Main + Len(v)
End If
Next`), result(4), pure)
  await check(fn(one + `Dim w As Variant
For Each v In a
For Each w In a
If w = 3 Then
Exit For
End If
Main = Main + v * w
Next
Next`), result(18), pure)
  await check(fn(one + `Dim i As Long
For i = 1 To 3
Do While True
For Each v In a
Main = Main + i * v
Exit Do
Next
Loop
Next`), result(6), pure)
  await check(fn(one + `Dim i As Long
For Each v In a
For i = 1 To 9
Exit For
Next
Select Case v
Case 2
Exit For
End Select
Main = Main + v
Next`), result(1), pure)
  await check(fn(one + `For Each v In a
Main = Main + Sum(v)
Next`) + `
Private Function Sum(ByVal n As Long) As Long
Dim b(1 To 2) As Long
Dim v As Variant
b(1) = n
b(2) = 1
For Each v In b
Sum = Sum + v
Next
End Function`, result(9), pure)

  const book = { workbook: [['Data', [[1,1,0,1],[1,2,0,2],[2,1,0,3],[2,2,0,4]]], ['Other', [[1,1,0,7]]]] }
  const range = 'Dim c As Range\nFor Each c In Range("A1:B2")\n'
  await check(sub('Dim n As Long\n' + range + 'n = n * 10 + c.Value2\nNext c\nRange("C1").Value = n'), edit([0,0,2,1234]), book)
  await check(sub(`Dim c As Range
With Worksheets(1)
For Each c In .Range("A1:B2")
With c
.Value2 = .Value + 10
End With
Next
.Range("C2").Value = .Cells(2,2).Value
End With`), edit([0,0,0,11],[0,0,1,12],[0,1,0,13],[0,1,1,14],[0,1,2,14]), book)
  await check(sub(`With Worksheets("Other")
With .Range("A1")
.Value = .Value + Range("A1").Value
End With
.Cells(2,1).Value = .Range("A1").Value2
End With`), edit([1,0,0,8],[1,1,0,8]), book)
  await check(sub(`With ActiveSheet
With .Range("C1:D3")
.Value2 = .Rows.Count + .Columns.Count
End With
.Range("A1").ClearContents
End With`), edit([0,0,2,5],[0,0,3,5],[0,1,2,5],[0,1,3,5],[0,2,2,5],[0,2,3,5],[0,0,0,null]), book)
  const bump = '\nPrivate Function Bump(ByRef i As Long) As Long\ni = i + 1\nBump = i\nEnd Function'
  await check(sub(`Dim i As Long
With Cells(Bump(i), 1)
i = 2
.Value = Bump(i)
.Value = .Value + 1
End With`) + bump, edit([0,0,0,4]), book)
  await check(sub(`Dim i As Long
Dim c As Range
With Worksheets(2)
For Each c In .Cells(Bump(i),1)
c.Value = c.Value + 1
Next
.Cells(1,2).Value = i
End With`) + bump, edit([1,0,0,8],[1,0,1,1]), book)
  await check(sub(range + `With c
If .Value = 3 Then
Exit For
End If
.Value = .Value + 5
End With
Next`), edit([0,0,0,6],[0,0,1,7]), book)
  await check(sub(range + `c.Value = Adjust(c.Value)
Next`) + `
Private Function Adjust(ByVal n As Long) As Long
With Worksheets("Other").Range("A1")
Adjust = n + .Value
End With
End Function`, edit([0,0,0,8],[0,0,1,9],[0,1,0,10],[0,1,1,11]), book)
  await check(sub('Dim n As Long\nDim c As Range\nFor Each c In Range("A1:A4096")\nn = n + 1\nNext\nCells(1,2).Value = n'), edit([0,0,1,4096]))
  // A receiver evaluates once even when there are no member operations.
  await check(sub(`Dim i As Long
With Cells(Bump(i),1)
End With
Range("A1").Value = i`) + bump, edit([0,0,0,1]))
  await check(sub(`Dim c As Range
For Each c In Range("A1")
With c
Call .ClearContents()
End With
Next`), edit([0,0,0,null]), book)
  // The two ranges, cursor positions and sheet qualifiers stay independent.
  await check(sub(`Dim c As Range
Dim d As Range
With Worksheets("Other")
For Each c In Range("A1:B1")
For Each d In .Range("A1")
With d
.Value = .Value + c.Value
End With
Next
.Cells(2,1).Value = c.Value
Next
End With`), edit([1,0,0,10],[1,1,0,2]), book)
  await check(fn(one + `For Each v In a
If v = 2 Then
Exit For
End If
Next
a(0) = 6
Main = v + a(0)`), result(8), pure)
  await check(sub('With Worksheets("data")\n.Range("A1").Value = 1\nEnd With'),
    'MacroProtectionError (ambiguous worksheet', { workbook: [['Data', []], ['DATA', []]] })
  await check(sub('With Worksheets("missing")\nEnd With'), 'MacroProtectionError (worksheet')
  await check(sub('With Range("A1:B2")\nMsgBox .Value\nEnd With'), 'MacroUnsupportedError (array read')
  await check(sub('With Cells(0, 1)\nEnd With'), 'MacroProtectionError (range bounds')
  await check(sub('With Range("[remote]Sheet!A1")\nEnd With'), 'MacroUnsupportedError (range address')
  await check(sub('With ActiveSheet\n'.repeat(63) + 'With .Range("C1")\n.Value = 42\n' + 'End With\n'.repeat(64)), edit([0,0,2,42]))
  for (const [body, reason] of [
    ['Dim a(0 To 1) As Long\nDim i As Long\nFor Each i In a\nNext', 'For Each variable'],
    [one + 'For Each v In a\nFor Each v In a\nNext\nNext', 'For Each variable'],
    [one + 'For Each v In a\na(0) = 3\nNext', 'array in use'],
    [one + 'For Each v In (a)\nNext', 'For Each source'],
    [one + 'For Each v In Range("A1")\nNext', 'For Each source'],
    ['Dim i As Long\nFor i = 1 To 2\nFor i = 2 To 3\nNext\nNext', 'counter'],
    ['With ActiveSheet\nWith .Range("A1")\nCall .ClearContents(1)\nEnd With\nEnd With', 'member'],
    ['With 1\nEnd With', 'With receiver'],
    ['With Range("A1")\n.Font.Color = 1\nEnd With', 'member'],
    ['With ActiveSheet\n.Value = 1\nEnd With', 'member'],
    ['With Range("A1")\n.Cells(1,1).Value = 2\nEnd With', 'member'],
    [range + 'Next\nc.Value = 5', 'member'],
    [range + 'MsgBox c\nNext', 'range value'],
    [range + 'c = 1\nNext', 'range value'],
    ['Dim c As Range\nFor Each c In Worksheets(1)\nNext', 'For Each source'],
  ]) await check(sub('If False Then\n' + body + '\nEnd If'), 'MacroUnsupportedError (' + reason)
  await check(fn('If False Then\nWith ActiveSheet\nEnd With\nEnd If'), 'MacroUnsupportedError (With receiver', pure)
  await check(fn('Main = Helper()') + '\nPrivate Function Helper() As Long\n' + range + 'Next\nEnd Function',
    'MacroUnsupportedError (range variable', pure)
  await check(sub('With ActiveSheet\nIf False Then\n.Shell "never"\nEnd If\nEnd With'), 'MacroForbiddenError')
  await check(sub('Dim c As Range\nFor Each c In Range("A1:A4097")\nExit For\nNext'), 'MacroLimitError (range elements')
  await check(sub('Dim c As Range\nFor Each c In Range("A1:A1001")\nc.Value = 1\nNext'), 'MacroLimitError (writes')
  await check(sub('MsgBox "discard"\n' + range + 'c.Value = 1\nNext'), 'MacroProtectionError (read-only cell',
    { workbook: [['Data', [[2,1,1,5]]]] })
  await check(sub(range + 'c.Value = c.Value + 1\nNext'), 'MacroUnsupportedError (unavailable cell',
    { workbook: [['Data', [[1,1,0,2],[1,2,2,null]]]] })
  await check(fn(one + 'Do While True\nFor Each v In a\nNext\nLoop'), 'MacroLimitError (work budget', pure)
  await check(sub('With Range("A1")\n.Value = .Value + 1\nEnd With'), edit([0,0,0,2]), book)
}
