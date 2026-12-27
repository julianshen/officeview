// Synthetic procedures run only in the isolated browser worker.
export async function collectionChecks(check, sub) {
  const pure = { pure: true }
  const fn = (body, type = 'Long', helpers = '') => `Function Main() As ${type}
${body}
End Function${helpers}`
  const ok = (body, value, type, helpers) =>
    check(fn(body, type, helpers), { messages: [], value }, pure)
  const fail = (body, reason, helpers) =>
    check(fn(body, 'Variant', helpers), 'Macro' + reason, pure)
  const auto = 'Dim q As New Collection\n'
  const manual = 'Dim q As Collection\n'
  const empty = 'RuntimeError (uninitialized collection'
  const unsupported = 'UnsupportedError (collection '
  const key = 'X' + 'a'.repeat(63)

  await ok(auto + 'Main = q.Count', 0)
  await ok(manual + `Set q = New Collection
Call q.Add(20, "A-1")
q.Add q("a-1") + 3, "B_2"
q.Add 9
q.Remove "a-1"
Main = q.Item(1) * 100 + q(2) + q.Count`, 2311)
  await ok(auto + `q.Add (2), "${key}"
q.Add 4, "middle"
q.Add 8
Call q.Remove(2)
q.Add 6, "MIDDLE"
Main = q("${key.toUpperCase()}") * 100 + q(2) * 10 + q.Item("middle")`, 286)
  await ok(auto + `q.Add 1, "a"
q.Remove 1
q.Add 2, "a"
q.Add 3
q.Remove q.Count
q.Add 5
Main = q.Count * 100 + q("A") * 10 + q(2)`, 225)
  await ok(auto + `q.Add 42
Set q = Nothing
q.Add 5
Main = q(1)
Set q = New Collection
Main = Main + q.Count`, 5)
  await ok(auto + `Dim n As Long
n = 7
q.Add n
n = 99
q.Add Empty
q.Add True
q.Add #2/29/2024#
q.Add 1.25
q.Add "stored"
If IsEmpty(q(2)) And q.Item(3) Then
Main = q(1) + Day(q(4)) + q(5) + Len(q(6))
End If`, 43.25, 'Double')
  await ok(auto + `q.Add 922337203685477.5807@
q.Add 0.0001@
Main = q.Item(1) - 922337203685477.5806@ = q(2)`, true, 'Boolean')
  await ok(auto + `Dim a(1 To 2) As Long
a(1) = 1
q.Add 12
a(2) = q(a(1))
Call q.Add(a(2) * 2, "total")
Main = q.Item("total")`, 24)
  await ok(auto + `Dim v As Variant
v = 17
For Each v In q
Main = 100
Next
Main = Main + v`, 17)
  const loop = auto + `Dim v As Variant
q.Add 2
q.Add 3
For Each v In q
Main = Main * 10 + v
v = 99
`
  await ok(loop + 'Next v\nMain = Main + v + q(1)', 28)
  await ok(loop + 'Exit For\nNext v\nMain = Main + v + q(1)', 103)
  await ok(auto + `Dim v As Variant
Dim w As Variant
Dim other As New Collection
q.Add 1
q.Add 2
For Each v In q
For Each w In q
other.Add v * 10 + w
Next w
Next v
For Each w In other
Main = Main * 100 + w
Next w`, 11122122)
  await ok(auto + `Dim v As Variant
Dim i As Long
q.Add 3
For i = 1 To 2
Do While True
For Each v In q
Main = Main + v
Exit Do
Next v
Loop
Next i
q.Remove 1
Main = Main + q.Count`, 6)
  await ok(auto + `Dim v As Variant
q.Add 2
q.Add 4
For Each v In q
Main = Main + Twice(v) + v
Next
Main = Main + q(1)`, 20, 'Long', `
Private Function Twice(ByRef a As Variant) As Long
Dim q As New Collection
q.Add a
a = a * 2
Twice = q(1)
End Function`)
  await ok(auto + `Dim n As Long
n = 1
q.Add StepUp(n), MakeKey(n)
Main = q.Item("later") + n`, 5, 'Long', `
Private Function StepUp(ByRef n As Long) As Long
n = n + 1
StepUp = n
End Function
Private Function MakeKey(ByRef n As Long) As String
If n = 2 Then
MakeKey = "later"
Else
MakeKey = "early"
End If
n = n + 1
End Function`)
  await ok('Main = Recur(8)', 36, 'Long', `
Private Function Recur(ByVal n As Long) As Long
Dim q As New Collection
q.Add n, "mine"
If n > 0 Then
Recur = Recur(n - 1)
End If
Recur = Recur + q("mine")
End Function`)

  for (const body of ['Main = q.Count', 'Main = q(1)', 'q.Add 1', 'q.Remove 1',
    'Dim v As Variant\nFor Each v In q\nNext', 'Set q = New Collection\nSet q = Nothing\nq.Add 1'])
    await fail(manual + body, empty)
  for (const body of ['q.Add 1, ""', 'q.Add 1, "1"', 'q.Add 1, "_a"', 'q.Add 1, "bad key"', 'q.Add 1, "é"',
    'q.Add 1, 2', `q.Add 1, "${key}z"`, 'Main = q("1")', 'q.Remove ""'])
    await fail(auto + body, unsupported + 'key')
  for (const index of ['0', '-1', '2', '2147483647'])
    await fail(auto + 'q.Add 1\nMain = q(' + index + ')', 'RuntimeError (collection index')
  for (const index of ['True', '1.5', '1@', '#1/1/2024#', 'Empty'])
    await fail(auto + 'q.Add 1\nq.Remove ' + index, unsupported + 'index')
  await fail(auto + 'q.Add 1, "Sale"\nq.Add 2, "sALE"', 'RuntimeError (duplicate collection key')
  await fail(auto + 'q.Add 1, "a"\nq.Remove 1\nq.Add 2\nMain = q("a")', 'RuntimeError (collection key')
  await fail(auto + 'q.Remove "missing"', 'RuntimeError (collection key')
  for (const body of ['q.Add 3', 'Call q.Remove(1)', 'Set q = Nothing', 'Set q = New Collection'])
    await fail(auto + 'Dim v As Variant\nFor Each v In q\nIf False Then\n' + body + '\nEnd If\nNext', unsupported + 'in use')
  for (const body of ['Call q.Add()', 'Call q.Add(1, "b", 1)', 'Call q.Remove(1, 2)', 'q.Add', 'q.Remove',
    'Main = q(1, 2)', 'Main = q.Item()', 'Main = q.Count()', 'Main = q.Add(1)', 'Main = q.Other', 'Call q.Clear()'])
    await fail(auto + 'If False Then\n' + body + '\nEnd If', unsupported + 'member')
  for (const body of ['Main = q', 'q.Add q', 'q.Count = 2', 'Main = (q).Count'])
    await fail(auto + body, unsupported + 'value')
  await fail(auto + 'q = 1', unsupported + 'assignment')
  await fail(auto + 'q(1) = 1', 'UnsupportedError (indexed assignment')
  await fail(auto + 'With q\nEnd With', 'UnsupportedError (With receiver')
  await fail(auto + 'For Each q In q\nNext', 'UnsupportedError (For Each variable')
  for (const decl of ['', 'Dim q As Long\n', 'Dim q() As Long\n'])
    await fail(decl + 'If False Then\nSet q = New Collection\nEnd If', unsupported + 'target')
  for (const actual of ['q', 'q(1)', 'q.Item(1)'])
    await fail(auto + 'Main = Take(' + actual + ')', 'UnsupportedError (ByRef argument',
      '\nPrivate Function Take(ByRef arg As Variant) As Long\nEnd Function')
  await fail(auto + 'Main = Take(q)', unsupported + 'value',
    '\nPrivate Function Take(ByVal arg As Variant) As Long\nEnd Function')
  await fail(auto + 'Set q = New Dictionary', 'UnsupportedError (statement')
  await fail(auto + 'Set q = CreateObject("x")', 'ForbiddenError (createobject')
  await fail(auto + 'Main = LBound(q)', 'UnsupportedError (array bound')
  await fail(auto + 'ReDim q(1 To 2)', 'UnsupportedError (ReDim target')
  await fail(auto + 'Erase q', 'UnsupportedError (Erase target')
  await fail(auto + 'q.Add 1\nMain = q.Item(1).Value', 'UnsupportedError (unbound member')
  await fail(auto + 'Dim v As Variant\nFor Each v In q\nq.Add 1\nNext', unsupported + 'in use')
  await check(sub('Dim Range As Collection'), 'MacroUnsupportedError (ambiguous declaration')
  await check(sub(auto + 'Dim c As Range\nFor Each c In q\nNext'), 'MacroUnsupportedError (For Each source')
  await check(sub('Worksheets.Add 2'), 'MacroUnsupportedError (member')
  await check(sub(auto + `With Range("A1")
q.Add .Value, "amount"
End With
Range("B1").Value = q("amount") + 1`), { messages: [], value: null, changes: [[0,0,1,6]] },
    { workbook: [['Data', [[1,1,0,5]]]] })
  await check(sub(auto + 'Range("B1").Value = 99\nMsgBox "discard"\nq.Add 3\nq.Remove 2'), 'MacroRuntimeError (collection index')

  const fill = `Dim i As Long
For i = 1 To 1024
q.Add i
Next i
`
  await ok(auto + fill + 'q.Remove 512\nq.Add 9\nMain = q.Count + q(512) + q(1024)', 1546)
  await fail(auto + fill + 'q.Add 1', 'LimitError (collection items')
  const full = auto + `Dim a As New Collection
Dim b As New Collection
Dim c As New Collection
Dim d As New Collection
Dim i As Long
For i = 1 To 1024
q.Add i
a.Add 2
b.Add 3
c.Add i
Next
`
  await ok(full + 'c.Remove 1\nd.Add 42\nMain = q(1024) + c(1) + d.Count', 1027)
  await fail(full + 'd.Add 1', 'LimitError (collection storage')
  await ok(full + 'Set b = Nothing\nd.Add 42\nMain = d(1) + b.Count', 42)
  await fail(full + 'Main = Leaf()', 'LimitError (collection storage', `
Private Function Leaf() As Long
Dim q As New Collection
q.Add 1
End Function`)
  await ok(`Dim i As Long
For i = 1 To 5
Main = Main + Batch()
Next`, 5120, 'Long', `
Private Function Batch() As Long
${auto}${fill}Batch = q.Count
Exit Function
End Function`)
  // The same finite loop fits with a short key but exhausts the work
  // budget with long keys. A comparison must charge more than one step.
  const lookup = k => 'Dim i As Long\nq.Add 1, "' + k + '"\nFor i = 1 To 1000\nMain = Main + q("' + k + '")\nNext'
  await ok(auto + lookup('a'), 1000)
  await check(fn(auto + lookup(key)), 'MacroLimitError (work budget', pure)
}
