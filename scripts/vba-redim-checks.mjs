// Synthetic D7 dynamic array, ReDim [Preserve], and Erase checks for invocation
// inside scripts/test-macro-worker.mjs.
export async function redimChecks(check, sub) {
  const pure = { pure: true }
  const fn = body => 'Function Main() As Long\n' + body + '\nEnd Function'
  const result = value => ({ messages: [], value })
  const edit = (...changes) => ({ messages: [], value: null, changes })

  // Reallocation can move the array currently being traversed. Its next cell
  // and the last control value must still come from that array.
  await check(sub(`Dim a() As Long
Dim b() As Currency
Dim v As Variant
Dim n As Long
Dim total As Currency
ReDim a(1 To 1)
ReDim b(1 To 2)
b(1) = -1.25@
b(2) = 2.5@
For Each v In b
total = total + v
n = n + 1
ReDim Preserve a(1 To n + 2)
a(n) = n
Next
Range("A1").Value = total
Range("A2").Value = v
Erase a
Range("A3").Value = b(1)`), { messages: [], value: null, changes: [[0,0,0,1.25],[0,1,0,2.5],[0,2,0,-1.25]], currency: ['A1', 'A2', 'A3'] })

  // Moving in the other direction also has to refresh the iterator.
  await check(fn(`Dim a() As Long
Dim b() As Long
Dim v As Variant
ReDim a(1 To 4)
ReDim b(1 To 3)
b(1) = 1
b(2) = 2
b(3) = 3
For Each v In b
If v = 1 Then
ReDim Preserve a(1 To 3)
Else
Erase a
End If
Main = 10 * Main + v
Next`), result(123), pure)

  // Both endpoints can read the old allocation until the last bound returns.
  await check(fn(`Dim a() As Long
ReDim a(-1 To 0)
a(-1) = 2
a(0) = 5
ReDim Preserve a(LBound(a) To UBound(a) + a(-1))
Main = a(0) + UBound(a) + a(2)`), result(7), pure)
  await check(fn(`Dim a() As Long
ReDim a(-2147483648 To -2147483648)
a(-2147483648) = 3
ReDim Preserve a(-2147483648 To -2147483647)
Main = a(-2147483648) + a(-2147483647)`), result(3), pure)
  await check(sub('Dim a() As Long\nReDim a(-2147483648 To 2147483647)'), 'MacroLimitError (array elements')
  await check(sub('Dim a() As Long\nReDim a(1 To 0)'), 'MacroRuntimeError (array bounds')
  await check(fn('Dim a() As Long\nIf False Then\nReDim a(1 To Cells(1,1).Value)\nEnd If'),
    'MacroUnsupportedError (unbound member', pure)
  await check(sub('Dim a() As Long\nIf False Then\nReDim a(1 To 3)\na(1,1,1) = 5\nEnd If'),
    'MacroUnsupportedError (array rank')
  // Each resize shifts the other live allocation. Relocation must spend
  // the same budget as initialization, even when only one element grows.
  await check(sub(`Dim a() As Long
Dim b() As Long
Dim i As Long
ReDim a(1 To 1)
ReDim b(1 To 4000)
For i = 1 To 16
ReDim Preserve a(1 To 2)
ReDim Preserve a(1 To 1)
Next`), 'MacroLimitError (work budget')

  // 1D dynamic array lifecycle: dynamic signed Long bounds (including Variant
  // holding Long), LBound/UBound, ReDim Preserve grow/shrink/regrow ensuring
  // preserved values stay intact and shrunk tail never resurrects.
  await check(fn(`Dim a() As Long
Dim lo As Long
Dim hi As Long
Dim vhi As Variant
Dim i As Long
lo = -2
hi = 1
ReDim a(lo To hi)
If LBound(a) <> -2 Or UBound(a) <> 1 Or LBound(a, 1) <> -2 Or UBound(a, 1) <> 1 Then
Main = -1
Exit Function
End If
For i = -2 To 1
a(i) = (i + 3) * 10
Next i
vhi = 3
ReDim Preserve a(lo To vhi)
If LBound(a) <> -2 Or UBound(a) <> 3 Or a(2) <> 0 Or a(3) <> 0 Then
Main = -2
Exit Function
End If
a(2) = 50
a(3) = 60
ReDim Preserve a(-2 To 0)
If LBound(a) <> -2 Or UBound(a) <> 0 Then
Main = -3
Exit Function
End If
ReDim Preserve a(-2 To 2)
If a(1) <> 0 Or a(2) <> 0 Then
Main = -4
Exit Function
End If
Main = a(-2) + a(-1) + a(0) + UBound(a)`), result(62), pure)

  // ReDim Preserve as first allocation (unallocated and post-Erase), same-size
  // Preserve no-op, 0 To 0 single element, and near-extreme signed Long bounds.
  await check(fn(`Dim a() As Long
Dim b() As Long
Dim c() As Long
Erase a
ReDim Preserve a(0 To 0)
a(0) = 7
ReDim Preserve a(0 To 0)
ReDim Preserve a(0 To 2)
a(2) = 11
Erase a
ReDim Preserve a(-1 To 1)
If a(-1) <> 0 Or a(0) <> 0 Or a(1) <> 0 Then
Main = -1
Exit Function
End If
a(-1) = 5
ReDim b(2147483645 To 2147483646)
b(2147483645) = 13
ReDim Preserve b(2147483645 To 2147483647)
If b(2147483647) <> 0 Then
Main = -2
Exit Function
End If
b(2147483647) = 17
ReDim c(-2147483647 To -2147483646)
c(-2147483647) = 19
ReDim Preserve c(-2147483647 To -2147483645)
If c(-2147483645) <> 0 Then
Main = -3
Exit Function
End If
c(-2147483645) = 23
Main = a(-1) + b(2147483645) + b(2147483647) + c(-2147483647) + c(-2147483645) + LBound(a) + UBound(a)`), result(77), pure)

  // 2D dynamic array with asymmetric signed bounds: ReDim Preserve grow, shrink,
  // and regrow verifying every (r, c) element and fresh default initialization.
  await check(fn(`Dim m() As Long
Dim r As Long
Dim c As Long
ReDim m(-1 To 1, 2 To 4)
For r = -1 To 1
For c = 2 To 4
m(r, c) = (r + 5) * 100 + c
Next c
Next r
ReDim Preserve m(-1 To 1, 2 To 6)
If LBound(m, 1) <> -1 Or UBound(m, 1) <> 1 Or LBound(m, 2) <> 2 Or UBound(m, 2) <> 6 Then
Main = -1
Exit Function
End If
For r = -1 To 1
For c = 2 To 4
If m(r, c) <> (r + 5) * 100 + c Then
Main = -2
Exit Function
End If
Next c
For c = 5 To 6
If m(r, c) <> 0 Then
Main = -3
Exit Function
End If
m(r, c) = 999
Next c
Next r
ReDim Preserve m(-1 To 1, 2 To 3)
If UBound(m, 2) <> 3 Then
Main = -4
Exit Function
End If
For r = -1 To 1
For c = 2 To 3
If m(r, c) <> (r + 5) * 100 + c Then
Main = -5
Exit Function
End If
Next c
Next r
ReDim Preserve m(-1 To 1, 2 To 5)
For r = -1 To 1
For c = 4 To 5
If m(r, c) <> 0 Then
Main = -6
Exit Function
End If
Next c
Next r
Main = m(-1, 2) + m(0, 3) + m(1, 2) + m(1, 3)`), result(2110), pure)

  // Plain ReDim resets values, changes lower bounds, and switches rank
  // (1D -> 2D -> 1D), plus Erase followed by 2D ReDim Preserve first allocation.
  await check(fn(`Dim a() As Long
ReDim a(1 To 3)
a(1) = 11
a(2) = 22
a(3) = 33
ReDim a(-1 To 1)
If a(-1) <> 0 Or a(0) <> 0 Or a(1) <> 0 Then
Main = -1
Exit Function
End If
a(0) = 44
ReDim a(0 To 1, 5 To 6)
If LBound(a, 1) <> 0 Or UBound(a, 1) <> 1 Or LBound(a, 2) <> 5 Or UBound(a, 2) <> 6 Then
Main = -2
Exit Function
End If
If a(0, 5) <> 0 Or a(1, 6) <> 0 Then
Main = -3
Exit Function
End If
a(1, 5) = 55
ReDim a(10 To 12)
If LBound(a) <> 10 Or UBound(a) <> 12 Or a(10) <> 0 Or a(11) <> 0 Or a(12) <> 0 Then
Main = -4
Exit Function
End If
a(12) = 66
Erase a
ReDim Preserve a(1 To 2, 1 To 2)
If a(1, 1) <> 0 Or a(2, 2) <> 0 Then
Main = -5
Exit Function
End If
a(2, 1) = 77
ReDim Preserve a(1 To 2, 1 To 3)
If a(2, 1) <> 77 Or a(2, 3) <> 0 Then
Main = -6
Exit Function
End If
Main = a(2, 1) + UBound(a, 2)`), result(80), pure)

  // All 6 scalar types: initial defaults on ReDim, preservation & new defaults
  // across ReDim Preserve, exact 64-bit Currency precision, Variant retyping,
  // and Button Sub cell output.
  await check(sub(`Dim lg() As Long
Dim db() As Double
Dim cy() As Currency
Dim st() As String
Dim bo() As Boolean
Dim va() As Variant
ReDim lg(1 To 2)
ReDim db(1 To 2)
ReDim cy(1 To 2)
ReDim st(1 To 2)
ReDim bo(1 To 2)
ReDim va(1 To 2)
If lg(1) <> 0 Or db(1) <> 0.0 Or cy(1) <> 0@ Or Len(st(1)) <> 0 Or bo(1) Or Not IsEmpty(va(1)) Then
MsgBox "bad-default"
Exit Sub
End If
lg(1) = -7
db(1) = 1.25
cy(1) = 922337203685477.5806@
cy(2) = 0.0001@
st(1) = "alpha"
bo(1) = True
va(1) = "hello"
va(2) = 12.34@
ReDim Preserve lg(1 To 3)
ReDim Preserve db(1 To 3)
ReDim Preserve cy(1 To 3)
ReDim Preserve st(1 To 3)
ReDim Preserve bo(1 To 3)
ReDim Preserve va(1 To 3)
If lg(3) <> 0 Or db(3) <> 0.0 Or cy(3) <> 0@ Or Len(st(3)) <> 0 Or bo(3) Or Not IsEmpty(va(3)) Then
MsgBox "bad-grow-default"
Exit Sub
End If
If cy(1) + cy(2) <> 922337203685477.5807@ Then
MsgBox "bad-currency"
Exit Sub
End If
va(1) = 42
Cells(1, 1).Value = lg(1)
Cells(1, 2).Value = db(1)
Cells(1, 3).Value = cy(2) * 10000
Cells(1, 4).Value = st(1) & ":" & st(3)
Cells(1, 5).Value = bo(1)
Cells(1, 6).Value = va(1)
Cells(1, 7).Value = va(2)`),
  { ...edit([0, 0, 0, -7], [0, 0, 1, 1.25], [0, 0, 2, 1], [0, 0, 3, 'alpha:'], [0, 0, 4, true], [0, 0, 5, 42], [0, 0, 6, 12.34]), currency: ['C1', 'G1'] })

  // Erase on fixed arrays resets all 6 scalar types (1D and 2D) to defaults
  // while keeping declared bounds intact and writable.
  await check(fn(`Dim lg(1 To 2) As Long
Dim db(0 To 1) As Double
Dim cy(1 To 2) As Currency
Dim st(1 To 2) As String
Dim bo(1 To 2) As Boolean
Dim va(-1 To 0, 1 To 2) As Variant
lg(1) = 9
lg(2) = 8
db(0) = 2.5
cy(1) = 3.25@
st(1) = "old"
bo(2) = True
va(-1, 1) = "x"
va(0, 2) = 77
Erase lg
Erase db
Erase cy
Erase st
Erase bo
Erase va
If LBound(lg) <> 1 Or UBound(lg) <> 2 Or LBound(va, 1) <> -1 Or UBound(va, 1) <> 0 Or LBound(va, 2) <> 1 Or UBound(va, 2) <> 2 Then
Main = -1
Exit Function
End If
If lg(1) <> 0 Or lg(2) <> 0 Or db(0) <> 0.0 Or cy(1) <> 0@ Or Len(st(1)) <> 0 Or bo(2) Or Not IsEmpty(va(-1, 1)) Or Not IsEmpty(va(0, 2)) Then
Main = -2
Exit Function
End If
lg(2) = 15
va(0, 2) = 27
Main = lg(2) + va(0, 2)`), result(42), pure)

  // Mixed live arrays in the same frame: fixed + multiple dynamic arrays resize,
  // change rank, and erase independently without disturbing siblings.
  await check(fn(`Dim fixA(1 To 3) As Long
Dim dynA() As Long
Dim dynB() As String
fixA(1) = 100
fixA(2) = 200
fixA(3) = 300
ReDim dynA(0 To 2)
ReDim dynB(1 To 2)
dynA(0) = 1
dynA(1) = 2
dynA(2) = 3
dynB(1) = "ab"
dynB(2) = "cde"
ReDim Preserve dynA(0 To 4)
dynA(4) = 9
ReDim Preserve dynB(1 To 3)
dynB(3) = "f"
Erase dynA
ReDim dynA(1 To 2, 1 To 2)
dynA(2, 2) = 50
Erase fixA
fixA(2) = 7
Main = fixA(1) + fixA(2) + fixA(3) + dynA(2, 2) + Len(dynB(1)) + Len(dynB(2)) + Len(dynB(3))`), result(63), pure)

  // Repeated lifecycle exceeding 8192 cumulative elements proves Erase and plain
  // ReDim both reclaim dynamic array storage.
  await check(fn(`Dim a() As Long
Dim k As Long
Dim total As Long
For k = 1 To 6
ReDim a(1 To 1000)
a(1) = k
a(1000) = k * 2
ReDim Preserve a(1 To 1500)
If a(1500) <> 0 Then
Main = -1
Exit Function
End If
a(1500) = k * 3
total = total + a(1) + a(1000) + a(1500)
Erase a
Next k
Main = total`), result(126), pure)

  await check(fn(`Dim a() As Long
Dim k As Long
Dim total As Long
For k = 1 To 6
ReDim a(1 To 2000)
If a(1) <> 0 Or a(2000) <> 0 Then
Main = -1
Exit Function
End If
a(1) = k
a(2000) = k * 10
total = total + a(1) + a(2000)
Next k
Main = total`), result(231), pure)

  // Helper evaluation in ReDim / ReDim Preserve bounds (each bound evaluated
  // once in order) and RHS-before-LHS indexed assignment on a dynamic array.
  const bump = '\nPrivate Function Bump(ByRef n As Long) As Long\nn = n + 1\nBump = n\nEnd Function'
  await check(fn(`Dim a() As Long
Dim m() As Long
Dim i As Long
Dim j As Long
ReDim a(Bump(i) To Bump(i) + 3)
a(1) = 10
a(5) = 20
ReDim Preserve a(1 To Bump(i) + 5)
ReDim m(Bump(i) To Bump(i) + 1, Bump(i) To Bump(i) + 2)
If LBound(a) <> 1 Or UBound(a) <> 8 Or LBound(m, 1) <> 4 Or UBound(m, 1) <> 6 Or LBound(m, 2) <> 6 Or UBound(m, 2) <> 9 Or i <> 7 Then
Main = -1
Exit Function
End If
j = 1
a(j) = Bump(j) + 100
Main = a(1) + a(2) + a(5) + a(8)`) + bump, result(132), pure)

  // Button Sub driving dynamic ReDim and ReDim Preserve bounds from worksheet cells.
  await check(sub(`Dim buf() As Long
Dim i As Long
Dim total As Long
ReDim buf(Cells(1, 1).Value To Cells(1, 2).Value)
buf(2) = 10
buf(3) = 20
ReDim Preserve buf(Cells(1, 1).Value To Cells(1, 3).Value)
buf(4) = 30
buf(5) = 40
For i = LBound(buf) To UBound(buf)
total = total + buf(i)
Next i
Cells(2, 1).Value = total
Cells(2, 2).Value = UBound(buf) - LBound(buf) + 1`),
  edit([0, 1, 0, 100], [0, 1, 1, 4]),
  { workbook: [['Data', [[1, 1, 0, 2], [1, 2, 0, 3], [1, 3, 0, 5]]]] })

  // Recursion: independent per-frame dynamic arrays, preserving caller data
  // across recursive ReDim / return, plus reclaiming storage on return/Exit.
  await check(fn('Main = Recurse(4)') + `
Private Function Recurse(ByVal depth As Long) As Long
Dim a() As Long
ReDim a(1 To depth)
a(1) = depth * 10
a(depth) = depth
If depth = 1 Then
Recurse = a(1)
Exit Function
End If
Dim child As Long
child = Recurse(depth - 1)
ReDim Preserve a(1 To depth + 1)
If a(depth + 1) <> 0 Then
Recurse = -999
Exit Function
End If
a(depth + 1) = depth * 100
Recurse = child + a(1) + a(depth) + a(depth + 1)
End Function`, result(1000), pure)

  await check(fn(`Dim k As Long
For k = 1 To 4
Main = Main + AllocStep(k)
Next k`) + `
Private Function AllocStep(ByVal k As Long) As Long
Dim b() As Long
ReDim b(1 To 3000)
If b(1) <> 0 Or b(3000) <> 0 Then
AllocStep = -999
Exit Function
End If
b(1) = k * 10
b(3000) = k
If k = 2 Or k = 4 Then
AllocStep = b(1) + b(3000)
Exit Function
End If
AllocStep = b(1) + b(3000)
End Function`, result(110), pure)

  // Reused frame must start with an unallocated dynamic array even if an earlier
  // call allocated it and exited without Erase.
  await check(sub('Call Touch(1)\nCall Touch(2)') + `
Private Sub Touch(ByVal stepNum As Long)
Dim a() As Long
If stepNum = 1 Then
ReDim a(1 To 2)
a(1) = 99
Exit Sub
End If
MsgBox LBound(a)
End Sub`, 'MacroRuntimeError (unallocated array')

  // For Each over dynamic arrays: 1D grow/shrink, 2D column-major after Preserve,
  // Variant with Empty, non-mutating loop variable, and Exit For unlocking ReDim/Erase.
  await check(fn(`Dim a() As Long
Dim v As Variant
ReDim a(-1 To 1)
a(-1) = 1
a(0) = 2
a(1) = 3
ReDim Preserve a(-1 To 2)
a(2) = 4
For Each v In a
Main = Main * 10 + v
v = 99
Next v
ReDim Preserve a(-1 To 0)
For Each v In a
Main = Main * 10 + v
Next v`), result(123412), pure)

  await check(fn(`Dim m() As Long
Dim v As Variant
ReDim m(1 To 2, 1 To 2)
m(1, 1) = 1
m(2, 1) = 2
m(1, 2) = 3
m(2, 2) = 4
ReDim Preserve m(1 To 2, 1 To 3)
m(1, 3) = 5
m(2, 3) = 6
For Each v In m
Main = Main * 10 + v
Next`), result(123456), pure)

  await check(fn(`Dim a() As Variant
Dim v As Variant
ReDim a(0 To 2)
a(0) = "hi"
a(2) = "!"
For Each v In a
If Not IsEmpty(v) Then
Main = Main + Len(v)
End If
If Main = 2 Then
Exit For
End If
Next
ReDim Preserve a(0 To 3)
a(3) = "abcd"
For Each v In a
If Not IsEmpty(v) Then
Main = Main + Len(v)
End If
Next
Erase a`), result(9), pure)

  // Limits: exact per-frame 4096 and global active 8192 boundaries succeed.
  await check(fn('Dim a() As Long\nReDim a(1 To 4096)\na(1) = 11\na(4096) = 22\nMain = a(1) + a(4096)'), result(33), pure)
  await check(fn('Dim m() As Long\nReDim m(1 To 64, 1 To 64)\nm(1, 1) = 3\nm(64, 64) = 4\nMain = m(1, 1) + m(64, 64)'), result(7), pure)
  await check(fn('Dim f(1 To 2048) As Long\nDim d() As Long\nReDim d(1 To 2048)\nf(2048) = 5\nd(2048) = 6\nMain = f(2048) + d(2048)'), result(11), pure)
  await check(fn(`Dim a() As Long
ReDim a(1 To 2048)
a(1) = 10
a(2048) = 20
ReDim Preserve a(1 To 4096)
If a(4096) <> 0 Then
Main = -1
Exit Function
End If
a(4096) = 30
Main = a(1) + a(2048) + a(4096)`), result(60), pure)
  await check(fn(`Dim a() As Long
Dim b() As Long
ReDim a(1 To 3000)
a(1) = 1
ReDim Preserve a(1 To 1000)
ReDim b(1 To 3096)
b(3096) = 2
Main = a(1) + b(3096)`), result(3), pure)
  await check(fn(`Dim a() As Long
Dim b() As Long
ReDim a(1 To 4096)
Erase a
ReDim b(1 To 4096)
b(4096) = 9
Main = b(4096)`), result(9), pure)
  await check(fn('Dim a() As Long\nReDim a(1 To 4096)\na(4096) = 10\nMain = a(4096) + Peer()') + `
Private Function Peer() As Long
Dim b() As Long
ReDim b(1 To 4096)
b(4096) = 20
Peer = b(4096)
End Function`, result(30), pure)
  await check(fn('Main = Deep(8)') + `
Private Function Deep(ByVal n As Long) As Long
Dim a() As Long
ReDim a(1 To 1024)
a(1) = n
If n = 1 Then
Deep = a(1)
Exit Function
End If
Deep = a(1) + Deep(n - 1)
End Function`, result(36), pure)

  // Limit refusals: per-frame > 4096 ('array elements') and global active > 8192 ('array storage').
  for (const body of [
    'Dim a() As Long\nReDim a(0 To 4096)',
    'Dim m() As Long\nReDim m(1 To 65, 1 To 64)',
    'Dim f(1 To 2048) As Long\nDim d() As Long\nReDim d(1 To 2049)',
    'Dim a() As Long\nDim b() As Long\nReDim a(1 To 2048)\nReDim b(1 To 2049)',
    'Dim a() As Long\nReDim a(1 To 4)\nReDim Preserve a(1 To 4097)',
    'Dim a() As Long\nReDim a(-2000000000 To 2000000000)',
  ]) {
    await check(sub(body), 'MacroLimitError (array elements')
  }
  await check(fn('Dim a() As Long\nReDim a(1 To 4096)\nMain = Middle()') + `
Private Function Middle() As Long
Dim b() As Long
ReDim b(1 To 4096)
Middle = Leaf()
End Function
Private Function Leaf() As Long
Dim c() As Long
ReDim c(1 To 1)
Leaf = 1
End Function`, 'MacroLimitError (array storage', pure)
  await check(fn('Dim f(1 To 4096) As Long\nMain = Middle()') + `
Private Function Middle() As Long
Dim b() As Long
ReDim b(1 To 2048)
Middle = Leaf()
End Function
Private Function Leaf() As Long
Dim c() As Long
ReDim c(1 To 2048)
ReDim Preserve c(1 To 2049)
Leaf = 1
End Function`, 'MacroLimitError (array storage', pure)
  await check(fn('Main = Deep(9)') + `
Private Function Deep(ByVal n As Long) As Long
Dim a() As Long
ReDim a(1 To 1024)
If n = 1 Then
Deep = 1
Exit Function
End If
Deep = Deep(n - 1)
End Function`, 'MacroLimitError (array storage', pure)

  // Rollback: staged cell writes and MsgBox before runtime or limit faults are
  // discarded, and a subsequent run recovers cleanly.
  await check(sub('Cells(1, 1).Value = 99\nMsgBox "discard"\nDim a() As Long\nDim x As Long\nx = a(1)'),
    'MacroRuntimeError (unallocated array')
  await check(sub('Cells(1, 1).Value = 99\nMsgBox "discard"\nDim a() As Long\nReDim a(1 To 2)\nReDim Preserve a(0 To 2)'),
    'MacroRuntimeError (ReDim Preserve')
  await check(sub('Cells(1, 1).Value = 99\nMsgBox "discard"\nDim a() As Long\nReDim a(1 To 4097)'),
    'MacroLimitError (array elements')
  await check(sub('Dim a() As Long\nReDim a(1 To 2)\na(2) = 42\nCells(1, 1).Value = a(2)'),
    edit([0, 0, 0, 42]))

  // Runtime refusals: unallocated array (initial and post-Erase).
  for (const body of [
    'Dim a() As Long\nDim x As Long\nx = a(1)',
    'Dim a() As Long\na(1) = 1',
    'Dim a() As Long\nDim x As Long\nx = LBound(a)',
    'Dim a() As Long\nDim x As Long\nx = UBound(a, 1)',
    'Dim a() As Long\nDim v As Variant\nFor Each v In a\nNext',
    'Dim a() As Long\nReDim a(1 To 2)\nErase a\nDim x As Long\nx = a(1)',
    'Dim a() As Long\nReDim a(1 To 2)\nErase a\na(1) = 5',
    'Dim a() As Long\nReDim a(1 To 2)\nErase a\nDim x As Long\nx = LBound(a)',
    'Dim a() As Long\nReDim a(1 To 2)\nErase a\nDim x As Long\nx = UBound(a)',
    'Dim a() As Long\nDim v As Variant\nReDim a(1 To 2)\nErase a\nFor Each v In a\nNext',
  ]) {
    await check(sub(body), 'MacroRuntimeError (unallocated array')
  }

  // Runtime refusals: reversed array bounds.
  for (const body of [
    'Dim a() As Long\nReDim a(3 To 1)',
    'Dim a() As Long\nReDim a(1 To 2, 5 To 4)',
    'Dim a() As Long\nReDim a(0 To -1, 1 To 2)',
    'Dim a() As Long\nReDim Preserve a(2 To 1)',
    'Dim a() As Long\nReDim a(1 To 4)\nReDim Preserve a(1 To 0)',
    'Dim a() As Long\nReDim a(1 To 2, 2 To 4)\nReDim Preserve a(1 To 2, 2 To 1)',
  ]) {
    await check(sub(body), 'MacroRuntimeError (array bounds')
  }

  // Runtime refusals: ReDim Preserve violating rank or non-final bounds.
  for (const body of [
    'Dim a() As Long\nReDim a(1 To 3)\nReDim Preserve a(1 To 3, 1 To 2)',
    'Dim a() As Long\nReDim a(1 To 3, 1 To 2)\nReDim Preserve a(1 To 3)',
    'Dim a() As Long\nReDim a(1 To 3)\nReDim Preserve a(0 To 3)',
    'Dim a() As Long\nReDim a(1 To 3, 1 To 2)\nReDim Preserve a(0 To 3, 1 To 2)',
    'Dim a() As Long\nReDim a(1 To 3, 1 To 2)\nReDim Preserve a(1 To 4, 1 To 2)',
    'Dim a() As Long\nReDim a(1 To 3, 1 To 2)\nReDim Preserve a(1 To 3, 0 To 3)',
  ]) {
    await check(sub(body), 'MacroRuntimeError (ReDim Preserve')
  }

  // Runtime refusals: wrong subscript count for current dynamic array rank.
  for (const body of [
    'Dim a() As Long\nReDim a(1 To 3)\nDim x As Long\nx = a(1, 1)',
    'Dim a() As Long\nReDim a(1 To 3)\na(1, 1) = 5',
    'Dim a() As Long\nReDim a(1 To 2, 1 To 2)\nDim x As Long\nx = a(1)',
    'Dim a() As Long\nReDim a(1 To 2, 1 To 2)\na(1) = 5',
    'Dim a() As Long\nReDim a(1 To 2, 1 To 2)\nReDim a(1 To 3)\nDim x As Long\nx = a(1, 1)',
  ]) {
    await check(sub(body), 'MacroRuntimeError (array rank')
  }

  // Runtime refusals: invalid LBound/UBound dimension on dynamic arrays.
  for (const body of [
    'Dim a() As Long\nReDim a(1 To 3)\nDim x As Long\nx = LBound(a, 0)',
    'Dim a() As Long\nReDim a(1 To 3)\nDim x As Long\nx = UBound(a, -1)',
    'Dim a() As Long\nReDim a(1 To 3)\nDim x As Long\nx = LBound(a, 2)',
    'Dim a() As Long\nReDim a(1 To 3)\nDim x As Long\nx = UBound(a, 2)',
    'Dim m() As Long\nReDim m(1 To 2, 1 To 3)\nDim x As Long\nx = LBound(m, 0)',
    'Dim m() As Long\nReDim m(1 To 2, 1 To 3)\nDim x As Long\nx = UBound(m, 3)',
  ]) {
    await check(sub(body), 'MacroRuntimeError (array dimension')
  }

  // Runtime refusals: out-of-range subscript on dynamic arrays (including post-shrink).
  for (const body of [
    'Dim a() As Long\nReDim a(-1 To 2)\nDim x As Long\nx = a(-2)',
    'Dim a() As Long\nReDim a(-1 To 2)\na(3) = 1',
    'Dim a() As Long\nReDim a(1 To 5)\nReDim Preserve a(1 To 3)\nDim x As Long\nx = a(4)',
    'Dim m() As Long\nReDim m(1 To 2, 1 To 4)\nReDim Preserve m(1 To 2, 1 To 2)\nDim x As Long\nx = m(1, 3)',
    'Dim a() As Long\nReDim a(2147483645 To 2147483647)\nDim x As Long\nx = a(-1)',
  ]) {
    await check(sub(body), 'MacroRuntimeError (array subscript')
  }

  // Unsupported refusals: mutating or resizing an array active in For Each.
  for (const body of [
    'Dim a() As Long\nDim v As Variant\nReDim a(1 To 2)\nFor Each v In a\nReDim a(1 To 3)\nNext',
    'Dim a() As Long\nDim v As Variant\nReDim a(1 To 2)\nFor Each v In a\nReDim Preserve a(1 To 3)\nNext',
    'Dim a() As Long\nDim v As Variant\nReDim a(1 To 2)\nFor Each v In a\nErase a\nNext',
    'Dim a() As Long\nDim v As Variant\nReDim a(1 To 2)\nFor Each v In a\na(1) = 9\nNext',
    'Dim a(1 To 2) As Long\nDim v As Variant\nFor Each v In a\nErase a\nNext',
    'Dim a() As Long\nDim v As Variant\nIf False Then\nFor Each v In a\nReDim a(1 To 2)\nNext\nEnd If',
    'Dim a() As Long\nDim v As Variant\nIf False Then\nFor Each v In a\nErase a\nNext\nEnd If',
  ]) {
    await check(sub(body), 'MacroUnsupportedError (array in use')
  }

  // Unsupported refusals: invalid ReDim targets (fixed, scalar, Range, undeclared, params).
  for (const body of [
    'Dim f(1 To 2) As Long\nReDim f(1 To 3)',
    'Dim f(1 To 2) As Long\nReDim Preserve f(1 To 3)',
    'Dim x As Long\nReDim x(1 To 2)',
    'Dim c As Range\nReDim c(1 To 2)',
    'ReDim missing(1 To 2)',
    'Dim f(1 To 2) As Long\nIf False Then\nReDim f(1 To 3)\nEnd If',
  ]) {
    await check(sub(body), 'MacroUnsupportedError (ReDim target')
  }
  await check(sub('Call BadReDimVal(1)') + '\nPrivate Sub BadReDimVal(ByVal p As Long)\nReDim p(1 To 2)\nEnd Sub',
    'MacroUnsupportedError (ReDim target')
  await check(sub('Dim k As Long\nCall BadReDimRef(k)') + '\nPrivate Sub BadReDimRef(ByRef p As Long)\nReDim p(1 To 2)\nEnd Sub',
    'MacroUnsupportedError (ReDim target')

  // Unsupported refusals: invalid Erase targets (scalar, Range, undeclared, params).
  for (const body of [
    'Dim x As Long\nErase x',
    'Dim c As Range\nErase c',
    'Erase missing',
    'Dim x As Long\nIf False Then\nErase x\nEnd If',
  ]) {
    await check(sub(body), 'MacroUnsupportedError (Erase target')
  }
  await check(sub('Call BadEraseVal(1)') + '\nPrivate Sub BadEraseVal(ByVal p As Long)\nErase p\nEnd Sub',
    'MacroUnsupportedError (Erase target')
  await check(sub('Dim k As Long\nCall BadEraseRef(k)') + '\nPrivate Sub BadEraseRef(ByRef p As Long)\nErase p\nEnd Sub',
    'MacroUnsupportedError (Erase target')

  // Unsupported refusals: non-Long expressions in ReDim bounds.
  for (const body of [
    'Dim a() As Long\nReDim a(1.5 To 3)',
    'Dim a() As Long\nReDim a(1 To 3.0)',
    'Dim a() As Long\nReDim a(1 To 4 / 2)',
    'Dim a() As Long\nReDim a("1" To 3)',
    'Dim a() As Long\nReDim a(True To 3)',
    'Dim a() As Long\nReDim a(1@ To 3)',
    'Dim a() As Long\nReDim a(Empty To 3)',
    'Dim a() As Long\nDim v As Variant\nv = 1.5\nReDim a(1 To v)',
    'Dim a() As Long\nDim v As Variant\nv = "2"\nReDim a(1 To v)',
    'Dim a() As Long\nDim v As Variant\nReDim a(v To 2)',
    'Dim a() As Long\nReDim a(1 To 2, 1 To 2.5)',
  ]) {
    await check(sub(body), 'MacroUnsupportedError (array bound type')
  }

  // Existing array restrictions still hold for dynamic arrays.
  const refHelper = '\nPrivate Sub TouchRef(ByRef x As Long)\nx = 2\nEnd Sub'
  await check(sub('Dim a() As Long\nReDim a(1 To 2)\nCall TouchRef(a(1))') + refHelper,
    'MacroUnsupportedError (ByRef argument')
  await check(sub('Dim a() As Long\nReDim a(1 To 2)\nCall TouchRef(a)') + refHelper,
    'MacroUnsupportedError (ByRef argument')
  await check(sub('Dim a() As Long\nReDim a(1 To 2)\nDim x As Long\nx = a'),
    'MacroUnsupportedError (array value')
  await check(sub('Dim a() As Long\nReDim a(1 To 2)\nMsgBox a'),
    'MacroUnsupportedError (array value')
  await check(sub('Dim a() As Long\nReDim a(1 To 2)\na = 1'),
    'MacroUnsupportedError (assignment')
  await check(sub('Dim a() As Long\nReDim a(1 To 2)\nDim x As Long\nx = a(1.5)'),
    'MacroUnsupportedError (array index type')
}
