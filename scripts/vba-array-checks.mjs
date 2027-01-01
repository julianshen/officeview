// Synthetic D5 fixed local 1D/2D array checks for invocation inside
// scripts/test-macro-worker.mjs.
export async function arrayChecks(check, sub) {
  // Both indexed destinations resolve after the RHS changes the row.
  await check(sub('Dim i As Long\nDim a(1 To 2) As Long\ni = 1\na(1) = 6\nCells(i, 1).Value = Bump(i) + a(1)') +
    '\nPrivate Function Bump(ByRef k As Long) As Long\nk = 2\nBump = 0\nEnd Function',
  { messages: [], value: null, changes: [[0, 1, 0, 6]] })

  // 1D fixed arrays with negative, zero-length-span (0 To 0), and explicit + bounds,
  // plus LBound/UBound with default dimension and explicit dimension 1.
  await check(
    'Function Main() As Long\n' +
    'Dim a(-2 To 2) As Long\n' +
    'Dim z(0 To 0) As Long\n' +
    'Dim p(+1 To +3) As Long\n' +
    'Dim i As Long\n' +
    'Dim total As Long\n' +
    'For i = LBound(a) To UBound(a)\n' +
    'a(i) = (i + 3) * 10\n' +
    'Next i\n' +
    'z(0) = 5\n' +
    'p(2) = 7\n' +
    'If LBound(a, 1) <> -2 Or UBound(a, 1) <> 2 Or LBound(z) <> 0 Or UBound(z) <> 0 Or p(1) <> 0 Or p(3) <> 0 Then\n' +
    'Main = -1\n' +
    'Exit Function\n' +
    'End If\n' +
    'For i = LBound(a, 1) To UBound(a, 1)\n' +
    'total = total + a(i)\n' +
    'Next i\n' +
    'Main = total + z(0) + p(2) + LBound(a) + UBound(a) + LBound(p, 1) + UBound(p, 1)\n' +
    'End Function',
    { messages: [], value: 166 },
    { pure: true },
  )

  // 2D fixed array with asymmetric signed bounds: fill every cell with a unique
  // value, read back every cell to catch stride/aliasing bugs, and query LBound/UBound
  // with default dim, explicit 1/2, and a dynamic Long dimension expression.
  await check(
    'Function Main() As Long\n' +
    'Dim m(-2 To 2, 1 To 4) As Long\n' +
    'Dim r As Long\n' +
    'Dim c As Long\n' +
    'Dim d As Long\n' +
    'Dim total As Long\n' +
    'For r = LBound(m) To UBound(m)\n' +
    'For c = LBound(m, 2) To UBound(m, 2)\n' +
    'm(r, c) = (r + 10) * 100 + c\n' +
    'Next c\n' +
    'Next r\n' +
    'For r = LBound(m, 1) To UBound(m, 1)\n' +
    'For c = LBound(m, 2) To UBound(m, 2)\n' +
    'If m(r, c) <> (r + 10) * 100 + c Then\n' +
    'Main = -1\n' +
    'Exit Function\n' +
    'End If\n' +
    'total = total + m(r, c)\n' +
    'Next c\n' +
    'Next r\n' +
    'For d = 1 To 2\n' +
    'total = total + LBound(m, d) + UBound(m, d)\n' +
    'Next d\n' +
    'Main = total\n' +
    'End Function',
    { messages: [], value: 20055 },
    { pure: true },
  )

  // Button Sub reading worksheet cells into a 2D array and writing transposed values
  // back using array elements as Cells coordinates.
  await check(sub(
    'Dim grid(1 To 2, 1 To 2) As Double\n' +
    'Dim pos(1 To 2) As Long\n' +
    'Dim r As Long\n' +
    'Dim c As Long\n' +
    'For r = 1 To 2\n' +
    'For c = 1 To 2\n' +
    'grid(r, c) = Cells(r, c).Value\n' +
    'Next c\n' +
    'Next r\n' +
    'For r = 1 To 2\n' +
    'For c = 1 To 2\n' +
    'pos(1) = c\n' +
    'pos(2) = r + 2\n' +
    'Cells(pos(1), pos(2)).Value = grid(r, c)\n' +
    'Next c\n' +
    'Next r',
  ),
  { messages: [], value: null, changes: [[0, 0, 2, 10.5], [0, 1, 2, 20], [0, 0, 3, 30.25], [0, 1, 3, 40]] },
  { workbook: [['Data', [[1, 1, 0, 10.5], [1, 2, 0, 20], [2, 1, 0, 30.25], [2, 2, 0, 40]]]] })

  // Nested array indexing on LHS/RHS, sibling arrays in the same frame,
  // ByVal element passing, ByRef scalar subscript updates, and Select Case.
  await check(
    'Function Main() As Long\n' +
    'Dim idx(1 To 2) As Long\n' +
    'Dim a(-1 To 2) As Long\n' +
    'Dim b(-1 To 2) As Long\n' +
    'Dim k As Long\n' +
    'idx(1) = 2\n' +
    'idx(2) = -1\n' +
    'a(idx(1)) = 9\n' +
    'a(idx(2)) = 4\n' +
    'b(-1) = 100\n' +
    'a(a(idx(2)) - 3) = DoubleIt(a(2))\n' +
    'k = 0\n' +
    'k = BumpAndReturn(k)\n' +
    'Select Case a(k)\n' +
    'Case 18\n' +
    'b(0) = a(1) + b(-1) + a(-1)\n' +
    'Case Else\n' +
    'b(0) = -1\n' +
    'End Select\n' +
    'Main = b(0)\n' +
    'End Function\n' +
    'Private Function DoubleIt(ByVal x As Long) As Long\n' +
    'DoubleIt = x * 2\n' +
    'End Function\n' +
    'Private Function BumpAndReturn(ByRef n As Long) As Long\n' +
    'n = n + 1\n' +
    'BumpAndReturn = n\n' +
    'End Function',
    { messages: [], value: 122 },
    { pure: true },
  )

  // A helper may use its own array and update the caller's index. Resolve
  // the destination after computing the assigned value.
  await check(
    'Function Main() As Long\nDim a(1 To 2) As Long\nDim i As Long\ni = 1\n' +
    'a(i) = Advance(i)\nMain = a(1) * 10 + a(2)\nEnd Function\n' +
    'Private Function Advance(ByRef k As Long) As Long\nDim b(1 To 2) As Long\n' +
    'k = k + 1\nb(k) = 6\nAdvance = b(k)\nEnd Function',
    { messages: [], value: 6 }, { pure: true },
  )
  await check(sub('Dim a(-2147483648 To -2147483648) As Long\na(-2147483648) = 1\nCells(1,1).Value = a(LBound(a))'),
    { messages: [], value: null, changes: [[0, 0, 0, 1]] })

  // Extreme signed 32-bit Long bounds near +/-2147483647 (must not allocate 0..upper
  // or wrap on out-of-range subscript subtraction).
  await check(
    'Function Main() As Long\n' +
    'Dim hi(2147483645 To 2147483647) As Long\n' +
    'Dim lo(-2147483647 To -2147483645) As Long\n' +
    'hi(2147483645) = 11\n' +
    'hi(2147483647) = 22\n' +
    'lo(-2147483647) = 33\n' +
    'lo(-2147483645) = 44\n' +
    'If LBound(hi) <> 2147483645 Or UBound(hi) <> 2147483647 Or LBound(lo) <> -2147483647 Or UBound(lo) <> -2147483645 Then\n' +
    'Main = -1\n' +
    'Exit Function\n' +
    'End If\n' +
    'If hi(2147483646) <> 0 Or lo(-2147483646) <> 0 Then\n' +
    'Main = -2\n' +
    'Exit Function\n' +
    'End If\n' +
    'Main = hi(2147483645) + hi(2147483647) + lo(-2147483647) + lo(-2147483645)\n' +
    'End Function',
    { messages: [], value: 110 },
    { pure: true },
  )

  // All 6 scalar types: default zero/empty initialization, widening, Variant independent
  // retyping across elements, and worksheet writes.
  await check(sub(
    'Dim al(0 To 1) As Long\n' +
    'Dim ad(0 To 1) As Double\n' +
    'Dim ac(0 To 2) As Currency\n' +
    'Dim astr(0 To 1) As String\n' +
    'Dim ab(0 To 1) As Boolean\n' +
    'Dim av(0 To 2) As Variant\n' +
    'If al(0) <> 0 Or ad(0) <> 0 Or ac(0) <> 0@ Or Len(astr(0)) <> 0 Or ab(0) Or Not IsEmpty(av(0)) Then\n' +
    'MsgBox "bad-default"\n' +
    'End If\n' +
    'al(0) = -12\n' +
    'ad(0) = 5\n' +
    'ad(1) = -2.5\n' +
    'ac(0) = 3\n' +
    'ac(1) = 1.25\n' +
    'ac(2) = 0.75@\n' +
    'astr(0) = "a""b"\n' +
    'astr(1) = Trim(" ok ")\n' +
    'ab(0) = True\n' +
    'av(0) = 7\n' +
    'av(0) = "x"\n' +
    'av(0) = True\n' +
    'av(0) = 12.3456@\n' +
    'av(1) = "keep"\n' +
    'Cells(1, 1).Value = al(0)\n' +
    'Cells(1, 2).Value = ad(0) + ad(1)\n' +
    'Cells(1, 3).Value = ac(0) + ac(1) + ac(2)\n' +
    'Cells(1, 4).Value = astr(0) & "-" & astr(1)\n' +
    'Cells(1, 5).Value = ab(0)\n' +
    'Cells(1, 6).Value = Round(av(0), 2)\n' +
    'Cells(1, 7).Value = av(1)\n' +
    'av(0) = Empty\n' +
    'If IsEmpty(av(0)) And IsEmpty(av(2)) And Not ab(1) Then\n' +
    'MsgBox "types"\n' +
    'End If',
  ), {
    messages: ['types'],
    value: null,
    changes: [
      [0, 0, 0, -12], [0, 0, 1, 2.5], [0, 0, 2, 5],
      [0, 0, 3, 'a"b-ok'], [0, 0, 4, true], [0, 0, 5, 12.35], [0, 0, 6, 'keep'],
    ],
    currency: ['C1', 'F1'],
  })

  // Exact 64-bit Currency precision inside a 2D array, lossy export refusal, and overflow.
  await check(sub(
    'Dim c(1 To 1, 1 To 2) As Currency\n' +
    'c(1, 1) = 922337203685477.5806@\n' +
    'c(1, 2) = c(1, 1) + 0.0001@\n' +
    'If c(1, 2) = 922337203685477.5807@ And (c(1, 2) - c(1, 1)) = 0.0001@ Then\n' +
    'MsgBox "exact64"\n' +
    'End If',
  ), { messages: ['exact64'], value: null })
  await check(sub(
    'Dim c(1 To 1) As Currency\nc(1) = 922337203685477.5806@ + 0.0001@\nCells(1, 1).Value = c(1)',
  ), 'MacroUnsupportedError (numeric precision')
  await check(sub(
    'Dim c(1 To 1) As Currency\nc(1) = 922337203685477.5807@\nc(1) = c(1) + 0.0001@',
  ), 'MacroRuntimeError (overflow')

  // Per-procedure storage limits: exact 4096 elements pass (1D, 2D, and multi-array),
  // while >4096 elements fail with MacroLimitError.
  await check(
    'Function Main() As Long\n' +
    'Dim a(1 To 4096) As Long\n' +
    'a(1) = 3\na(4096) = 4\n' +
    'If a(2048) <> 0 Then\nMain = -1\nElse\nMain = a(1) + a(4096)\nEnd If\n' +
    'End Function',
    { messages: [], value: 7 },
    { pure: true },
  )
  await check(
    'Function Main() As Long\n' +
    'Dim m(1 To 64, 1 To 64) As Long\n' +
    'm(1, 1) = 5\nm(64, 64) = 6\n' +
    'If m(32, 32) <> 0 Then\nMain = -1\nElse\nMain = m(1, 1) + m(64, 64)\nEnd If\n' +
    'End Function',
    { messages: [], value: 11 },
    { pure: true },
  )
  await check(
    'Function Main() As Long\n' +
    'Dim a(1 To 2048) As Long\n' +
    'Dim b(-1023 To 1024) As Long\n' +
    'a(2048) = 4\nb(-1023) = 5\n' +
    'Main = a(2048) + b(-1023)\n' +
    'End Function',
    { messages: [], value: 9 },
    { pure: true },
  )
  for (const decls of [
    'Dim a(0 To 4096) As Long',
    'Dim m(1 To 65, 1 To 64) As Long',
    'Dim a(1 To 3000) As Long\nDim b(1 To 1097) As Long',
    'Dim a(-2147483648 To 2147483647) As Long',
    'Dim a(-2147483648 To 2147483647, -2147483648 To 2147483647) As Long',
  ]) {
    await check(sub(decls), 'MacroLimitError (array elements')
  }

  // Active recursion isolation: child frames have independent array instances.
  await check(
    'Function Main(ByVal depth As Long) As Long\n' +
    'Main = Walk(depth)\n' +
    'End Function\n' +
    'Private Function Walk(ByVal n As Long) As Long\n' +
    'Dim a(1 To 2) As Long\n' +
    'a(1) = n * 10\n' +
    'a(2) = n * 10 + 1\n' +
    'If n > 1 Then\n' +
    'Walk = Walk(n - 1) + a(1) + a(2)\n' +
    'Else\n' +
    'Walk = a(1) + a(2)\n' +
    'End If\n' +
    'End Function',
    { messages: [], value: 204 },
    { pure: true, args: [4] },
  )

  // Active-call storage limit (8192 across active frames): recursion depth 8 * 1024 passes,
  // depth 9 * 1024 fails; 4096 + 4096 passes, 4096 + 4096 + 1 fails.
  const recursivePool =
    'Function Main(ByVal depth As Long) As Long\n' +
    'Main = AllocRec(depth)\n' +
    'End Function\n' +
    'Private Function AllocRec(ByVal n As Long) As Long\n' +
    'Dim buf(1 To 1024) As Long\n' +
    'buf(1) = n\nbuf(1024) = n * 2\n' +
    'If n > 1 Then\n' +
    'AllocRec = AllocRec(n - 1) + buf(1) + buf(1024)\n' +
    'Else\n' +
    'AllocRec = buf(1) + buf(1024)\n' +
    'End If\n' +
    'End Function'
  await check(recursivePool, { messages: [], value: 108 }, { pure: true, args: [8] })
  await check(recursivePool, 'MacroLimitError (array storage', { pure: true, args: [9] })

  await check(
    'Function Main() As Long\n' +
    'Dim a(1 To 4096) As Long\n' +
    'a(1) = 2\na(4096) = 3\n' +
    'Main = MidPool() + a(1) + a(4096)\n' +
    'End Function\n' +
    'Private Function MidPool() As Long\n' +
    'Dim b(1 To 4096) As Long\n' +
    'b(1) = 10\nb(4096) = 20\n' +
    'MidPool = b(1) + b(4096)\n' +
    'End Function',
    { messages: [], value: 35 },
    { pure: true },
  )
  await check(
    'Function Main() As Long\n' +
    'Dim a(1 To 4096) As Long\n' +
    'Main = MidPool()\n' +
    'End Function\n' +
    'Private Function MidPool() As Long\n' +
    'Dim b(1 To 4096) As Long\n' +
    'MidPool = LeafPool()\n' +
    'End Function\n' +
    'Private Function LeafPool() As Long\n' +
    'Dim c(1 To 1) As Long\n' +
    'LeafPool = c(1)\n' +
    'End Function',
    'MacroLimitError (array storage',
    { pure: true },
  )

  // Frame reuse & storage reclamation: sequential calls exceeding 8192 cumulative
  // elements (peak 8192) succeed, reclaim storage on normal return and Exit Function,
  // re-initialize elements cleanly, and preserve caller arrays.
  await check(
    'Function Main() As Long\n' +
    'Dim a(1 To 4096) As Long\n' +
    'Dim i As Long\n' +
    'Dim sum As Long\n' +
    'a(1) = 7\na(4096) = 9\n' +
    'For i = 1 To 4\n' +
    'sum = sum + StepBuf(i)\n' +
    'Next i\n' +
    'Main = sum + a(1) + a(4096)\n' +
    'End Function\n' +
    'Private Function StepBuf(ByVal k As Long) As Long\n' +
    'Dim b(1 To 4096) As Long\n' +
    'If b(1) <> 0 Or b(4096) <> 0 Then\n' +
    'StepBuf = -999\nExit Function\n' +
    'End If\n' +
    'b(1) = k * 10\nb(4096) = k\n' +
    'If k = 2 Or k = 4 Then\n' +
    'StepBuf = b(1) + b(4096)\nExit Function\n' +
    'End If\n' +
    'StepBuf = b(1) + b(4096)\n' +
    'End Function',
    { messages: [], value: 126 },
    { pure: true },
  )
  await check(sub(
    'Call TouchVar(1)\nCall TouchVar(2)',
  ) +
    '\nPrivate Sub TouchVar(ByVal stepNum As Long)\n' +
    'Dim v(1 To 2) As Variant\n' +
    'Dim s(1 To 2) As String\n' +
    'If stepNum = 1 Then\n' +
    'v(1) = "stale"\nv(2) = 9.5@\ns(1) = "old"\nExit Sub\n' +
    'End If\n' +
    'If IsEmpty(v(1)) And IsEmpty(v(2)) And Len(s(1)) = 0 Then\n' +
    'MsgBox "fresh"\n' +
    'End If\n' +
    'End Sub',
  { messages: ['fresh'], value: null })

  // Runtime faults: subscript range (1D, 2D both dims, extreme signed bounds)
  // and LBound/UBound dimension range.
  for (const body of [
    'Dim a(-2 To 2) As Long\nDim x As Long\nx = a(-3)',
    'Dim a(-2 To 2) As Long\na(3) = 1',
    'Dim m(-2 To 2, 1 To 4) As Long\nDim x As Long\nx = m(-3, 1)',
    'Dim m(-2 To 2, 1 To 4) As Long\nm(3, 1) = 1',
    'Dim m(-2 To 2, 1 To 4) As Long\nDim x As Long\nx = m(0, 0)',
    'Dim m(-2 To 2, 1 To 4) As Long\nm(0, 5) = 1',
    'Dim hi(2147483645 To 2147483647) As Long\nDim x As Long\nx = hi(-10)',
    'Dim lo(-2147483647 To -2147483645) As Long\nlo(10) = 1',
  ]) {
    await check(sub(body), 'MacroRuntimeError (array subscript')
  }
  for (const body of [
    'Dim a(1 To 3) As Long\nDim x As Long\nx = LBound(a, 0)',
    'Dim a(1 To 3) As Long\nDim x As Long\nx = UBound(a, -1)',
    'Dim a(1 To 3) As Long\nDim x As Long\nx = LBound(a, 2)',
    'Dim a(1 To 3) As Long\nDim x As Long\nx = UBound(a, 2)',
    'Dim m(1 To 2, 1 To 3) As Long\nDim x As Long\nx = LBound(m, 0)',
    'Dim m(1 To 2, 1 To 3) As Long\nDim d As Long\nd = 3\nDim x As Long\nx = UBound(m, d)',
  ]) {
    await check(sub(body), 'MacroRuntimeError (array dimension')
  }

  // Runtime subscript fault discards prior staged cell writes and messages;
  // a subsequent confirmed run recovers cleanly.
  await check(sub(
    'Dim a(1 To 2) As Long\nCells(1, 1).Value = 99\nMsgBox "discard"\na(3) = 1',
  ), 'MacroRuntimeError (array subscript')
  await check(sub('Dim a(1 To 1) As Long\na(1) = 42\nCells(1, 1).Value = a(1)'),
    { messages: [], value: null, changes: [[0, 0, 0, 42]] })

  // Unsupported faults: non-Long subscripts, non-Long LBound/UBound dimension,
  // non-Long declaration bounds, and invalid element assignment types.
  for (const body of [
    'Dim a(1 To 3) As Long\nDim x As Long\nx = a(1.5)',
    'Dim a(1 To 3) As Long\na(1.0) = 1',
    'Dim a(1 To 3) As Long\nDim x As Long\nx = a(4 / 2)',
    'Dim a(1 To 3) As Long\nDim x As Long\nx = a("1")',
    'Dim a(1 To 3) As Long\na(True) = 1',
    'Dim a(1 To 3) As Long\nDim x As Long\nx = a(1@)',
    'Dim a(1 To 3) As Long\nDim x As Long\nx = a(Empty)',
    'Dim a(1 To 3) As Long\nDim v As Variant\nv = 1.5\nDim x As Long\nx = a(v)',
    'Dim a(1 To 3) As Long\nDim v As Variant\nv = "1"\na(v) = 1',
    'Dim a(1 To 3) As Long\nDim v As Variant\nDim x As Long\nx = a(v)',
    'Dim a(1 To 3) As Long\nDim x As Long\nx = LBound(a, 1.0)',
    'Dim a(1 To 3) As Long\nDim x As Long\nx = UBound(a, "1")',
    'Dim a(1 To 3) As Long\nDim x As Long\nx = LBound(a, True)',
    'Dim a(1 To 3) As Long\nDim x As Long\nx = UBound(a, 1@)',
    'Dim a(1 To 3) As Long\nDim x As Long\nx = LBound(a, Empty)',
  ]) {
    await check(sub(body), 'MacroUnsupportedError (array index type')
  }
  for (const body of [
    'Dim a(1.5 To 3) As Long',
    'Dim a(1@ To 3) As Long',
  ]) {
    await check(sub(body), 'MacroUnsupportedError (array bound')
  }
  for (const [type, value, result] of [['Long', '1.5', 2], ['Long', '1@', 1], ['Double', '1@', 1]]) {
    await check(sub('Dim a(1 To 2) As ' + type + '\na(1) = ' + value + '\nCells(1,1).Value = a(1)'),
      { messages: [], value: null, changes: [[0, 0, 0, result]] })
  }
  for (const body of [
    'Dim a(1 To 2) As Long\na(1) = "1"',
    'Dim a(1 To 2) As Long\na(1) = True',
    'Dim a(1 To 2) As Long\na(1) = Empty',
    'Dim s(1 To 2) As String\ns(1) = 1',
    'Dim b(1 To 2) As Boolean\nb(1) = 1',
  ]) {
    await check(sub(body), 'MacroUnsupportedError (implicit conversion')
  }

  // Unsupported faults: wrong subscript arity.
  for (const body of [
    'Dim a(1 To 3) As Long\nDim x As Long\nx = a(1, 1)',
    'Dim a(1 To 3) As Long\na(1, 1) = 1',
    'Dim m(1 To 2, 1 To 2) As Long\nDim x As Long\nx = m(1)',
    'Dim m(1 To 2, 1 To 2) As Long\nm(1) = 1',
    'Dim m(1 To 2, 1 To 2) As Long\nDim x As Long\nx = m(1, 1, 1)',
  ]) {
    await check(sub(body), 'MacroUnsupportedError (array rank')
  }

  // Unsupported faults: passing array elements ByRef (explicit, omitted mode, 2D, Variant, dead branch).
  const refHelpers =
    '\nPrivate Sub TouchRef(ByRef x As Long)\nx = 2\nEnd Sub' +
    '\nPrivate Sub TouchOmit(x As Long)\nx = 2\nEnd Sub' +
    '\nPrivate Sub TouchVar(ByRef v As Variant)\nv = 2\nEnd Sub'
  for (const body of [
    'Dim a(1 To 2) As Long\nCall TouchRef(a(1))',
    'Dim a(1 To 2) As Long\nCall TouchOmit(a(1))',
    'Dim m(1 To 2, 1 To 2) As Long\nCall TouchRef(m(1, 1))',
    'Dim v(1 To 2) As Variant\nCall TouchVar(v(1))',
    'Dim a(1 To 2) As Long\nIf False Then\nCall TouchRef(a(1))\nEnd If',
  ]) {
    await check(sub(body) + refHelpers, 'MacroUnsupportedError (ByRef argument')
  }

  // Unsupported faults: whole arrays, dynamic arrays, ReDim, LBound/UBound misuse,
  // and forbidden contexts (host root shadowing, pure UDF workbook access).
  const valHelper = '\nPrivate Sub TakeVal(ByVal x As Long)\nEnd Sub'
  for (const [body, reason] of [
    ['Dim a(1 To 2) As Long\nDim x As Long\nx = a', 'array value'],
    ['Dim a(1 To 2) As Long\na = 1', 'assignment'],
    ['Dim a(1 To 2) As Long\nDim b(1 To 2) As Long\nb = a', 'array value'],
    ['Dim a(1 To 2) As Long\nCells(1, 1).Value = a', 'array value'],
    ['Dim a(1 To 2) As Long\nMsgBox a', 'array value'],
    ['Dim a(1 To 2) As Long\nCall TakeVal(a)', 'array value'],
    ['Dim a(1 To 2) As Long\nCall TouchRef(a)', 'ByRef argument'],
    ['Dim a(1 To 2) As Long\nIf IsEmpty(a) Then\nMsgBox "no"\nEnd If', 'array value'],
    ['Dim a(1 To 2) As Long\nFor a = 1 To 2\nNext a', 'counter'],
    ['Dim a(1 To 2) As Long\nSelect Case a\nCase 1\nMsgBox "no"\nEnd Select', 'array value'],
    ['Dim a(1 To 2) As Long\nCall a(1)', 'array value'],
    ['Dim x As Long\nx = LBound(x)', 'array bound'],
    ['Dim a(1 To 2) As Long\nDim x As Long\nx = UBound(a(1))', 'array bound'],
    ['Dim a(1 To 2) As Long\nDim x As Long\nx = LBound(a, 1, 2)', 'array bound'],
    ['Dim a() As Long\nMsgBox a', 'array value'],
    ['ReDim a(1 To 3) As Long', 'ReDim type'],
    ['If False Then\nErase a\nEnd If', 'Erase target'],
    ['Dim a(1 To 2) As Long\nReDim Preserve a(1 To 4)', 'ReDim target'],
    ['Dim Range(1 To 2) As Long\nRange("A1").Value = 1', 'ambiguous declaration'],
  ]) {
    await check(sub(body) + refHelpers + valHelper, 'MacroUnsupportedError (' + reason)
  }
  await check(
    'Function Main() As Long\nDim a(1 To 2) As Long\na(1) = Range("A1").Value\nMain = a(1)\nEnd Function',
    'MacroUnsupportedError (unbound member',
    { pure: true },
  )
}
