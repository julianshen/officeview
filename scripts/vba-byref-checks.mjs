// Synthetic D4 required ByRef parameter checks for invocation inside
// scripts/test-macro-worker.mjs.
export async function byrefChecks(check, sub) {
  // Button Sub entry calling helper with explicit ByRef and omitted passing mode
  // across all declared scalar types, writing mutated values to cells.
  await check(sub(
    'Dim a As Long\nDim b As Double\nDim c As Currency\nDim s As String\nDim f As Boolean\n' +
    'a = 3\nb = 1.5\nc = 10@\ns = "hi"\nf = False\n' +
    'Call UpdateAll(a, b, c, s, f)\n' +
    'Cells(1, 1).Value = a\nCells(1, 2).Value = b\nCells(1, 3).Value = c\nCells(1, 4).Value = s\nCells(1, 5).Value = f',
  ) +
    '\nPrivate Sub UpdateAll(ByRef a As Long, b As Double, ByRef c As Currency, s As String, ByRef f As Boolean)\n' +
    'a = a + 4\nb = b * 2\nc = c + 2.25@\ns = s & "!"\nf = Not f\nEnd Sub',
  { messages: [], value: null, changes: [[0, 0, 0, 7], [0, 0, 1, 3], [0, 0, 2, 12.25], [0, 0, 3, 'hi!'], [0, 0, 4, true]], currency: ['C1'] })

  // Pure UDF entry calling a Private Function with explicit ByRef and omitted passing mode.
  await check(
    'Function Main(ByVal start As Long) As Currency\n' +
    'Dim total As Currency\nDim bonus As Long\nDim stepVal As Currency\n' +
    'total = CCur(start)\nbonus = 2\n' +
    'stepVal = Adjust(total, bonus)\n' +
    'Main = total + stepVal + CCur(bonus)\n' +
    'End Function\n' +
    'Private Function Adjust(ByRef amt As Currency, extra As Long) As Currency\n' +
    'amt = amt + 1.5@\nextra = extra + 3\nAdjust = 0.25@\nEnd Function',
    { messages: [], value: 16.75 },
    { pure: true, args: [10] },
  )

  // Live duplicate alias: passing the same variable twice observes mutations immediately
  // through the second alias (not copy-in/copy-out), for both Long and Variant.
  await check(
    'Function Main(ByVal start As Long) As Long\n' +
    'Dim x As Long\nDim seen As Long\n' +
    'x = start\nseen = DoubleAlias(x, x)\n' +
    'Main = seen * 100 + x\n' +
    'End Function\n' +
    'Private Function DoubleAlias(ByRef a As Long, b As Long) As Long\n' +
    'a = a + 5\nDoubleAlias = b\nb = b * 2\nEnd Function',
    { messages: [], value: 816 },
    { pure: true, args: [3] },
  )
  await check(sub(
    'Dim v As Variant\nv = 10\nCall AliasVar(v, v)\nCells(1, 1).Value = v',
  ) +
    '\nPrivate Sub AliasVar(ByRef a As Variant, ByRef b As Variant)\n' +
    'a = 4.25@\nb = b + 0.75@\nEnd Sub',
  { messages: [], value: null, changes: [[0, 0, 0, 5]], currency: ['A1'] })

  // Multi-hop alias forwarding (Main -> Middle -> Leaf) and ByVal breaking alias.
  await check(
    'Function Main(ByVal start As Long) As Long\n' +
    'Dim x As Long\nDim ignored As Long\n' +
    'x = start\nignored = Middle(x)\nMain = x\n' +
    'End Function\n' +
    'Private Function Middle(ByRef m As Long) As Long\n' +
    'Dim t As Long\nt = Leaf(m)\nt = CopyOnly(m)\nMiddle = m\n' +
    'End Function\n' +
    'Private Function Leaf(leafVar As Long) As Long\n' +
    'leafVar = leafVar + 7\nLeaf = leafVar\n' +
    'End Function\n' +
    'Private Function CopyOnly(ByVal copyVar As Long) As Long\n' +
    'copyVar = copyVar + 100\nCopyOnly = copyVar\n' +
    'End Function',
    { messages: [], value: 12 },
    { pure: true, args: [5] },
  )

  // Nested ByRef calls inside a single expression, with trailing Optional ByVal, and Select Case.
  await check(
    'Function Main() As Long\n' +
    'Dim x As Long\nDim sum As Long\n' +
    'x = 1\nsum = Bump(x) + Bump(x, 4)\n' +
    'Select Case Bump(x)\nCase 7\nMain = sum * 10 + x\nCase Else\nMain = -1\nEnd Select\n' +
    'End Function\n' +
    'Private Function Bump(ByRef n As Long, Optional ByVal delta As Long = 1) As Long\n' +
    'n = n + delta\nBump = n\nEnd Function',
    { messages: [], value: 87 },
    { pure: true },
  )

  // Recursion with a forwarded ByRef Currency accumulator, plus call-frame limit refusal.
  const recursiveAccum =
    'Function Main(ByVal n As Long) As Currency\n' +
    'Dim acc As Currency\nDim done As Long\n' +
    'done = Accum(n, acc)\nMain = acc\n' +
    'End Function\n' +
    'Private Function Accum(ByVal n As Long, ByRef acc As Currency) As Long\n' +
    'If n <= 0 Then\nAccum = 0\nElse\nacc = acc + CCur(n) * 0.5@\nAccum = Accum(n - 1, acc)\nEnd If\n' +
    'End Function'
  await check(recursiveAccum, { messages: [], value: 7.5 }, { pure: true, args: [5] })
  await check(recursiveAccum, 'MacroLimitError', { pure: true, args: [40] })

  // Mutating a For loop Long counter through ByRef advances the live counter.
  await check(sub(
    'Dim i As Long\nDim hits As Long\n' +
    'For i = 1 To 5\nhits = hits + 1\nCall Advance(i)\nNext i\n' +
    'Cells(1, 1).Value = hits\nCells(1, 2).Value = i',
  ) + '\nPrivate Sub Advance(ByRef k As Long)\nk = k + 1\nEnd Sub',
  { messages: [], value: null, changes: [[0, 0, 0, 3], [0, 0, 1, 7]] })

  // Retyping a Variant through ByRef (Empty -> scalars -> Empty -> Currency) and
  // forwarding an assigned/supplied Optional ByVal Variant parameter to ByRef.
  await check(sub(
    'Dim v As Variant\nCall Cycle(v)\n' +
    'If Not IsEmpty(v) Then\nMsgBox "not-empty"\nEnd If\n' +
    'Call SetCur(v)\n' +
    'If v = 12.3456@ And Round(v, 2) = 12.35@ Then\nCells(1, 1).Value = v\nMsgBox "cur"\nEnd If',
  ) +
    '\nPrivate Sub Cycle(ByRef x As Variant)\n' +
    'If Not IsEmpty(x) Then\nMsgBox "bad-start"\nEnd If\n' +
    'x = 9\nx = "text"\nx = True\nx = Empty\nEnd Sub\n' +
    'Private Sub SetCur(x As Variant)\nx = 12.3456@\nEnd Sub',
  { messages: ['cur'], value: null, changes: [[0, 0, 0, 12.35]], currency: ['A1'] })

  const optToByRef =
    'Function Main(Optional ByVal x As Variant) As Long\n' +
    'If IsMissing(x) Then\nx = 10\nEnd If\n' +
    'Dim r As Long\nr = BumpVar(x)\nMain = x\n' +
    'End Function\n' +
    'Private Function BumpVar(ByRef v As Variant) As Long\nv = v + 5\nBumpVar = 0\nEnd Function'
  await check(optToByRef, { messages: [], value: 15 }, { pure: true })
  await check(optToByRef, { messages: [], value: 9 }, { pure: true, args: [4] })

  // Exact 64-bit Currency precision through ByRef, lossy export refusal, and overflow rollback.
  await check(sub(
    'Dim a As Currency\na = 922337203685477.5806@\nCall AddTiny(a)\n' +
    'If a = 922337203685477.5807@ Then\nCall SubTiny(a)\n' +
    'If a = 922337203685477.5806@ Then\nMsgBox "exact64"\nEnd If\nEnd If',
  ) +
    '\nPrivate Sub AddTiny(ByRef c As Currency)\nc = c + 0.0001@\nEnd Sub\n' +
    'Private Sub SubTiny(c As Currency)\nc = c - 0.0001@\nEnd Sub',
  { messages: ['exact64'], value: null })
  await check(sub(
    'Dim a As Currency\na = 922337203685477.5806@\nCall AddTiny(a)\nCells(1, 1).Value = a',
  ) + '\nPrivate Sub AddTiny(ByRef c As Currency)\nc = c + 0.0001@\nEnd Sub',
  'MacroUnsupportedError (numeric precision')
  await check(sub(
    'Dim a As Currency\na = 922337203685477.5807@\nCells(1, 1).Value = 1@\nMsgBox "discard"\nCall AddTiny(a)',
  ) + '\nPrivate Sub AddTiny(ByRef c As Currency)\nc = c + 0.0001@\nEnd Sub',
  'MacroRuntimeError (overflow')

  // Stale frames: reusing a frame across ByRef -> ByVal -> ByRef(other) -> Optional
  // must never retain an earlier alias pointer.
  await check(sub(
    'Dim a As Long\nDim b As Long\na = 10\nb = 20\n' +
    'Call SetRef(a, 11)\nCall SetVal(a, 99)\nCall SetRef(b, 22)\nCall OptVal()\n' +
    'If a = 11 And b = 22 Then\nMsgBox "clean"\nEnd If',
  ) +
    '\nPrivate Sub SetRef(ByRef x As Long, ByVal v As Long)\nx = v\nEnd Sub\n' +
    'Private Sub SetVal(ByVal x As Long, ByVal v As Long)\nx = v\nEnd Sub\n' +
    'Private Sub OptVal(Optional ByVal x As Long = 77)\nx = x + 1\nEnd Sub',
  { messages: ['clean'], value: null })

  // Refusals: ByRef argument must be a bare local/parameter name (not grouped,
  // literal, expression, cell, Empty literal, or function result slot).
  const touchLong = '\nPrivate Sub Touch(ByRef x As Long)\nx = 2\nEnd Sub'
  const touchVar = '\nPrivate Sub TouchVar(ByRef v As Variant)\nv = 2\nEnd Sub'
  for (const body of [
    'Dim x As Long\nx = 1\nCall Touch((x))',
    'Dim x As Long\nTouch (x)',
    'Dim x As Long\nTouch(x)',
    'Call Touch(1)',
    'Dim x As Long\nx = 1\nCall Touch(x + 1)',
    'Dim x As Long\nx = -1\nCall Touch(Abs(x))',
    'Call Touch(Cells(1, 1).Value)',
    'Call Touch(Range("A1").Value)',
    'If False Then\nCall Touch(1)\nEnd If',
  ]) {
    await check(sub(body) + touchLong, 'MacroUnsupportedError (ByRef argument')
  }
  await check(sub('Call TouchVar(Empty)') + touchVar, 'MacroUnsupportedError (ByRef argument')
  await check(
    'Function Main() As Long\nMain = 1\nMain = TouchFn(Main)\nEnd Function\n' +
    'Private Function TouchFn(ByRef x As Long) As Long\nx = 2\nTouchFn = x\nEnd Function',
    'MacroUnsupportedError (ByRef argument',
    { pure: true },
  )

  await check(sub('Call Touch()') + touchLong, 'MacroUnsupportedError (call signature')
  await check(sub('Call Touch(Other)') + touchLong + '\nPrivate Function Other() As Long\nOther = 1\nEnd Function',
    'MacroUnsupportedError (ByRef argument')
  await check(sub('Dim x As Long\nx = 5\nCopyOnly(x)\nCells(1,1).Value = x') +
    '\nPrivate Sub CopyOnly(ByVal n As Long)\nCall Touch(n)\nEnd Sub' + touchLong,
  { messages: [], value: null, changes: [[0, 0, 0, 5]] })

  // The counter is an alias in the callee, including its Next and early return.
  await check(sub('Dim n As Long\nCall Count(n)\nCells(1,1).Value = n') +
    '\nPrivate Sub Count(ByRef k As Long)\nFor k = 1 To 4\nNext k\nExit Sub\nk = 99\nEnd Sub',
  { messages: [], value: null, changes: [[0, 0, 0, 5]] })
  // Reuse a parameter slot as a local and then a function result.
  await check(sub('Dim x As Long\nCall Touch(x)\nCall LocalOnly()\nCells(1,1).Value = Answer()\nCells(1,2).Value = x') +
    touchLong + '\nPrivate Sub LocalOnly()\nDim n As Long\nn = 42\nEnd Sub\nPrivate Function Answer() As Long\nAnswer = 8\nEnd Function',
  { messages: [], value: null, changes: [[0, 0, 0, 8], [0, 0, 1, 2]] })

  // Later arguments can mutate an earlier reference before callee entry.
  await check(sub('Dim x As Long\nx = 1\nCall Add(x, Change(x))\nCells(1,1).Value = x') +
    '\nPrivate Sub Add(ByRef a As Long, ByVal b As Long)\na = a + b\nEnd Sub' +
    '\nPrivate Function Change(ByRef v As Long) As Long\nv = 10\nChange = 3\nEnd Function',
  { messages: [], value: null, changes: [[0, 0, 0, 13]] })
  // A nested frame may alias its own local without changing the parent's alias.
  await check(sub('Dim x As Long\nx = 1\nCall SumDown(x, 3)\nCells(1,1).Value = x') +
    '\nPrivate Sub SumDown(ByRef acc As Long, ByVal n As Long)\nDim part As Long\npart = n\n' +
    'If n > 0 Then\nCall SumDown(part, n - 1)\nEnd If\nacc = acc + part\nEnd Sub',
  { messages: [], value: null, changes: [[0, 0, 0, 7]] })

  // Interleave reference and value arguments. Only the latter consume
  // expression slots, even with an optional tail and a nested call.
  const interleaved =
    'Function Main(ByVal x As Long) As Long\nDim y As Long\nDim r As Long\ny = 2\n' +
    'r = Mix(x, x + 1, y, Abs(-3), x)\nMain = x * 100 + y * 10 + r\nEnd Function\n' +
    'Private Function Mix(a As Long, ByVal b As Long, c As Long, ByVal d As Long, e As Long, Optional ByVal f As Long = 4) As Long\n' +
    'a = b\nc = c + d\nMix = e + f\nEnd Function'
  await check(interleaved, { messages: [], value: 357 }, { pure: true, args: [2] })
  await check(interleaved.replace('Abs(-3), x)', 'Abs(-3), x, 1)'), { messages: [], value: 354 }, { pure: true, args: [2] })

  // Refusals: exact declared scalar type required (no widening or Variant boxing/unboxing).
  const typedHelpers =
    '\nPrivate Sub WantLong(ByRef x As Long)\nx = 1\nEnd Sub' +
    '\nPrivate Sub WantDouble(ByRef x As Double)\nx = 1.5\nEnd Sub' +
    '\nPrivate Sub WantCur(ByRef x As Currency)\nx = 1@\nEnd Sub' +
    '\nPrivate Sub WantVar(ByRef x As Variant)\nx = 1\nEnd Sub'
  for (const body of [
    'Dim x As Long\nCall WantDouble(x)',
    'Dim x As String\nCall WantLong(x)',
    'Dim x As Boolean\nCall WantLong(x)',
    'Dim x As Long\nCall WantCur(x)',
    'Dim x As Long\nCall WantVar(x)',
    'Dim x As Double\nCall WantCur(x)',
    'Dim x As Currency\nCall WantDouble(x)',
    'Dim v As Variant\nv = 1\nCall WantLong(v)',
    'Dim i As Long\nFor i = 1 To 2\nCall WantDouble(i)\nNext i',
  ]) {
    await check(sub(body) + typedHelpers, 'MacroUnsupportedError (ByRef type')
  }

  // Refusals: top-level ByRef (explicit or omitted mode) entries are not allowed.
  await check(
    'Function Main(ByRef x As Long) As Long\nMain = x\nEnd Function',
    'MacroUnsupportedError (ByRef entry',
    { pure: true, args: [1] },
  )
  await check(
    'Function Main(x As Long) As Long\nMain = x\nEnd Function',
    'MacroUnsupportedError (ByRef entry',
    { pure: true, args: [1] },
  )
  await check(
    'Function Main(ByVal a As Long, ByRef b As Variant) As Long\nMain = a\nEnd Function',
    'MacroUnsupportedError (ByRef entry',
    { pure: true, args: [1, 2] },
  )

  // Refusals: omitted (Missing) Optional Variant cannot be passed ByRef.
  await check(
    sub('Call Forward()') +
    '\nPrivate Sub Forward(Optional ByVal x As Variant)\nCall WantVar(x)\nEnd Sub' +
    '\nPrivate Sub WantVar(ByRef v As Variant)\nv = 1\nEnd Sub',
    'MacroUnsupportedError (missing argument',
  )
  await check(
    'Function Main(Optional ByVal x As Variant) As Long\nMain = WantVarFn(x)\nEnd Function\n' +
    'Private Function WantVarFn(ByRef v As Variant) As Long\nv = 1\nWantVarFn = 1\nEnd Function',
    'MacroUnsupportedError (missing argument',
    { pure: true },
  )

  // Refusals: Optional ByRef, omitted mode on Optional, pure UDF calling Sub, IsMissing on ByRef.
  for (const source of [
    sub('Dim x As Long\nCall Bad(x)') + '\nPrivate Sub Bad(Optional ByRef x As Long = 1)\nEnd Sub',
    sub('Dim x As Long\nCall Bad(x)') + '\nPrivate Sub Bad(Optional x As Long = 1)\nEnd Sub',
    sub('Dim v As Variant\nCall Bad(v)') + '\nPrivate Sub Bad(Optional ByRef v As Variant)\nEnd Sub',
    sub('Dim v As Variant\nIf CheckMiss(v) Then\nMsgBox "no"\nEnd If') +
      '\nPrivate Function CheckMiss(ByRef x As Variant) As Boolean\nCheckMiss = IsMissing(x)\nEnd Function',
  ]) {
    await check(source, source.includes('CheckMiss') ? 'MacroUnsupportedError (IsMissing parameter' : 'MacroUnsupportedError (ByRef parameter')
  }
  await check(
    'Function Main(ByVal n As Long) As Long\nCall BumpSub(n)\nMain = n\nEnd Function\n' +
    'Private Sub BumpSub(ByRef x As Long)\nx = x + 1\nEnd Sub',
    'MacroUnsupportedError (call signature',
    { pure: true, args: [1] },
  )

  // Work budget under repeated ByRef calls, followed by clean confirmed recovery.
  await check(sub(
    'Dim i As Long\nDim n As Long\nFor i = 1 To 50000\nCall StepRef(n)\nNext i',
  ) + '\nPrivate Sub StepRef(ByRef x As Long)\nx = x + 1\nEnd Sub', 'MacroLimitError')
  await check(sub(
    'Dim n As Long\nn = 4\nCall StepRef(n)\nIf n = 5 Then\nMsgBox "ok"\nEnd If',
  ) + '\nPrivate Sub StepRef(ByRef x As Long)\nx = x + 1\nEnd Sub', { messages: ['ok'], value: null })
}
