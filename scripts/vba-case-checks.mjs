// Synthetic D1 Select Case checks (R1, R2, R3, type mismatches, signed/range
// positives) for invocation inside scripts/test-macro-worker.mjs.
export async function caseChecks(check, sub) {
  await check(sub('Select Case 1\nCase 1\nMsgBox "first"\nCase "two"\nEnd Select'), 'MacroUnsupportedError (mixed Case literals')
  await check(sub('Select Case 1\nCase 1\nCase 2 To 9007199254740993\nEnd Select'), 'MacroUnsupportedError (numeric precision')
  await check(sub('Select Case 1\nCase 1\nCase Else\nCall BadHelper()\nEnd Select') +
    '\nPrivate Sub BadHelper()\nUnknownCall()\nEnd Sub', 'MacroUnsupportedError (member')
  await check(sub('Do While True\nSelect Case 1\nCase 1\nSelect Case 2\nCase 2\nExit Do\nEnd Select\nEnd Select\nLoop\nMsgBox "out"'),
    { messages: ['out'], value: null })
  await check('Function Main() As Long\nSelect Case Pick()\nCase 2\nMain = 3\nExit Function\nEnd Select\nMain = 0\nEnd Function' +
    '\nPrivate Function Pick() As Long\nSelect Case 1\nCase 1\nPick = 2\nEnd Select\nEnd Function',
    { messages: [], value: 3 }, { pure: true })
  // R1: forbidden or unbound operations hidden in later/unreached Case clauses
  // must refuse the entire invocation before any message or cell edit.
  await check(sub(
    'Cells(1, 1).Value = 1\nMsgBox "discard"\nSelect Case 1\nCase 1\nMsgBox "matched"\nCase 2\nShell "inert"\nCase Else\nEnd Select',
  ), 'MacroForbiddenError')
  await check(sub(
    'Cells(1, 1).Value = 1\nSelect Case 1\nCase 1\nCells(1, 1).Value = 2\nCase Else\nCall BadHelper()\nEnd Select',
  ) + '\nPrivate Sub BadHelper()\nCreateObject "inert"\nEnd Sub', 'MacroForbiddenError')
  await check(sub(
    'Cells(1, 1).Value = 1\nSelect Case 1\nCase 1\nCells(1, 1).Value = 2\nCase 2\nUnknownCall()\nEnd Select',
  ), 'MacroUnsupportedError')
  await check(
    'Function Main(ByVal x As Long) As Long\nSelect Case x\nCase 1\nMain = 10\nCase 2\nShell "inert"\nEnd Select\nEnd Function',
    'MacroForbiddenError',
    { pure: true, args: [1] },
  )
  await check(
    'Function Main(ByVal x As Long) As Long\nSelect Case x\nCase 1\nMain = 10\nCase Else\nMsgBox "discard"\nEnd Select\nEnd Function',
    'MacroForbiddenError',
    { pure: true, args: [1] },
  )

  // R2: UDF with worksheet reads in an unchosen helper or selector helper must
  // be refused under the pure-function rule.
  await check(
    'Function Main(ByVal x As Long) As Double\nMain = 5\nSelect Case x\nCase 1\nMain = 10\nCase 2\nMain = ReadSheet()\nEnd Select\nEnd Function\nPrivate Function ReadSheet() As Double\nReadSheet = Range("A1").Value\nEnd Function',
    'MacroUnsupportedError (unbound member',
    { pure: true, args: [1] },
  )
  await check(
    'Function Main(ByVal x As Long) As Double\nSelect Case x\nCase 1\nMain = 10\nCase Else\nMain = ReadCell()\nEnd Select\nEnd Function\nPrivate Function ReadCell() As Double\nReadCell = Cells(1, 1).Value\nEnd Function',
    'MacroUnsupportedError (unbound member',
    { pure: true, args: [1] },
  )
  await check(
    'Function Main(ByVal x As Long) As Double\nSelect Case PeekSheet()\nCase 1\nMain = 10\nCase Else\nMain = x\nEnd Select\nEnd Function\nPrivate Function PeekSheet() As Double\nPeekSheet = Range("A1").Value\nEnd Function',
    'MacroUnsupportedError (unbound member',
    { pure: true, args: [1] },
  )

  // R3: resource limits (block depth > 64, long Case list > 20,000 nodes,
  // call frames > 32, comparison work > 100,000 steps) and fresh-run recovery.
  const deepBlocks = 'Select Case 1\nCase 1\n'.repeat(65) + 'MsgBox "deep"\n' + 'End Select\n'.repeat(65)
  await check(sub(deepBlocks), 'MacroLimitError')
  const longList = Array.from({ length: 20001 }, (_, i) => i + 1).join(', ')
  await check(sub('Select Case 0\nCase ' + longList + '\nMsgBox "hit"\nEnd Select'), 'MacroLimitError')
  await check(
    'Function Main(ByVal n As Long) As Long\nSelect Case n\nCase 0\nMain = 0\nCase Else\nMain = Main(n - 1)\nEnd Select\nEnd Function',
    'MacroLimitError',
    { pure: true, args: [40] },
  )
  // 300 iterations alone are cheap. Charging each list test must exhaust the budget.
  const misses = Array.from({ length: 400 }, (_, i) => i + 301).join(', ')
  await check(sub('Dim i As Long\nFor i = 1 To 300\nSelect Case i\nCase ' + misses +
    '\nMsgBox "miss"\nEnd Select\nNext i'), 'MacroLimitError (work budget')
  const atLimit = 'Select Case 1\nCase 1\n'.repeat(64) + 'MsgBox "ok"\n' + 'End Select\n'.repeat(64)
  await check(sub(atLimit), { messages: ['ok'], value: null })
  await check(sub('Select Case Cells(1,1).Value\nCase 1\nEnd Select'), 'MacroUnsupportedError (empty selector')
  // A fresh confirmed run still works after R3 limit failures.
  await check(sub('Select Case 2\nCase 1\nMsgBox "one"\nCase 2\nMsgBox "two"\nEnd Select'), { messages: ['two'], value: null })

  // Type mismatch refusals: no implicit conversion between String, Boolean and numbers.
  await check(sub('MsgBox "discard"\nSelect Case "1"\nCase 1\nMsgBox "hit"\nEnd Select'), 'MacroUnsupportedError (expected number')
  await check(
    'Function Main(ByVal x As Long) As Long\nSelect Case x\nCase "1"\nMain = 1\nEnd Select\nEnd Function',
    'MacroUnsupportedError (expected number',
    { pure: true, args: [1] },
  )
  await check(
    'Function Main(ByVal flag As Boolean) As Long\nSelect Case flag\nCase -1\nMain = 1\nEnd Select\nEnd Function',
    'MacroUnsupportedError (expected number',
    { pure: true, args: [true] },
  )
  await check(
    'Function Main(ByVal flag As Boolean) As Long\nSelect Case flag\nCase "True"\nMain = 1\nEnd Select\nEnd Function',
    'MacroUnsupportedError (expected number',
    { pure: true, args: [true] },
  )
  await check(
    'Function Main(ByVal x As Long) As Long\nSelect Case x\nCase True\nMain = 1\nEnd Select\nEnd Function',
    'MacroUnsupportedError (expected number',
    { pure: true, args: [-1] },
  )
  await check(
    'Function Main(ByVal code As String) As Long\nSelect Case code\nCase 1 To 5\nMain = 1\nEnd Select\nEnd Function',
    'MacroUnsupportedError (expected number',
    { pure: true, args: ['3'] },
  )
  await check(
    'Function Main(ByVal flag As Boolean) As Long\nSelect Case flag\nCase Is < 0\nMain = 1\nEnd Select\nEnd Function',
    'MacroUnsupportedError (expected number',
    { pure: true, args: [true] },
  )

  // Signed numeric literals, inclusive numeric ranges, Is comparisons and exact Long widening.
  const signedTiers =
    'Function Main(ByVal x As Double) As Long\n' +
    'Select Case x\n' +
    'Case Is <= -10.5\nMain = 1\n' +
    'Case -10 To -1\nMain = 2\n' +
    'Case -0.5, +0, +0.5\nMain = 3\n' +
    'Case 1 To +5\nMain = 4\n' +
    'Case Is > 5.5\nMain = 5\n' +
    'Case Else\nMain = 0\n' +
    'End Select\n' +
    'End Function'
  for (const [arg, expected] of [[-10.5, 1], [-10, 2], [-1, 2], [-0.5, 3], [0, 3], [0.5, 3], [1, 4], [5, 4], [5.25, 0], [6, 5]]) {
    await check(signedTiers, { messages: [], value: expected }, { pure: true, args: [arg] })
  }

  const longWidening =
    'Function Main(ByVal x As Long) As Long\n' +
    'Select Case x\n' +
    'Case -2.5 To -1.5\nMain = 1\n' +
    'Case 5.0\nMain = 2\n' +
    'Case Is >= 10.5\nMain = 3\n' +
    'Case Else\nMain = 0\n' +
    'End Select\n' +
    'End Function'
  for (const [arg, expected] of [[-2, 1], [5, 2], [10, 0], [11, 3]]) {
    await check(longWidening, { messages: [], value: expected }, { pure: true, args: [arg] })
  }

  const signedNotEqual =
    'Function Main(ByVal x As Long) As Long\nMain = 99\nSelect Case x\nCase Is <> -1\nMain = 1\nEnd Select\nEnd Function'
  await check(signedNotEqual, { messages: [], value: 99 }, { pure: true, args: [-1] })
  await check(signedNotEqual, { messages: [], value: 1 }, { pure: true, args: [0] })

  await check(sub(
    'Dim v As Long\nv = -3\nSelect Case v\nCase Is < -5\nCells(1, 1).Value = 1\nCase -5 To -1\nCells(1, 1).Value = 2\nCase -3\nCells(1, 1).Value = 3\nEnd Select',
  ), { messages: [], value: null, changes: [[0, 0, 0, 2]] })
}
