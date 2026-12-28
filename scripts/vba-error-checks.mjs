// Synthetic VBA error-handling checks for invocation inside
// scripts/test-macro-worker.mjs. Hand-derived from VBA runtime error rules:
// only modeled VBA runtime errors (6, 9, 11 and selected 1004) are catchable; protection,
// forbidden, unsupported and resource refusals always abort with full rollback.
export async function errorChecks(check, sub) {
  const protectedBook = [['Data', [[1, 1, 0, 11], [2, 2, 1, 3]]]]

  // On Error Resume Next: Err.Number for overflow (6), division by zero (11)
  // and subscript out of range (9); faulting RHS preserves LHS; Err.Clear resets to 0.
  await check(sub(
    'Dim a(1 To 2) As Long\n' +
    'Dim x As Long\n' +
    'Dim y As Double\n' +
    'x = 5\n' +
    'On Error Resume Next\n' +
    'x = 2147483647 + 1\n' +
    'Cells(1, 1).Value = Err.Number\n' +
    'Cells(1, 2).Value = x\n' +
    'Err.Clear\n' +
    'Cells(1, 3).Value = Err.Number\n' +
    'y = 1 / 0\n' +
    'Cells(1, 4).Value = Err.Number\n' +
    'x = a(3)\n' +
    'Cells(1, 5).Value = Err.Number\n' +
    'Err.Clear\n' +
    'Cells(1, 6).Value = Err.Number',
  ), {
    messages: [],
    value: null,
    changes: [[0, 0, 0, 6], [0, 0, 1, 5], [0, 0, 2, 0], [0, 0, 3, 11], [0, 0, 4, 9], [0, 0, 5, 0]],
  })

  // Pure Function under On Error Resume Next covering 16-bit literal overflow (6),
  // Err.Clear (0), division by zero (11) and bad array subscript (9).
  await check(
    'Function Main() As Long\n' +
    'Dim a(1 To 2) As Long\n' +
    'Dim n As Long\n' +
    'Dim y As Double\n' +
    'Dim total As Long\n' +
    'On Error Resume Next\n' +
    'n = 2000 * 365\n' +
    'total = Err.Number * 10000\n' +
    'Err.Clear\n' +
    'total = total + Err.Number * 1000\n' +
    'y = 1 / 0\n' +
    'total = total + Err.Number * 100\n' +
    'a(3) = 1\n' +
    'total = total + Err.Number\n' +
    'Main = total\n' +
    'End Function',
    { messages: [], value: 61109 },
    { pure: true },
  )

  // On Error GoTo label with Exit Sub and Resume Next: handler captures Err.Number,
  // Resume Next clears Err.Number to 0 and continues after the faulting statement.
  await check(sub(
    'Dim y As Double\n' +
    'Dim seen As Long\n' +
    'On Error GoTo Handle\n' +
    'y = 1 / 0\n' +
    'Cells(1, 1).Value = seen\n' +
    'Cells(1, 2).Value = Err.Number\n' +
    'Exit Sub\n' +
    'Handle:\n' +
    'seen = Err.Number\n' +
    'Resume Next',
  ), { messages: [], value: null, changes: [[0, 0, 0, 11], [0, 0, 1, 0]] })

  // On Error GoTo label in a pure Function: Exit Function skips the handler on
  // success; division by zero transfers to Handle and returns Err.Number (11).
  const safeDiv =
    'Function Main(ByVal d As Double) As Long\n' +
    'Dim q As Double\n' +
    'On Error GoTo Handle\n' +
    'q = 10 / d\n' +
    'Main = 100\n' +
    'Exit Function\n' +
    'Handle:\n' +
    'Main = Err.Number\n' +
    'End Function'
  await check(safeDiv, { messages: [], value: 100 }, { pure: true, args: [2] })
  await check(safeDiv, { messages: [], value: 11 }, { pure: true, args: [0] })

  // On Error GoTo 0 clears Err.Number and disables the active handler; a later
  // runtime error aborts the run and discards earlier writes and messages.
  await check(sub(
    'Dim y As Double\n' +
    'On Error Resume Next\n' +
    'y = 1 / 0\n' +
    'Cells(1, 1).Value = Err.Number\n' +
    'On Error GoTo 0\n' +
    'Cells(1, 2).Value = Err.Number',
  ), { messages: [], value: null, changes: [[0, 0, 0, 11], [0, 0, 1, 0]] })
  await check(sub(
    'Dim y As Double\n' +
    'On Error Resume Next\n' +
    'y = 1 / 0\n' +
    'Cells(1, 1).Value = 7\n' +
    'MsgBox "discard"\n' +
    'On Error GoTo 0\n' +
    'y = 1 / 0',
  ), 'MacroRuntimeError')
  await check(
    'Function Main() As Long\n' +
    'Dim y As Double\n' +
    'On Error GoTo Handle\n' +
    'On Error GoTo 0\n' +
    'y = 1 / 0\n' +
    'Main = 1\n' +
    'Exit Function\n' +
    'Handle:\n' +
    'Main = 99\n' +
    'End Function',
    'MacroRuntimeError',
    { pure: true },
  )

  // A runtime fault raised while already inside an active error handler is
  // unhandled and rolls back prior staged edits and messages.
  await check(sub(
    'Dim y As Double\n' +
    'Cells(1, 1).Value = 1\n' +
    'MsgBox "discard"\n' +
    'On Error GoTo Handle\n' +
    'y = 1 / 0\n' +
    'Exit Sub\n' +
    'Handle:\n' +
    'y = 1 / 0',
  ), 'MacroRuntimeError')

  // Helper faults: unhandled helper errors unwind to the caller's handler
  // (On Error GoTo label and On Error Resume Next), skipping remaining helper lines.
  await check(sub(
    'On Error GoTo Handle\n' +
    'Call Boom()\n' +
    'Cells(1, 1).Value = 1\n' +
    'Exit Sub\n' +
    'Handle:\n' +
    'Cells(1, 2).Value = Err.Number',
  ) + '\nPrivate Sub Boom()\nDim y As Double\ny = 1 / 0\nCells(1, 3).Value = 99\nEnd Sub',
  { messages: [], value: null, changes: [[0, 0, 1, 11]] })
  await check(sub(
    'On Error Resume Next\n' +
    'Call Spill()\n' +
    'Cells(1, 1).Value = Err.Number',
  ) + '\nPrivate Sub Spill()\nDim n As Long\nn = 2147483647 + 1\nCells(1, 2).Value = 99\nEnd Sub',
  { messages: [], value: null, changes: [[0, 0, 0, 6]] })
  await check(
    'Function Main() As Long\n' +
    'Dim seen As Long\n' +
    'On Error GoTo Handle\n' +
    'Main = BadIndex()\n' +
    'Main = seen * 10 + Err.Number\n' +
    'Exit Function\n' +
    'Handle:\n' +
    'seen = Err.Number\n' +
    'Resume Next\n' +
    'End Function\n' +
    'Private Function BadIndex() As Long\n' +
    'Dim a(1 To 2) As Long\n' +
    'BadIndex = a(5)\n' +
    'End Function',
    { messages: [], value: 90 },
    { pure: true },
  )

  // Helper handles its own fault locally without triggering the caller's handler.
  await check(
    'Function Main() As Long\n' +
    'Dim r As Long\n' +
    'On Error GoTo Outer\n' +
    'r = SafeDiv(10, 0)\n' +
    'Main = r + Err.Number\n' +
    'Exit Function\n' +
    'Outer:\n' +
    'Main = -1\n' +
    'End Function\n' +
    'Private Function SafeDiv(ByVal a As Double, ByVal b As Double) As Long\n' +
    'Dim q As Double\n' +
    'On Error GoTo Inner\n' +
    'q = a / b\n' +
    'SafeDiv = 1\n' +
    'Exit Function\n' +
    'Inner:\n' +
    'SafeDiv = Err.Number\n' +
    'Err.Clear\n' +
    'End Function',
    { messages: [], value: 11 },
    { pure: true },
  )

  // Unhandled helper fault after On Error GoTo 0 aborts and rolls back caller writes.
  await check(sub(
    'Cells(1, 1).Value = 1\n' +
    'MsgBox "discard"\n' +
    'On Error GoTo 0\n' +
    'Call Boom()',
  ) + '\nPrivate Sub Boom()\nDim y As Double\ny = 1 / 0\nEnd Sub', 'MacroRuntimeError')

  // Non-runtime refusals are never catchable, even under On Error Resume Next or
  // On Error GoTo label, and must roll back prior writes and messages.
  await check(sub(
    'Cells(1, 1).Value = 99\n' +
    'MsgBox "discard"\n' +
    'On Error Resume Next\n' +
    'Cells(2, 2).Value = 5\n' +
    'Cells(1, 2).Value = Err.Number',
  ), 'MacroProtectionError', { workbook: protectedBook })
  await check(sub(
    'Cells(1, 1).Value = 99\n' +
    'MsgBox "discard"\n' +
    'On Error GoTo Handle\n' +
    'Cells(1, 16385).Value = 1\n' +
    'Exit Sub\n' +
    'Handle:\n' +
    'Cells(1, 2).Value = Err.Number',
  ), 'MacroProtectionError')
  await check(sub(
    'Cells(1, 1).Value = 99\n' +
    'MsgBox "discard"\n' +
    'On Error Resume Next\n' +
    'Shell "inert"',
  ), 'MacroForbiddenError')
  await check(
    'Function Main() As Long\n' +
    'On Error GoTo Handle\n' +
    'Main = 1\n' +
    'Exit Function\n' +
    'Handle:\n' +
    'CreateObject "inert"\n' +
    'End Function',
    'MacroForbiddenError',
    { pure: true },
  )
  await check(sub(
    'Cells(1, 1).Value = 99\n' +
    'MsgBox "discard"\n' +
    'On Error Resume Next\n' +
    'UnknownCall()',
  ), 'MacroUnsupportedError')
  await check(
    'Function Main() As Double\n' +
    'On Error Resume Next\n' +
    'Main = Range("A1").Value\n' +
    'End Function',
    'MacroUnsupportedError',
    { pure: true },
  )
  await check(
    'Function Main() As Double\n' +
    'On Error GoTo Handle\n' +
    'Main = 1\n' +
    'Exit Function\n' +
    'Handle:\n' +
    'Main = Cells(1, 1).Value\n' +
    'End Function',
    'MacroUnsupportedError',
    { pure: true },
  )
  await check(sub(
    'Cells(1, 1).Value = 99\n' +
    'MsgBox "discard"\n' +
    'On Error Resume Next\n' +
    'Do While True\n' +
    'Loop',
  ), 'MacroLimitError')
  await check(
    'Function Main() As Long\n' +
    'On Error GoTo Handle\n' +
    'Do While True\n' +
    'Loop\n' +
    'Exit Function\n' +
    'Handle:\n' +
    'Main = 1\n' +
    'End Function',
    'MacroLimitError',
    { pure: true },
  )
  await check(sub(
    'On Error Resume Next\n' +
    'Call Main()',
  ), 'MacroLimitError')


  const pure = { pure: true }, value = n => ({ messages: [], value: n })
  const fn = (...body) => 'Function Main() As Long\n' + body.join('\n') + '\nEnd Function'
  const loop = ['Dim i As Long', 'Dim n As Long', 'Dim q As Double', 'On Error GoTo Bad',
    'For i = 1 To 3', 'q = 1 / (i - 2)', 'n = n + 1', 'Next i']
  // Resume Next returns into the loop; Resume label leaves it.
  await check(fn(...loop, 'Main = n * 10 + i', 'Exit Function', 'Bad:', 'Resume Next'), value(34), pure)
  await check(fn(...loop, 'Done:', 'Main = n * 10 + i', 'Exit Function', 'Bad:', 'Resume Done'), value(12), pure)
  // The handler's own loop leaves the interrupted loop's bounds alone.
  await check(fn('Dim j As Long', ...loop, 'Main = n * 10 + i', 'Exit Function', 'Bad:', 'For j = 1 To 9', 'Next j', 'Resume Next'), value(34), pure)
  await check(fn('Dim d As Long', 'On Error GoTo Bad', 'Main = 10 / d', 'Exit Function', 'Bad:', 'd = 2', 'Resume'), value(5), pure)
  await check(fn('Dim q As Double', 'Dim z As Double', 'On Error Resume Next', 'q = z / z', 'Main = Err.Number'), value(6), pure)
  await check(fn('Dim q As Double', 'On Error Resume Next', 'q = 1 / 0', 'Main = Len(Err.Description)'), value(16), pure)
  await check(fn('Dim a() As Long', 'On Error Resume Next', 'Main = UBound(a)', 'Main = Err.Number'), value(9), pure)
  // An error in a running handler goes to the caller.
  await check(fn('On Error Resume Next', 'Main = Helper()', 'Main = Err.Number') +
    '\nPrivate Function Helper() As Long\nDim n As Long\nOn Error GoTo Bad\nn = 2147483647 + 1\nExit Function\nBad:\nn = 1 / 0\nEnd Function', value(11), pure)
  // Refusals and errors that no handler receives.
  await check(fn('On Error Resume Next', 'If 1 / 0 > 1 Then', 'Main = 1', 'End If'), 'MacroUnsupportedError (Resume target', pure)
  await check(fn('Resume Next'), 'MacroRuntimeError (Resume without error', pure)
  await check(fn('Dim q As Double', 'On Error Resume Next', 'q = 1 / 0', 'Main = Helper()', 'Main = Err.Number') +
    '\nPrivate Function Helper() As Long\nHelper = 1\nEnd Function', 'MacroUnsupportedError (Err after call', pure)
  await check(fn('On Error Resume Next', 'Main = Helper(40000)') +
    '\nPrivate Function Helper(ByVal n As Integer) As Long\nHelper = n\nEnd Function', 'MacroRuntimeError (overflow', pure)
  await check(fn('Dim a() As Long', 'Dim v As Variant', 'Dim q As Double', 'ReDim a(1 To 2)', 'On Error GoTo Bad',
    'For Each v In a', 'q = 1 / 0', 'Next v', 'Exit Function', 'Bad:', 'Erase a', 'Resume Next'), 'MacroUnsupportedError (change during For Each', pure)
  const within = handler => sub(['Dim q As Double', 'On Error GoTo Bad', 'With Range("A1")', 'q = 1 / 0', '.Value = 5', 'End With', 'Exit Sub', 'Bad:', ...handler, 'Resume Next'].join('\n'))
  await check(within(['Range("B1").Value = Err.Number']), { messages: [], value: null, changes: [[0, 0, 1, 11], [0, 0, 0, 5]] })
  await check(within(['With Range("B1")', '.Value = 1', 'End With']), 'MacroUnsupportedError (Resume into block')
  // Worksheet lookups and averages report 1004.
  const book = { workbook: [['Data', [[1, 1, 0, 3], [2, 1, 0, 4]]]] }
  for (const call of ['Match(9, Range("A1:A2"), 0)', 'AverageIf(Range("A1:A2"), 9, Range("A1:A2"))'])
    await check(sub('Dim q As Double\nOn Error Resume Next\nq = WorksheetFunction.' + call + '\nRange("C1").Value = Err.Number'),
      { messages: [], value: null, changes: [[0, 0, 2, 1004]] }, book)

  // A helper frame can be reused after an error crosses it. The next
  // call must start at its own entry, never at an abandoned continuation.
  await check(fn('On Error Resume Next', 'Main = Helper(0)', 'Main = Helper(2)') +
    '\nFunction Helper(ByVal d As Long) As Long\nHelper = Boom(d)\nEnd Function' +
    '\nFunction Boom(ByVal d As Long) As Long\nBoom = 10 / d\nEnd Function', value(5), pure)
  await check(fn('Dim a(1 To 2) As Long', 'Dim v As Variant', 'On Error GoTo Bad', 'For Each v In a',
    'Main = 1 / 0', 'Next v', 'Exit Function', 'Bad:', 'a(2) = 9', 'Resume Next'),
    'MacroUnsupportedError (change during For Each', pure)
  await check(fn('On Error Resume Next', 'If Failed() > 0 Then', 'Main = 1', 'End If') +
    '\nFunction Failed() As Long\nFailed = 1 / 0\nEnd Function', 'MacroUnsupportedError (Resume target', pure)
  // Recovery itself is charged, even when retrying a single statement.
  await check(fn('On Error GoTo Bad', 'Main = 1 / 0', 'Exit Function', 'Bad:', 'Resume'), 'MacroLimitError', pure)
  // Conversion overflow must leave the previous local or element intact.
  await check(fn('Dim n As Integer', 'Dim a(1 To 1) As Integer', 'n = 5', 'a(1) = 3', 'On Error Resume Next',
    'n = 32768', 'a(1) = 40000', 'Main = n + a(1) + Err.Number'), value(14), pure)
  // Even a late protected target in a bulk edit aborts the whole run.
  await check(sub('On Error Resume Next\nMsgBox "discard"\nRange("A1:B2").Value = 1\nMsgBox "not reached"'),
    'MacroProtectionError', { workbook: protectedBook })

  // Fresh recovery run after error and refusal rollbacks.
  await check(sub('Cells(1, 1).Value = 42\nMsgBox "recovered"'),
    { messages: ['recovered'], value: null, changes: [[0, 0, 0, 42]] })
}
