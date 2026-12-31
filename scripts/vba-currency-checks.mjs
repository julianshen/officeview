// Synthetic D2 Currency and VBA Round checks for invocation inside
// scripts/test-macro-worker.mjs.
export async function currencyChecks(check, sub) {
  // Exact decimal Currency arithmetic, default zero init, unary signs, Abs, and Long interop.
  await check(sub(
    'Dim z As Currency\n' +
    'If z = 0@ And 0.1@ + 0.2@ = +0.3@ And Abs(-12.3456@) = 12.3456@ And 10@ + 5 = 15@ And 20 - 2.5@ = 17.5@ And 3 * 19.95@ = 59.85@ And 19.95@ * 3 = 59.85@ Then\n' +
    'MsgBox "ok"\n' +
    'End If',
  ), { messages: ['ok'], value: null })

  // Exact signed int64 (scale 10000) precision beyond IEEE-754 Double at max and min bounds.
  await check(sub(
    'Dim a As Currency\nDim b As Currency\nDim m As Currency\n' +
    'a = 922337203685477.5807@\nb = 922337203685477.5806@\nm = -922337203685477.5807@ - 0.0001@\n' +
    'If (a - b) = 0.0001@ And m < -922337203685477.5807@ Then\nMsgBox "exact64"\nEnd If',
  ), { messages: ['exact64'], value: null })

  // Currency comparisons with Currency and Long (including signed values).
  await check(sub(
    'If -1.5@ < -1 And -2@ = -2 And 5 <= 5.0000@ And 0.0001@ <> 0 And 1 > 0.9999@ And -0.5@ >= -1 Then\n' +
    'MsgBox "cmp"\n' +
    'End If',
  ), { messages: ['cmp'], value: null })

  // Typed UDF returning Currency with CCur, ByVal Currency helper, Currency * Currency, and Round.
  await check(
    'Function Main(ByVal price As Double, ByVal qty As Long) As Currency\n' +
    'Dim subtotal As Currency\n' +
    'subtotal = CCur(price) * qty\n' +
    'Main = ApplyTax(subtotal)\n' +
    'End Function\n' +
    'Private Function ApplyTax(ByVal amount As Currency) As Currency\n' +
    'ApplyTax = Round(amount + amount * 0.08@, 2)\n' +
    'End Function',
    { messages: [], value: 64.64 },
    { pure: true, args: [19.95, 3] },
  )

  // Direct ByVal Currency UDF parameter widened from Long, with signed Abs and CCur identity.
  await check(
    'Function Main(ByVal amount As Currency) As Currency\n' +
    'Main = CCur(Abs(amount) * 1.05@) + CCur(0) + 0.0025@\n' +
    'End Function',
    { messages: [], value: 26.2525 },
    { pure: true, args: [-25] },
  )

  // Button workflow reading worksheet Double via CCur and writing typed Currency results to cells.
  await check(sub(
    'Dim unit As Currency\nDim subtotal As Currency\n' +
    'unit = CCur(Range("A1").Value)\n' +
    'subtotal = unit * 3\n' +
    'Cells(1, 2).Value = subtotal\n' +
    'Cells(1, 3).Value = Round(subtotal * 0.08@, 2)',
  ), { messages: [], value: null, changes: [[0, 0, 1, 59.85], [0, 0, 2, 4.79]], currency: ['B1', 'C1'] }, { workbook: [['Data', [[1, 1, 0, 19.95]]]] })

  // VBA Round(Currency[, Long 0..4]) ties-to-even (signed and unsigned across scales 0..4).
  for (const [expr, expected] of [
    ['Round(2.5@)', 2],
    ['Round(3.5@)', 4],
    ['Round(-2.5@)', -2],
    ['Round(-3.5@)', -4],
    ['Round(1.005@, 2)', 1],
    ['Round(1.015@, 2)', 1.02],
    ['Round(-1.35@, 1)', -1.4],
    ['Round(-0.0025@, 3)', -0.002],
    ['Round(1.2345@, 4)', 1.2345],
  ]) {
    await check('Function Main() As Currency\nMain = ' + expr + '\nEnd Function', { messages: [], value: expected }, { pure: true })
  }

  // A first match cannot mask a later, incompatible comparison.
  for (const selector of ['1@', '3@', '1.0']) {
    await check(sub('Select Case ' + selector + '\nCase 1, 2.5, 3@\nMsgBox "no"\nEnd Select'), 'MacroUnsupportedError (incompatible Case literals')
  }
  await check(sub('Select Case 1\nCase 1, 2.5, 3@\nMsgBox "yes"\nEnd Select'), { messages: ['yes'], value: null })

  await check(sub('Select Case 0@\nCase 1@ To 10.5\nEnd Select'), 'MacroUnsupportedError (incompatible Case literals')
  await check(sub('Cells(1,1).Value = 922337203685477.5807@'), 'MacroProtectionError (read-only cell',
    { workbook: [['Data', [[1, 1, 1, 7]]]] })
  await check(sub('Cells(1,1).Value = 1.' + '0'.repeat(65) + '@'), 'MacroLimitError (numeric literal')

  // Exact binary ties, product ties, and round-trippable large values.
  for (const [expr, expected] of [
    ['Round(2.5@, 3) + 1@', 3.5], ['CCur(0.03125)', 0.0312], ['CCur(-0.09375)', -0.0938],
    ['0.0001@ * 0.5@', 0], ['-0.0003@ * 0.5@', -0.0002],
    ['922337203685477.5@', 922337203685477.5],
    ['0000000000000000000000001.23@', 1.23],
  ]) {
    await check('Function Main() As Currency\nMain = ' + expr + '\nEnd Function', { messages: [], value: expected }, { pure: true })
  }
  await check(sub(
    'Dim c As Currency\nc = 1.23456\nSelect Case c\nCase -1@, 0\nMsgBox "no"\nCase 1 To 1.2346@\nMsgBox "exact"\nEnd Select',
  ), { messages: ['exact'], value: null })
  await check(sub(
    'Cells(1,1).Value = 2.35@\nCells(1,2).Value = Cells(1,1).Value2 + 0.5',
  ), { messages: [], value: null, changes: [[0, 0, 0, 2.35], [0, 0, 1, 2.85]], currency: ['A1'] })
  // The cell took the currency format, so Value now reads it as Currency.
  await check(sub(
    'Cells(1,1).Value = 2.35@\nCells(1,2).Value = Cells(1,1).Value + 0.5@',
  ), { messages: [], value: null, changes: [[0, 0, 0, 2.35], [0, 0, 1, 2.85]], currency: ['A1', 'B1'] })
  await check(sub(
    'Cells(1,1).Value = 2.35@\nCells(1,2).Value = Cells(1,1).Value + 0.5',
  ), 'MacroUnsupportedError (Currency operand')

  for (const [body, reason] of [
    ['Dim c As Currency\nc = 10@ / 2', 'Currency operator'],
    ['Dim c As Currency\nc = 10@ / 2@', 'Currency operator'],
    ['Dim c As Currency\nc = 1.5@ + 0.5', 'Currency operand'],
    ['Dim c As Currency\nc = 0.5 - 1.5@', 'Currency operand'],
    ['Dim c As Currency\nc = 1.5@ * 2.0', 'Currency operand'],
    ['Dim c As Currency\nc = 1@ + "1"', 'Currency operand'],
    ['If 1@ = True Then\nMsgBox "no"\nEnd If', 'Currency operand'],
    ['If 1@ = 1.0 Then\nMsgBox "no"\nEnd If', 'Currency operand'],
    ['Dim c As Currency\nc = CCur("12.34")', 'Currency operand'],
    ['Dim c As Currency\nc = Round(1.5, 0)', 'Round arguments'],
    ['Dim c As Currency\nc = Round(1.5@, 1.0)', 'Round arguments'],
    ['Dim c As Currency\nc = Round(1.5@, 5)', 'Round places'],
    ['Dim c As Currency\nc = Round(1.5@, 2, 3)', 'built-in signature'],
    ['Dim c As Currency\nc = CCur(1, 2)', 'built-in signature'],
    ['Dim c As String\nc = 1@', 'implicit conversion'],
    ['Cells(1,1).Value = 1@\nCells(1,2).Value = 922337203685477.5807@', 'numeric precision'],
  ]) {
    await check(sub(body), 'MacroUnsupportedError (' + reason)
  }
  await check('Function Main() As Currency\nMain = 922337203685477.5807@\nEnd Function',
    'MacroUnsupportedError (numeric precision', { pure: true })
  await check(sub('Dim c As Currency\nc = Round(1@, -1)'), 'MacroRuntimeError (Round places')
  await check(sub('Dim c As Currency\nDim i As Long\nFor i = 1 To 50000\nc = Round(c + 0.01@, 2)\nNext i'),
    'MacroLimitError (work budget')

  // Signed int64 Currency overflows must fail with MacroRuntimeError and discard prior effects.
  await check(sub(
    'Cells(1, 1).Value = 1@\nMsgBox "discard"\nDim c As Currency\nc = 922337203685477.5807@ + 0.0001@',
  ), 'MacroRuntimeError (overflow')
  for (const body of [
    'Dim c As Currency\nc = 922337203685477.5808@',
    'Select Case 1\nCase 1\nMsgBox "discard"\nCase 99999999999999999999@\nEnd Select',
    'Dim c As Currency\nc = (-922337203685477.5807@ - 0.0001@) - 0.0001@',
    'Dim c As Currency\nc = 500000000000000@ * 2',
    'Dim c As Currency\nc = 1000000000000@ * 1000000@',
    'Dim c As Currency\nc = -922337203685477.5807@ - 0.0001@\nc = -c',
    'Dim c As Currency\nc = -922337203685477.5807@ - 0.0001@\nc = Abs(c)',
    'Dim c As Currency\nc = CCur(1000000000000000.0)',
    'Dim c As Currency\nc = Round(922337203685477.5807@, 0)',
  ]) {
    await check(sub(body), 'MacroRuntimeError (overflow')
  }
}
