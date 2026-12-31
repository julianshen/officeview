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
  // Adding a Double keeps a Currency, so the second cell is formatted too.
  await check(sub(
    'Cells(1,1).Value = 2.35@\nCells(1,2).Value = Cells(1,1).Value + 0.5',
  ), { messages: [], value: null, changes: [[0, 0, 0, 2.35], [0, 0, 1, 2.85]], currency: ['A1', 'B1'] })
  // A product with a Double is a Double: all its decimals, and no format.
  await check(sub(
    'Cells(1,1).Value = 19.95@\nCells(1,2).Value = Cells(1,1).Value * 0.0825',
  ), { messages: [], value: null, changes: [[0, 0, 0, 19.95], [0, 0, 1, 1.645875]], currency: ['A1'] })
  // Currency with a Double, as Excel for Mac 16.118 returned each type and
  // value. TypeName is not supported, so a Double shows by keeping more than
  // four decimals or by leaving the cell General.
  const mixed = (expr, value, currency) => check(sub('Dim c As Currency\nDim d As Double\n' + expr),
    { messages: [], value: null, changes: [[0, 0, 0, value]], ...(currency ? { currency: ['A1'] } : {}) })
  const cell = 'Range("A1").Value2 = ', shown = 'Range("A1").Value = '
  for (const [c, d, expr, value, currency] of [
    [2.35, 0.5, 'c + d', 2.85, true], [2.35, 0.5, 'd + c', 2.85, true], [2.35, 0.5, 'c - d', 1.85, true],
    [2.35, 0.5, 'c * d', 1.175], [2.35, 0.5, 'c / d', 4.7], [2.35, 0.5, 'c / 2', 1.175],
    [2.35, 0.5, 'c / 3@', 0.7833333333333333], [100000, 0.00001, 'c * d', 1],
    [3, 0.33335, 'c * d', 1.0000499999999999], [19.95, 0.0825, 'c * d', 1.645875], [19.95, 0.0825, 'c * 0.0825', 1.645875],
    [2.35, 0.5, 'c * c', 5.5225, true], [2.35, 0.5, 'c * 2', 4.7, true],
    // The Double is rounded to four decimals before the sum, not after.
    [0.0001, 0.00005, 'c + d', 0.0002, true], [0.0001, 0.00015, 'c + d', 0.0002, true],
    [0.3, 0.00005, 'c + d', 0.3001, true], [0.3, 0.00035, 'c + d', 0.3003, true], [0.3, 0.12345, 'c + d', 0.4235, true],
    [0.1, 0.00015, 'c + d', 0.1001, true], [0.3, 0.00005, 'c - d', 0.2999, true], [0.3, 0.00025, 'c + d', 0.3003, true],
    [0.3, -0.00005, 'c + d', 0.2999, true],
  ]) {
    const set = 'c = ' + c + '\nd = ' + d + '\n'
    await mixed(set + cell + expr, value)
    // Through Value a Currency result is rounded to cents and formatted.
    if (!currency) await mixed(set + shown + expr, value)
    else await mixed(set + shown + 'CDbl(' + expr + ')', value)
  }
  for (const [c, d, expr, value] of [[19.95, 0.0825, 'v + d', 20.0325], [19.95, 0.0825, 'v * d', 1.645875], [2.35, 0.5, 'v + d', 2.85], [2.35, 0.5, 'v * d', 1.175]])
    await mixed('Dim v As Variant\nc = ' + c + '\nd = ' + d + '\nv = c\n' + cell + expr, value)
  await mixed('c = 2.35\nd = 0.5\n' + shown + '(c + d)', 2.85, true)
  await mixed('c = 2.35\n' + cell + '(c > 2.34999)', false)
  await mixed('c = 2.35\n' + cell + '(c = 2.35000001)', true)
  await mixed('c = 2.35\n' + cell + '(c = 2.35)', true)
  await check(sub('Dim c As Currency\nc = 1@\nRange("A1").Value = c / 0'), 'MacroRuntimeError (division by zero')

  for (const [body, reason] of [
    ['Dim c As Currency\nc = 1@ + "1"', 'Currency operand'],
    ['If 1@ = True Then\nMsgBox "no"\nEnd If', 'Currency operand'],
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
