// Synthetic checks for CInt, CLng and the implicit numeric conversions, for
// invocation inside scripts/test-macro-worker.mjs. A fraction rounds to the
// nearest whole number with ties to even, and the range is tested afterwards.
export async function conversionChecks(check, sub) {
  const overflow = 'MacroRuntimeError (overflow'
  const unsupported = 'MacroUnsupportedError'
  const precision = 'MacroUnsupportedError (numeric precision'
  const main = (expression, type = 'Long') => 'Function Main() As ' + type + '\nMain = ' + expression + '\nEnd Function'
  const value = async (source, expected) => check(source, { messages: [], value: expected }, { pure: true })
  const fails = async (source, error) => check(source, error, { pure: true })

  // CInt of a Double: ties go to the even neighbour on both sides of zero.
  for (const [argument, expected] of [
    ['0.5', 0], ['1.5', 2], ['2.5', 2], ['3.5', 4], ['-0.5', 0], ['-1.5', -2], ['-2.5', -2], ['-3.5', -4],
    ['2.4999', 2], ['2.5001', 3], ['-2.4999', -2], ['-2.5001', -3], ['0.0', 0], ['-0.4', 0],
    // The range applies to the rounded result.
    ['32767.4999', 32767], ['32766.5', 32766], ['-32768.5', -32768], ['-32768.4999', -32768],
  ]) await value(main('CInt(' + argument + ')'), expected)
  for (const argument of ['32767.5', '32768.0', '-32768.5001', '-32769.0', '100000.25'])
    await fails(main('CInt(' + argument + ')'), overflow)

  // CLng of a Double at the 32-bit bounds.
  for (const [argument, expected] of [
    ['0.5', 0], ['1.5', 2], ['-1.5', -2], ['-2.5', -2], ['70000.5', 70000], ['70001.5', 70002],
    ['2147483647.4', 2147483647], ['2147483646.5', 2147483646], ['-2147483648.5', -2147483648], ['-2147483648.0', -2147483648],
  ]) await value(main('CLng(' + argument + ')'), expected)
  for (const argument of ['2147483647.5', '2147483648.0', '-2147483648.6', '-2147483649.0', '9007199254740991.0'])
    await fails(main('CLng(' + argument + ')'), overflow)

  // A Currency amount rounds from its exact ten-thousandths.
  for (const [argument, expected] of [
    ['0.5@', 0], ['1.5@', 2], ['2.5@', 2], ['3.5@', 4], ['-0.5@', 0], ['-1.5@', -2], ['-2.5@', -2],
    ['2.4999@', 2], ['2.5001@', 3], ['-2.5001@', -3], ['0.0001@', 0], ['-0.0001@', 0],
    ['32767.4999@', 32767], ['32766.5@', 32766], ['-32768.5@', -32768],
  ]) await value(main('CInt(' + argument + ')'), expected)
  for (const argument of ['32767.5@', '32768@', '-32768.5001@', '922337203685477.5807@'])
    await fails(main('CInt(' + argument + ')'), overflow)
  for (const [argument, expected] of [
    ['2147483647.4999@', 2147483647], ['2147483646.5@', 2147483646], ['-2147483648.5@', -2147483648], ['70000.5@', 70000],
  ]) await value(main('CLng(' + argument + ')'), expected)
  for (const argument of ['2147483647.5@', '-2147483648.5001@', '922337203685477.5807@', '-922337203685477.5807@'])
    await fails(main('CLng(' + argument + ')'), overflow)

  // Whole numbers pass through unchanged or fail the range.
  for (const [expression, expected] of [
    ['CInt(32767)', 32767], ['CInt(-32767 - 1)', -32768], ['CInt(0)', 0], ['CLng(2147483647)', 2147483647],
    ['CLng(-2147483648)', -2147483648], ['CLng(CInt(2.5))', 2], ['CInt(CLng(3.5))', 4],
  ]) await value(main(expression), expected)
  for (const expression of ['CInt(32768)', 'CInt(-32769)', 'CInt(40000 * 2)'])
    await fails(main(expression), overflow)

  // Variables and expressions convert like literals.
  await value(
    'Function Main() As Long\nDim d As Double\nDim c As Currency\nDim n As Long\n' +
    'd = 2.5\nc = 3.5@\nn = 7\nMain = CInt(d) * 1000 + CInt(c) * 100 + CInt(n) * 10 + CLng(d + 1)\nEnd Function',
    2474,
  )

  // Text, Boolean and Date arguments are not converted.
  for (const call of ['CInt', 'CLng']) {
    for (const argument of ['"12"', '"2.5"', '""', 'True', 'False', '#1/2/2024#'])
      await fails(main(call + '(' + argument + ')'), unsupported)
  }

  // Assigning a Double or Currency to a Long, and returning one as a Long.
  for (const [expression, expected] of [
    ['2.5', 2], ['3.5', 4], ['-2.5', -2], ['-3.5', -4], ['2147483647.4', 2147483647], ['-2147483648.5', -2147483648],
    ['2.5@', 2], ['3.5@', 4], ['-0.5@', 0], ['2147483646.5@', 2147483646],
  ]) {
    await value(main(expression), expected)
    await value('Function Main() As Long\nDim n As Long\nn = ' + expression + '\nMain = n\nEnd Function', expected)
  }
  for (const expression of ['2147483647.5', '-2147483648.6', '2147483647.5@', '922337203685477.5807@']) {
    await fails(main(expression), overflow)
    await fails('Function Main() As Long\nDim n As Long\nn = ' + expression + '\nMain = n\nEnd Function', overflow)
  }

  // An Integer variable holds the same rounding within 16 bits.
  const integer = expression => 'Function Main() As Long\nDim i As Integer\ni = ' + expression + '\nMain = i\nEnd Function'
  for (const [expression, expected] of [
    ['2.5', 2], ['3.5', 4], ['-2.5', -2], ['32767.4999', 32767], ['-32768.5', -32768], ['2.5@', 2], ['32766.5@', 32766], ['32767', 32767],
  ]) await value(integer(expression), expected)
  for (const expression of ['32767.5', '32768', '-32768.5001', '32767.5@', '40000 * 2'])
    await fails(integer(expression), overflow)

  // Text, Boolean and Date values are not assigned to a whole-number variable.
  for (const type of ['Long', 'Integer']) {
    for (const expression of ['"12"', 'True', '#1/2/2024#'])
      await fails('Function Main() As Long\nDim n As ' + type + '\nn = ' + expression + '\nMain = 1\nEnd Function', unsupported)
  }

  // A Currency amount becomes a Double only when the Double holds every digit.
  const double = amount => 'Function Main() As Double\nDim c As Currency\nDim d As Double\nc = ' + amount + '\nd = c\nMain = d\nEnd Function'
  for (const [amount, expected] of [
    ['1.25@', 1.25], ['-0.0001@', -0.0001], ['0@', 0], ['19.95@', 19.95], ['562949953421312.5@', 562949953421312.5],
    ['-90071992547.4099@', -90071992547.4099],
  ]) {
    await value(double(amount), expected)
    await value(main(amount, 'Double'), expected)
  }
  for (const amount of ['922337203685477.5807@', '-922337203685477.5807@', '562949953421312.0001@']) {
    await fails(double(amount), precision)
    await fails(main(amount, 'Double'), precision)
  }

  // A failed conversion discards earlier writes and messages.
  await check(sub('Cells(1, 1).Value = 1\nMsgBox "discard"\nDim n As Long\nn = CInt(32767.5)'), overflow)
  await check(sub('Dim n As Long\nn = CInt(32767.4)\nIf n = 32767 Then\nMsgBox "kept"\nEnd If'), { messages: ['kept'], value: null })
}
