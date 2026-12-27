// Synthetic checks for As Integer declarations and whole-number conversions,
// for invocation inside scripts/test-macro-worker.mjs.
export async function integerTypeChecks(check, sub) {
  const overflow = 'MacroRuntimeError (overflow'
  const strict = 'MacroUnsupportedError (implicit conversion'
  const pure = { pure: true }
  const fn = (body, type = 'Integer', params = '') => 'Function Main(' + params + ') As ' + type + '\n' + body + '\nEnd Function'
  const value = expected => ({ messages: [], value: expected })

  // Locals start at zero and accept both bounds.
  await check(fn('Dim n As Integer\nMain = n'), value(0), pure)
  for (const [body, expected] of [
    ['Dim n As Integer\nn = 32767\nMain = n', 32767], ['Dim n As Integer\nn = -32768\nMain = n', -32768],
    ['Dim n As Integer\nn = 7\nMain = -n + 2 * n', 7], ['Dim n As Integer\nn = -32767\nMain = n - 1', -32768],
    ['Dim n As Integer\nn = 7\nMain = Abs(-n)', 7],
  ]) await check(fn(body), value(expected), pure)

  // Two Integers never leave the 16-bit range, whatever receives the result.
  const declared = 'Dim n As Integer\nDim m As Integer\nn = 300\nm = 200\n'
  for (const type of ['Integer', 'Long', 'Double', 'Currency', 'Variant']) {
    await check(fn(declared + 'Main = n * m', type), overflow, pure)
    await check(fn(declared + 'Main = n * 100 + m', type), value(30200), pure)
  }
  for (const expression of [
    'n * 200', '200 * n', '(n) * (m)', '-(n * m)', 'n * m * 1.0', 'n * m + 40000', '32767 + n', '-32767 - n',
    'Abs(n) * 200', 'Int(n) * 200', 'Fix(n) * 200', 'Abs(CInt(-32768))',
    'Same(n) * 200', 'CInt(300) * m', 'a(1) * m', 'a(1) * 200',
  ]) {
    await check(fn(declared + 'Dim a(1 To 1) As Integer\na(1) = 300\nMain = ' + expression, 'Double') +
      '\nPrivate Function Same(ByVal x As Integer) As Integer\nSame = x\nEnd Function', overflow, pure)
  }
  await check(fn('Dim n As Integer\nn = -32768\nMain = -n', 'Long'), overflow, pure)

  // A Long, Double, Currency or Variant operand widens the operation.
  for (const [expression, expected] of [
    ['n * wide', 60000], ['n * 40000', 12000000], ['1.0 * n * m', 60000], ['n * 200.0', 60000], ['n * 200@', 60000],
    ['1@ * n * m', 60000], ['n * CLng(m)', 60000], ['n * v', 60000], ['v * 200', 40000], ['v * v * 2', 80000],
    ['n / m', 1.5], ['Wider(n) * m', 60000], ['Abs(CLng(n)) * m', 60000], ['Boxed(n) * m', 60000],
  ]) {
    await check(fn(declared + 'Dim wide As Long\nDim v As Variant\nwide = 200\nv = m\nMain = ' + expression, 'Double') +
      '\nPrivate Function Wider(ByVal x As Integer) As Long\nWider = x\nEnd Function' +
      '\nPrivate Function Boxed(ByVal x As Integer) As Variant\nBoxed = x\nEnd Function', value(expected), pure)
  }
  await check(fn(declared + 'Dim v As Variant\nv = n\nv = v * m\nMain = v', 'Long'), value(60000), pure)

  // Numeric assignment rounds to a whole number with ties to even, then
  // checks the range of the destination.
  for (const [source, expected] of [
    ['0.5', 0], ['1.5', 2], ['2.5', 2], ['-0.5', 0], ['-1.5', -2], ['-2.5', -2], ['2.4999', 2], ['2.5001', 3],
    ['0.5@', 0], ['1.5@', 2], ['2.5@', 2], ['-2.5@', -2], ['2.5001@', 3], ['-1.4999@', -1], ['7 / 2', 4],
    ['32767.4', 32767], ['-32768.5', -32768], ['32767.4999@', 32767], ['-32768.5@', -32768],
  ]) {
    await check(fn('Main = ' + source), value(expected), pure)
    await check(fn('Main = ' + source, 'Long'), value(expected), pure)
    await check(fn('Main = CInt(' + source + ')', 'Double'), value(expected), pure)
    await check(fn('Main = CLng(' + source + ')', 'Double'), value(expected), pure)
  }
  for (const source of ['32768', '-32769', '32767.5', '-32768.51', '32767.5@', '-32768.5001@', '4000000000', '40000 * 1']) {
    await check(fn('Main = ' + source), overflow, pure)
    await check(fn('Main = CInt(' + source + ')', 'Double'), overflow, pure)
  }
  for (const [source, expected] of [
    ['32767.5', 32768], ['2147483647.5 - 0.5', 2147483647], ['-2147483648.5', -2147483648], ['2147483647.4999@', 2147483647],
  ]) {
    await check(fn('Main = ' + source, 'Long'), value(expected), pure)
    await check(fn('Main = CLng(' + source + ')', 'Double'), value(expected), pure)
  }
  for (const source of ['2147483647.5', '-2147483649.0', '2147483647.5@', '922337203685477.5807@']) {
    await check(fn('Main = ' + source, 'Long'), overflow, pure)
    await check(fn('Main = CLng(' + source + ')', 'Double'), overflow, pure)
  }
  await check(fn('Main = CInt(300) + CLng(40000)', 'Long'), value(40300), pure)

  // Currency widens to Double only when no digit is lost.
  await check(fn('Main = 19.95@', 'Double'), value(19.95), pure)
  await check(fn('Dim d As Double\nd = -0.0001@\nMain = d', 'Double'), value(-0.0001), pure)
  await check(fn('Main = 922337203685477.5807@', 'Double'), 'MacroUnsupportedError (numeric precision', pure)

  // Text, Boolean, Date and Empty stay strict in both directions.
  for (const source of ['"1"', 'True', '#1/31/2024#', 'Empty']) {
    for (const type of ['Integer', 'Long']) await check(fn('Main = ' + source, type), strict, pure)
    for (const name of ['CInt', 'CLng'])
      await check(fn('Main = ' + name + '(' + source + ')', 'Long'), 'MacroUnsupportedError (' + name + ' argument', pure)
  }
  for (const type of ['String', 'Boolean', 'Date'])
    await check(fn('Dim n As Integer\nn = 1\nMain = n', type), strict, pure)
  for (const name of ['CInt', 'CLng'])
    await check(fn('Main = ' + name + '(1, 2)', 'Long'), 'MacroUnsupportedError (built-in signature', pure)

  // Worksheet arguments, defaults and ByVal helpers convert on entry.
  const arg = 'ByVal n As Integer'
  for (const [input, expected] of [[7, 7], [2.5, 2], [3.5, 4], [-32768, -32768]])
    await check(fn('Main = n', 'Integer', arg), value(expected), { pure: true, args: [input] })
  for (const input of [32768, 32767.5]) await check(fn('Main = n', 'Integer', arg), overflow, { pure: true, args: [input] })
  for (const input of ['7', true]) await check(fn('Main = n', 'Integer', arg), strict, { pure: true, args: [input] })
  const optional = n => fn('Main = n', 'Integer', 'Optional ByVal n As Integer = ' + n)
  for (const n of [5, -32768, 32767]) await check(optional(n), value(n), pure)
  await check(optional(5), value(9), { pure: true, args: [9] })
  for (const n of [32768, -32769]) await check(optional(n), overflow, { pure: true, args: [1] })
  for (const n of ['1.5', '1@', '"1"', 'True'])
    await check(optional(n), 'MacroUnsupportedError (Optional default type', { pure: true, args: [1] })
  const half = '\nPrivate Function Half(ByVal x As Integer) As Integer\nHalf = x / 2\nEnd Function'
  await check(fn('Main = Half(7.0) + Half(5@)') + half, value(6), pure)
  await check(fn('Main = Half(40000)') + half, overflow, pure)

  // ByRef needs the exact declared type, and writes keep its range.
  const bump = '\nPrivate Sub Bump(ByRef n As Integer, ByVal by As Integer)\nn = n + by\nEnd Sub'
  await check(sub('Dim n As Integer\nn = 5\nCall Bump(n, 2)\nCells(1, 1).Value = n') + bump,
    { messages: [], value: null, changes: [[0, 0, 0, 7]] })
  await check(sub('Dim n As Integer\nn = 32767\nCall Bump(n, 1)') + bump, overflow)
  for (const type of ['Long', 'Double', 'Currency', 'Variant'])
    await check(sub('Dim x As ' + type + '\nx = 1\nCall Bump(x, 1)') + bump, 'MacroUnsupportedError (ByRef type')
  for (const type of ['Long', 'Double', 'Currency', 'Variant'])
    await check(sub('Dim n As Integer\nCall Take(n)') + '\nPrivate Sub Take(ByRef x As ' + type + ')\nEnd Sub',
      'MacroUnsupportedError (ByRef type')

  // Fixed and dynamic arrays, Erase, and an Integer subscript.
  await check(sub(
    'Dim a(1 To 2) As Integer\nDim b() As Integer\nDim i As Integer\nDim v As Variant\nDim total As Integer\n' +
    'a(1) = 2.5\na(2) = 3.5@\ni = 2\nReDim b(1 To i)\nb(i) = a(1) + a(i)\nReDim Preserve b(1 To 3)\n' +
    'For Each v In b\ntotal = total + v\nNext v\nErase a\n' +
    'Cells(1, 1).Value = total\nCells(1, 2).Value = a(1)\nCells(i, i).Value = b(i)',
  ), { messages: [], value: null, changes: [[0, 0, 0, 6], [0, 0, 1, 0], [0, 1, 1, 6]] })
  await check(sub('Dim a(1 To 1) As Integer\na(1) = 32768'), overflow)
  await check(sub('Dim a(1 To 1) As Integer\na(1) = True'), strict)

  // An Integer counter keeps its range through the last step.
  await check(sub('Dim i As Integer\nDim n As Long\nFor i = 3 To 1 Step -1\nn = n + i\nNext i\nCells(1, 1).Value = n\nCells(1, 2).Value = i'),
    { messages: [], value: null, changes: [[0, 0, 0, 6], [0, 0, 1, 0]] })
  await check(sub('Dim i As Integer\nFor i = 32766 To 32767\nNext i'), overflow)
  await check(sub('Dim i As Integer\nFor i = 1 To 40000\nNext i'), overflow)
  await check(sub('Dim i As Integer\nFor i = 32766 To 32767\nIf i = 32767 Then\nExit For\nEnd If\nNext i\nMsgBox "ok"'),
    { messages: ['ok'], value: null })
  for (const type of ['Integer', 'Long']) for (const bounds of ['1 To 2.5', '1.0 To 2', '1 To 2@', '1 To 2 Step 1.0'])
    await check(sub('Dim i As ' + type + '\nFor i = ' + bounds + '\nNext i'), strict)

  // Comparisons, Select Case, cells and dates accept an Integer as a number.
  await check(sub(
    'Dim n As Integer\nn = Range("A1").Value\nIf n = 2 And n < 2.5 And n = 2@ Then\nMsgBox "equal"\nEnd If\n' +
    'Select Case n\nCase 1@ To 3@\nMsgBox "case"\nEnd Select\n' +
    'If DateSerial(2024, n, 1) + n = #2/3/2024# Then\nMsgBox "date"\nEnd If\nCells(n, 1).Value = n',
  ), { messages: ['equal', 'case', 'date'], value: null, changes: [[0, 1, 0, 2]] }, { workbook: [['Data', [[1, 1, 0, 2.5]]]] })

  // A failure discards earlier effects, and dead branches stay silent.
  await check(sub('Dim n As Integer\nn = 300\nCells(1, 1).Value = 1\nMsgBox "discard"\nn = n * 200'), overflow)
  await check(sub('Dim n As Integer\nn = 300\nIf False Then\nn = n * 200\nEnd If\nMsgBox "ok"'), { messages: ['ok'], value: null })
}
