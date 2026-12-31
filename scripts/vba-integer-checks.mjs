// Synthetic checks for the 16-bit range of literal-only arithmetic, for
// invocation inside scripts/test-macro-worker.mjs. Unsuffixed literals up to
// 32767 are Integers in VBA, and + - * of two Integers is an Integer.
export async function integerChecks(check, sub) {
  const overflow = 'MacroRuntimeError (overflow'
  const main = (expression, type = 'Long') => 'Function Main() As ' + type + '\nMain = ' + expression + '\nEnd Function'

  // The type of the destination does not widen the operands.
  await check(sub('Dim x As Long\nx = 2000 * 365'), overflow)
  for (const type of ['Long', 'Double', 'Currency', 'Variant']) {
    await check(main('300 * 200', type), overflow, { pure: true })
    await check(main('300 * 100', type), { messages: [], value: 30000 }, { pure: true })
  }

  // Both bounds, unary signs, and nested groups.
  for (const [expression, value] of [
    ['32767', 32767], ['32766 + 1', 32767], ['-32767 - 1', -32768], ['-(32767)', -32767],
    ['+(-32767 - 1)', -32768], ['((200)) * ((-(100)))', -20000], ['(1 + 2) * (3 - -4)', 21],
    ['181 * 181', 32761], ['0 * 32767', 0],
  ]) await check(main(expression), { messages: [], value }, { pure: true })
  for (const expression of [
    '32767 + 1', '-32767 - 2', '-(-32767 - 1)', '((300)) * (+(200))', '-300 * 200', '(100 + 100) * (100 + 100)',
    '182 * 181', '32767 * 32767', '00300 * 0200',
    // An intermediate result overflows before a later operand can bring it back or widen it.
    '300 * 200 - 60000', '300 * 200 / 2', '32767 + 1 - 1', '40000 + 300 * 200',
  ]) await check(main(expression, 'Double'), overflow, { pure: true })

  // A Long or Double literal widens every enclosing operation. A small
  // result does not become an Integer again.
  for (const [expression, value] of [
    ['32768', 32768], ['-32768', -32768], ['-32768 - 1', -32769], ['32768 + 1', 32769], ['32767 * 1 + 40000', 72767],
    ['40000 * 2', 80000], ['(40000 - 39999) * 300 * 200', 60000], ['(32768 - 32767) * 32767 + 1', 32768],
    ['300.0 * 200', 60000], ['200 * 300.0', 60000], ['32767 + 1.0', 32768], ['(32767 / 1) * 2', 65534],
  ]) await check(main(expression, 'Double'), { messages: [], value }, { pure: true })
  await check(main('40000 * 60000'), overflow, { pure: true })

  // Variables, grouped or not, calls and Currency keep their own types.
  await check(sub(
    'Dim n As Long\nDim d As Double\nDim c As Currency\nDim v As Variant\nDim a(1 To 1) As Long\n' +
    'n = 300\nd = 300\nc = 300\nv = 300\na(1) = 300\n' +
    'Cells(1, 1).Value = n * 200\nCells(1, 2).Value = (n) * 200\nCells(1, 3).Value = 200 * (d)\n' +
    'Cells(1, 4).Value = c * 200\nCells(1, 5).Value = (v) * 200\nCells(1, 6).Value = a(1) * 200\n' +
    'Cells(1, 7).Value = Same(300) * 200\nCells(1, 8).Value = 300@ * 200\nCells(1, 9).Value = -(n) * 200\n' +
    'Cells(1, 10).Value = (300 + n) * 200',
  ) + '\nPrivate Function Same(ByVal n As Long) As Long\nSame = n\nEnd Function',
  { messages: [], value: null, changes: [
    [0, 0, 0, 60000], [0, 0, 1, 60000], [0, 0, 2, 60000], [0, 0, 3, 60000], [0, 0, 4, 60000],
    [0, 0, 5, 60000], [0, 0, 6, 60000], [0, 0, 7, 60000], [0, 0, 8, -60000], [0, 0, 9, 120000],
  ], currency: ['D1', 'H1'] })
  await check(sub('Cells(1, 1).Value = 7\nCells(1, 2).Value = (Range("A1").Value) * 200 * 300'),
    { messages: [], value: null, changes: [[0, 0, 0, 7], [0, 0, 1, 420000]] })
  await check(sub('Dim n As Long\nn = 1\nn = n + 300 * 200'), overflow)

  // Arguments, conditions, loop bounds and subscripts evaluate the same way.
  for (const body of [
    'Dim c As Currency\nc = CCur(300 * 200)',
    'If 300 * 200 > 1 Then\nMsgBox "no"\nEnd If',
    'Dim i As Long\nFor i = 1 To 300 * 200\nExit For\nNext i',
    'Dim a() As Long\nReDim a(300 * 200 To 60001)',
    'Select Case 300 * 200\nCase 60000\nMsgBox "no"\nEnd Select',
    'Cells(300 * 200, 1).Value = 1',
    'Call Take(300 * 200)',
  ]) await check(sub(body) + '\nPrivate Sub Take(ByVal n As Long)\nEnd Sub', overflow)

  // Only a reached expression fails, and a failure discards earlier effects.
  await check(sub(
    'Dim n As Long\nIf False Then\nn = 300 * 200\nElseIf True Then\nMsgBox "ok"\nElse\nn = 300 * 200\nEnd If\n' +
    'Do While False\nn = 300 * 200\nLoop\nSelect Case 1\nCase 2\nn = 300 * 200\nCase 1\nMsgBox "case"\nEnd Select\n' +
    'Exit Sub\nn = 300 * 200',
  ), { messages: ['ok', 'case'], value: null })
  await check(sub('Cells(1, 1).Value = 1\nMsgBox "discard"\nDim n As Long\nn = 300 * 200'), overflow)
  await check(sub('Dim n As Long\nn = 300\nn = n * 200\nIf n = 60000 Then\nMsgBox "recovered"\nEnd If'),
    { messages: ['recovered'], value: null })
}
