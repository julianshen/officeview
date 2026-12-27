// WorksheetFunction.Round, RoundUp and RoundDown in a Sub.
export async function roundingSubChecks(check) {
  const cells = (...rows) => rows.flatMap((values, row) => values.map((value, col) => [row + 1, col + 1, 0, value]))
  const book = (...rows) => ({ workbook: [['Data', cells(...rows)]] })
  const grid = book([10, 1], [11, 2], [4000000000.6, 1e308])
  const run = (body, expected, options = grid) => check('Sub Main()\n' + body + '\nEnd Sub', expected, options)
  const edit = (...changes) => ({ messages: [], value: null, changes })
  const found = value => edit([0, 0, 5, value])
  const dest = 'Range("F1").Value2 = '
  const call = (text, root = 'WorksheetFunction') => dest + root + '.' + text
  const digitsErr = 'MacroUnsupportedError (rounding digits'
  const numErr = 'MacroUnsupportedError (expected number'
  const member = 'MacroUnsupportedError (member'
  const overflow = 'MacroRuntimeError (overflow'

  // Both WorksheetFunction and Application.WorksheetFunction roots for all three forms.
  for (const root of ['WorksheetFunction', 'Application.WorksheetFunction']) {
    await run(call('Round(2.5, 0)', root), found(3))
    await run(call('Round(-2.5, 0)', root), found(-3))
    await run(call('RoundUp(2.1, 0)', root), found(3))
    await run(call('RoundUp(-2.1, 0)', root), found(-3))
    await run(call('RoundDown(2.9, 0)', root), found(2))
    await run(call('RoundDown(-2.9, 0)', root), found(-2))
  }

  // Excel Round: half away from zero via shortest decimals (including binary-float traps and signed prices).
  for (const [value, digits, expected] of [
    ['0.5', '0', 1], ['-0.5', '0', -1], ['2.5', '0', 3], ['-2.5', '0', -3], ['3.5', '0', 4], ['-3.5', '0', -4],
    ['2.49', '0', 2], ['-2.49', '0', -2], ['-0.4', '0', 0], ['0', '2', 0], ['0', '-2', 0],
    ['1.25', '1', 1.3], ['-1.25', '1', -1.3], ['1.35', '1', 1.4], ['-1.35', '1', -1.4],
    ['1.005', '2', 1.01], ['-1.005', '2', -1.01], ['2.675', '2', 2.68], ['-2.675', '2', -2.68],
    ['0.145', '2', 0.15], ['-0.145', '2', -0.15], ['35.855', '2', 35.86], ['-35.855', '2', -35.86],
    ['15', '-1', 20], ['-15', '-1', -20], ['25', '-1', 30], ['-25', '-1', -30],
    ['14.99', '-1', 10], ['-14.99', '-1', -10], ['50', '-2', 100], ['-50', '-2', -100], ['150', '-2', 200],
  ]) await run(call(`Round(${value}, ${digits})`), found(expected))

  // Excel RoundUp: away from zero (exact multiples stay unchanged).
  for (const [value, digits, expected] of [
    ['2.0', '0', 2], ['-2.0', '0', -2], ['2.0001', '0', 3], ['-2.0001', '0', -3],
    ['1.001', '2', 1.01], ['-1.001', '2', -1.01], ['1.01', '2', 1.01], ['-1.01', '2', -1.01],
    ['0.0001', '2', 0.01], ['-0.0001', '2', -0.01], ['0', '2', 0], ['0', '-15', 0],
    ['10', '-1', 10], ['-10', '-1', -10], ['10.01', '-1', 20], ['-10.01', '-1', -20],
    ['100', '-2', 100], ['-100', '-2', -100], ['101', '-2', 200], ['-101', '-2', -200],
  ]) await run(call(`RoundUp(${value}, ${digits})`), found(expected))

  // The shared worksheet implementation also receives computed Doubles.
  await run(call('Round(4.35 * 100, -1)'), found(440))
  await run(call('Round(-4.35 * 100, -1)'), found(-440))
  await run(call('RoundUp(0.1 + 0.2, 1)'), found(0.3))
  await run(call('RoundDown(4.35 * 100, 0)'), found(435))
  await run(call('RoundUp(-0.1 - 0.2, 1)'), found(-0.3))
  await run(call('RoundDown(-4.35 * 100, 0)'), found(-435))
  await run(dest + '(0.1 + 0.2) - 0.3', found(5.551115123125783e-17))

  // Excel RoundDown: toward zero.
  for (const [value, digits, expected] of [
    ['2.999', '0', 2], ['-2.999', '0', -2], ['2.5', '0', 2], ['-2.5', '0', -2],
    ['0.99', '0', 0], ['-0.99', '0', 0], ['0', '2', 0],
    ['1.999', '2', 1.99], ['-1.999', '2', -1.99], ['19.99', '-1', 10], ['-19.99', '-1', -10],
    ['199', '-2', 100], ['-199', '-2', -100],
  ]) await run(call(`RoundDown(${value}, ${digits})`), found(expected))

  // Ties contrast: VBA Round(Currency) remains ties-to-even while WorksheetFunction.Round is half away from zero.
  await run([
    'Range("C1").Value2 = Round(2.5@, 0)',
    'Range("D1").Value2 = WorksheetFunction.Round(2.5@, 0)',
    'Range("C2").Value2 = Round(-2.5@, 0)',
    'Range("D2").Value2 = WorksheetFunction.Round(-2.5@, 0)',
    'Range("C3").Value2 = Round(1.25@, 1)',
    'Range("D3").Value2 = WorksheetFunction.Round(1.25@, 1)',
    'Range("C4").Value2 = Round(-1.25@, 1)',
    'Range("D4").Value2 = WorksheetFunction.Round(-1.25@, 1)',
  ].join('\n'), edit(
    [0, 0, 2, 2], [0, 0, 3, 3],
    [0, 1, 2, -2], [0, 1, 3, -3],
    [0, 2, 2, 1.2], [0, 2, 3, 1.3],
    [0, 3, 2, -1.2], [0, 3, 3, -1.3],
  ))

  // Precision-safe Currency inputs succeed for all three; precision-unsafe Currency fails numeric precision.
  for (const [text, expected] of [
    ['Round(19.995@, 2)', 20], ['Round(-19.995@, 2)', -20],
    ['RoundUp(19.9901@, 2)', 20], ['RoundUp(-19.9901@, 2)', -20],
    ['RoundDown(19.9999@, 2)', 19.99], ['RoundDown(-19.9999@, 2)', -19.99],
  ]) await run(call(text), found(expected))
  await run(call('Round(90000000000000.0001@, 2)'), 'MacroUnsupportedError (numeric precision')

  // Boundary digits -15..15, integral Double digits, and Double result (including values beyond 32-bit Long).
  await run(call('Round(500000000000000, -15)'), found(1e15))
  await run(call('Round(-500000000000000, -15)'), found(-1e15))
  await run(call('Round(499999999999999, -15)'), found(0))
  await run(call('RoundUp(1, -15)'), found(1e15))
  await run(call('RoundUp(-1, -15)'), found(-1e15))
  await run(call('RoundDown(999999999999999, -15)'), found(0))
  await run(call('RoundDown(-999999999999999, -15)'), found(0))
  await run(call('RoundUp(0.0000000000000001, 15)'), found(1e-15))
  await run(call('RoundDown(0.0000000000000001, 15)'), found(0))
  await run(call('Round(0.0000000000000005, 15)'), found(1e-15))
  await run(call('Round(1.005, 4 / 2)'), found(1.01))
  await run(call('Round(150, -4 / 2)'), found(200))
  await run('Dim d As Double\nd = 2\n' + call('Round(2.675, d)'), found(2.68))
  await run('Dim d As Double\nd = WorksheetFunction.Round(2.5, 0) + WorksheetFunction.RoundUp(2.1, 0) + WorksheetFunction.RoundDown(2.9, 0)\n' + dest + 'd', found(8))
  await run('Dim r As Long\nr = WorksheetFunction.Round(2.5, 0)', 'MacroUnsupportedError (implicit conversion')
  await run(call('Round(Range("A3").Value, 0)'), found(4000000001))
  await run(call('RoundDown(Range("A3").Value, 0)'), found(4000000000))

  // Helpers, computed expressions, nested calls and composition with SumProduct/Sum.
  await check('Sub Main()\n' + call('Round(Price(), Places())') + '\nEnd Sub\n' +
    'Function Price() As Currency\nRange("C1").Value = 99\nPrice = 12.345@\nEnd Function\n' +
    'Function Places() As Long\nPlaces = 2\nEnd Function', edit([0, 0, 2, 99], [0, 0, 5, 12.35]), grid)
  await run(call('Round(WorksheetFunction.RoundUp(1.001, 2) + WorksheetFunction.RoundDown(2.999, 2), 1)'), found(4))
  await run(call('Round(WorksheetFunction.SumProduct(Range("A1:A2"), Range("B1:B2")) / WorksheetFunction.Sum(Range("B1:B2")), 2)'), found(10.67))
  await run(call('RoundDown(WorksheetFunction.SumProduct(Range("A1:A2"), Range("B1:B2")) / WorksheetFunction.Sum(Range("B1:B2")), 2)'), found(10.66))

  // Non-integral or out-of-range numeric digits fail with rounding digits.
  for (const fn of ['Round', 'RoundUp', 'RoundDown']) {
    for (const badDigits of ['1.5', '-0.5', '3 / 2', '16', '-16', '100', '-100'])
      await run(call(`${fn}(1.25, ${badDigits})`), digitsErr)
  }

  // Bad value or digits types (including Currency/Boolean/Date/String/Empty digits) fail with expected number.
  for (const fn of ['Round', 'RoundUp', 'RoundDown']) {
    for (const badVal of ['"1.5"', 'True', 'DateSerial(2024, 1, 1)', 'Range("E1").Value'])
      await run(call(`${fn}(${badVal}, 2)`), numErr)
    for (const badDig of ['"2"', 'True', 'DateSerial(2024, 1, 1)', 'CCur(2)', '2@', 'Range("E1").Value'])
      await run(call(`${fn}(1.25, ${badDig})`), numErr)
  }
  await run('Dim v As Variant\n' + call('Round(v, 2)'), numErr)
  await run('Dim v As Variant\n' + call('Round(1.25, v)'), numErr)

  // Overflow and staged effects rollback (writes and MsgBox discarded on runtime or unsupported error).
  await run(call('Round(Range("B3").Value * 2, 2)'), overflow)
  await run('Dim c As Currency\nc = WorksheetFunction.RoundUp(1000000000000000, 0)', overflow)
  await run('Range("E1").Value = 1\nMsgBox "discard"\n' + call('Round(Range("B3").Value * 2, 2)'), overflow)
  await run('Range("E1").Value = 1\nMsgBox "discard"\n' + call('Round(1.25, 16)'), digitsErr)
  await run('Range("E1").Value = 1\nMsgBox "discard"\n' + call('Round(1.25, 1.5)'), digitsErr)
  await run('Range("E1").Value = 1\nMsgBox "discard"\n' + call('Round(1.25, "2")'), numErr)

  // Wrong arity, range operands, wrong roots (including dead branches) and pure-UDF refusal.
  for (const fn of ['Round', 'RoundUp', 'RoundDown']) {
    for (const text of [
      `${fn}()`, `${fn}(1.5)`, `${fn}(1.5, 2, 0)`,
      `${fn}(Range("A1:A2"), 0)`, `${fn}(1.5, Range("A1:A2"))`,
    ]) await run('If False Then\n' + call(text) + '\nEnd If', member)
    await run('If False Then\n' + call(`${fn}(1.5, 0)`, 'Application') + '\nEnd If', member)
    await run('If False Then\n' + call(`${fn}(1.5, 0)`, 'Other.WorksheetFunction') + '\nEnd If', member)
    await check(`Function Main() As Double\nMain = WorksheetFunction.${fn}(1.5, 0)\nEnd Function`,
      'MacroUnsupportedError (unbound member', { pure: true })
  }
}
