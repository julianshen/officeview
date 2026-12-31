// Independent wire fixtures. Every plan runs in a fresh isolated worker.
export async function chainChecks(check) {
  const num = n => [0, n], ref = n => [1, n], call = (name = 'Fee', argc = 1) => [2, name, argc]
  const add = [3], sub = [4], mul = [5], div = [6], neg = [7]
  const fee = 'Function Fee(ByVal n As Double) As Double\nFee = n / 10\nEnd Function'
  const test = (chain, expected, source = fee) => check(source, expected, { chain })
  // Raw Excel value of a grouped (0.1+0.2)-0.3, from precision.json.
  const residual = 5.5511151231257827e-17
  const invoice = [[num(12), num(10), mul], [ref(0), call()], [ref(0), ref(1), add]]
  await test(invoice, [120, 12, 132])
  await check(fee, 'MacroConsentError', { chain: invoice, synthetic: true })
  await check(fee, 'MacroCancelledError', { chain: invoice, cancel: true })
  await test([[num(8), neg, num(5), mul, call(), num(2), div]], [-2])
  await test([[num(0.1), num(0.2), add], [ref(0), num(0.3), sub], [ref(1), call()]],
    [0.30000000000000004, residual, residual / 10])
  await test([[num(0.1), num(0.2), add, num(0.3), sub], [ref(0), call()]],
    [residual, residual / 10])
  // V2. Only final, ungrouped operators cancel small residuals. Grouped
  // subtraction above and intermediate arithmetic retain binary precision.
  const finalAdd = [19], finalSub = [20]
  const finish = async (left, right, op, expected) => {
    await test([[num(left), num(right), op], [ref(0), call('Id')]], [expected, expected],
      'Function Id(ByVal x As Double) As Double\nId = x\nEnd Function')
  }
  await test([[num(0.1), num(0.2), add, num(0.3), finalSub], [ref(0), call()]], [0, 0])
  await test([[num(0.1), num(0.2), add, num(0.3), sub, num(0), finalAdd], [ref(0), call()]],
    [residual, residual / 10])
  const step = Number.EPSILON
  for (const sign of [1, -1]) {
    await finish(sign, sign * (1 + 7 * step), finalSub, 0)
    await finish(sign, -sign * (1 + 7 * step), finalAdd, 0)
    await finish(sign, sign * (1 + 8 * step), finalSub, -sign * 8 * step)
    await finish(sign, -sign * (1 + 8 * step), finalAdd, -sign * 8 * step)
    // Across a power of two the spacing of the operands differs.
    await finish(sign, sign * (1 - 4 * step), finalSub, 0)
    await finish(sign * (1 - 4 * step), sign, finalSub, -sign * 4 * step)
  }
  await finish(1e-18, 0, finalSub, 1e-18)
  await finish(0, 1e-18, finalAdd, 1e-18)
  await finish(7, 3, finalSub, 4)
  await finish(-7, -3, finalAdd, -10)
  // V3. References and output keep the raw binary64 result of each cell.
  // Native values are controls A1, A7, A8 and A9 in precision.json (A7's
  // power of ten is a numeric operand here).
  const id = 'Function Id(ByVal x As Double) As Double\nId = x\nEnd Function'
  const a1 = [num(0.1), num(0.2), finalAdd]
  await test([a1, [ref(0), num(0.3), sub, num(1e17), mul], [ref(0), num(0.3), finalSub],
    [ref(0), num(0.3), sub], [ref(0), ref(1), ref(2), ref(3), add, add, add, call('Id')]],
  [0.30000000000000004, 5.5511151231257827, 0, residual,
    0.30000000000000004 + (5.5511151231257827 + (0 + residual))], id)
  // J24 of the native replay, in one cell and then across cells.
  await test([[num(1.005), num(2), [16, 0], num(2.675), num(2), [16, 0], finalAdd], [ref(0), call('Id')]],
    [3.6900000000000004, 3.6900000000000004], id)
  await test([[num(1.005), num(2), [16, 0], call('Id')], [num(2.675), num(2), [16, 0]],
    [ref(0), ref(1), finalAdd]], [1.01, 2.68, 3.6900000000000004], id)
  // A UDF sees the raw reference, directly or through a range, and its own
  // Double result is not rounded before the next cell reads it.
  await test([a1, [ref(0), call('Residual')], [ref(1), num(1e17), mul]],
    [0.30000000000000004, residual, 5.5511151231257827],
    'Function Residual(ByVal x As Double) As Double\nResidual = x - 0.3\nEnd Function')
  await test([a1, [num(1), ref(0), [8, 1, 2], call('Pick')], [ref(1), num(0.3), sub]],
    [0.30000000000000004, 0.30000000000000004, residual],
    'Function Pick(ByVal r As Range) As Double\nPick = r.Cells(1, 2).Value2\nEnd Function')
  // The cutoff applies to raw references. Rounding either cell to 15 digits
  // would erase the eight-step residual and both grouped ones.
  for (const sign of [1, -1]) for (const steps of [7, 8]) {
    const raw = sign * (1 + steps * step), rest = sign * steps * step
    await test([[num(raw), call('Id')], [ref(0), num(sign), finalSub], [ref(0), num(sign), sub],
      [ref(1), ref(2), add]], [raw, steps === 7 ? 0 : rest, rest, steps === 7 ? rest : 2 * rest], id)
  }
  for (const op of [finalAdd, finalSub]) {
    await test([[num(1), call(), op]], 'MacroUnsupportedError (chain operands')
    await test([[num(1), call(), [11, 'x'], op]], 'MacroUnsupportedError (range operand')
    await test([[num(1), [8, 1, 1], num(1), call(), op]], 'MacroUnsupportedError (range operand')
    await test([[num(1), num(0), div], [ref(0), num(2), op, call()]], 'MacroUnsupportedError (final operator')
  }
  await test([[num(1e308), num(1e308), finalAdd], [ref(0), call()]], 'MacroRuntimeError (chain overflow')
  await test([[num(1), call()]], 'MacroUnsupportedError (numeric precision',
    'Function Fee(ByVal n As Double) As Currency\nFee = 922337203685477.5@\nEnd Function')
  // The Currency guard also covers an intermediate cell. Fifteen digits
  // pass, and a Double with more than fifteen is not refused.
  await test([[num(1), call()], [ref(0), num(1), add]], 'MacroUnsupportedError (numeric precision',
    'Function Fee(ByVal n As Double) As Currency\nFee = 922337203685477.5@\nEnd Function')
  await test([[num(1), call()], [ref(0), num(1), finalAdd]], [92233720368.5477, 92233720369.5477],
    'Function Fee(ByVal n As Double) As Currency\nFee = 92233720368.5477@\nEnd Function')
  await test([[num(0.1), call()]], [0.30000000000000004],
    'Function Fee(ByVal n As Double) As Double\nFee = n + 0.2\nEnd Function')
  const dates = 'Function Fee(ByVal d As Date) As Date\nFee = DateAdd("d", 1, d)\nEnd Function'
  for (const [epoch, serial] of [[0, 59], [0, 45351], [1, 43889]]) {
    const next = serial === 59 ? 61 : serial + 1
    // A 1904 workbook receives the returned Date unshifted, 1,462 days on,
    // and reading that number back as a date shifts it once more.
    await check(dates, epoch ? [next + 1462, next + 1 + 2 * 1462] : [next, next + 1],
      { epoch, chain: [[num(serial), call()], [ref(0), call()]] })
  }
  await test([[num(60), call()]], 'MacroUnsupportedError (worksheet date', dates)
  // Shared helper reached by two entry points. The second root also
  // calls the first, which must not bind twice or accumulate parameters.
  const roots = `Function Fee(ByVal n As Double) As Double
Fee = Twice(n)
End Function
Function Gross(ByVal n As Double, Optional ByVal addon As Long = 1) As Double
Gross = Twice(n) + Fee(n) + addon
End Function
Private Function Twice(ByVal n As Double) As Double
Twice = n * 2
End Function`
  await test([[num(4), call()], [ref(0), call('Gross')], [ref(1), num(2), call('Gross', 2), call()]], [8, 33, 268], roots)
  const many = n => Array.from({ length: n }, (_, i) => [i ? ref(i - 1) : num(0), call()])
  const local = `Function Fee(ByVal n As Double) As Double
Dim q As New Collection
Dim a(1 To 2) As Long
q.Add n
a(1) = q.Count
Fee = q(1) + a(1)
End Function`
  await test(many(32), Array.from({ length: 32 }, (_, i) => i + 1), local)
  await test(many(33), 'MacroLimitError (chain calls', local)
  const lines = n => Array.from({ length: n }, (_, i) => i ? [ref(i - 1), num(1), add] : [num(10), call()])
  await test(lines(128), Array.from({ length: 128 }, (_, i) => i + 1))
  await test(lines(129), 'MacroLimitError (chain cells')
  await test([Array.from({ length: 2049 }, () => num(1))], 'MacroLimitError (chain operations')
  const slow = `Function Fee(ByVal n As Double) As Double
Dim i As Long
For i = 1 To 1000
n = n + 1
Next
Fee = n
End Function`
  await test(many(1), [1000], slow)
  await test(many(32), 'MacroLimitError (work budget', slow)
  // The final call is bound before even a failing earlier operation runs.
  await test([[num(1), num(0), div], [ref(0), call('Bad')]], 'MacroUnsupportedError (unbound member',
    fee + '\nFunction Bad(ByVal n As Double) As Double\nIf False Then\nBad = Range("A1").Value\nEnd If\nEnd Function')
  await test([[num(1), call()], [ref(0), call('Bad')]], 'MacroUnsupportedError (ByRef entry',
    fee + '\nFunction Bad(ByRef n As Double) As Double\nBad = n\nEnd Function')
  await test([[num(1), call()], [ref(0), num(0), div]], 'MacroRuntimeError (division by zero')
  await test([[num(1), call()], [ref(0), num(1e300), mul, num(1e300), mul]], 'MacroRuntimeError (chain overflow')
  await test([[num(1), call()]], 'MacroUnsupportedError (expected number',
    'Function Fee(ByVal n As Double) As Boolean\nFee = True\nEnd Function')
  for (const [chain, reason] of [
    [[[ref(0), call()]], 'chain reference'], [[[ref(1), call()], [num(1)]], 'chain reference'],
    [[[num(1)], [num(2), call()]], 'unused formula'], [[[num(1)]], 'chain function'],
    [[[num(1), [23]]], 'chain operator'], [[[num(1), [4294967295]]], 'chain operator'],
    [[[num('text'), call()]], 'chain input'], [[[call()]], 'chain operands'],
    [[[num(1), add, call()]], 'chain operands'], [[[num(1), num(2), call()]], 'chain result'],
    [[[call('Fee', 0)]], 'argument count'], [[[num(1), [2, 'Fee', 1, 1]]], 'chain entry'],
  ]) await test(chain, 'MacroUnsupportedError (' + reason)
}
