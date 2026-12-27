// Independent wire fixtures. Every plan runs in a fresh isolated worker.
export async function chainChecks(check) {
  const num = n => [0, n], ref = n => [1, n], call = (name = 'Fee', argc = 1) => [2, name, argc]
  const add = [3], sub = [4], mul = [5], div = [6], neg = [7]
  const fee = 'Function Fee(ByVal n As Double) As Double\nFee = n / 10\nEnd Function'
  const test = (chain, expected, source = fee) => check(source, expected, { chain })
  const invoice = [[num(12), num(10), mul], [ref(0), call()], [ref(0), ref(1), add]]
  await test(invoice, [120, 12, 132])
  await check(fee, 'MacroConsentError', { chain: invoice, synthetic: true })
  await check(fee, 'MacroCancelledError', { chain: invoice, cancel: true })
  await test([[num(8), neg, num(5), mul, call(), num(2), div]], [-2])
  await test([[num(0.1), num(0.2), add], [ref(0), num(0.3), sub], [ref(1), call()]], [0.3, 0, 0])
  await test([[num(0.1), num(0.2), add, num(0.3), sub], [ref(0), call()]],
    [5.55111512312578e-17, 5.55111512312578e-18])
  // V2. Only final, ungrouped operators cancel small residuals. Grouped
  // subtraction above and intermediate arithmetic retain binary precision.
  const finalAdd = [19], finalSub = [20]
  const finish = async (left, right, op, expected) => {
    await test([[num(left), num(right), op], [ref(0), call('Id')]], [expected, expected],
      'Function Id(ByVal x As Double) As Double\nId = x\nEnd Function')
  }
  await test([[num(0.1), num(0.2), add, num(0.3), finalSub], [ref(0), call()]], [0, 0])
  await test([[num(0.1), num(0.2), add, num(0.3), sub, num(0), finalAdd], [ref(0), call()]],
    [5.55111512312578e-17, 5.55111512312578e-18])
  const step = Number.EPSILON
  for (const sign of [1, -1]) {
    await finish(sign, sign * (1 + 7 * step), finalSub, 0)
    await finish(sign, -sign * (1 + 7 * step), finalAdd, 0)
    await finish(sign, sign * (1 + 8 * step), finalSub, -sign * 1.77635683940025e-15)
    await finish(sign, -sign * (1 + 8 * step), finalAdd, -sign * 1.77635683940025e-15)
    // Across a power of two the spacing of the operands differs.
    await finish(sign, sign * (1 - 4 * step), finalSub, 0)
    await finish(sign * (1 - 4 * step), sign, finalSub, -sign * 8.88178419700125e-16)
  }
  await finish(1e-18, 0, finalSub, 1e-18)
  await finish(0, 1e-18, finalAdd, 1e-18)
  await finish(7, 3, finalSub, 4)
  await finish(-7, -3, finalAdd, -10)
  for (const op of [finalAdd, finalSub]) {
    await test([[num(1), call(), op]], 'MacroUnsupportedError (chain operands')
    await test([[num(1), call(), [11, 'x'], op]], 'MacroUnsupportedError (range operand')
    await test([[num(1), [8, 1, 1], num(1), call(), op]], 'MacroUnsupportedError (range operand')
    await test([[num(1), num(0), div], [ref(0), num(2), op, call()]], 'MacroUnsupportedError (final operator')
  }
  await test([[num(1e308), num(1e308), finalAdd], [ref(0), call()]], 'MacroRuntimeError (chain overflow')
  await test([[num(1), call()]], 'MacroUnsupportedError (numeric precision',
    'Function Fee(ByVal n As Double) As Currency\nFee = 922337203685477.5@\nEnd Function')
  const dates = 'Function Fee(ByVal d As Date) As Date\nFee = DateAdd("d", 1, d)\nEnd Function'
  for (const [epoch, serial] of [[0, 59], [0, 45351], [1, 43889]]) {
    const next = serial === 59 ? 61 : serial + 1
    await check(dates, [next, next + 1], { epoch, chain: [[num(serial), call()], [ref(0), call()]] })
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
    [[[num(1), [21]]], 'chain operator'], [[[num(1), [4294967295]]], 'chain operator'],
    [[[num('text'), call()]], 'chain input'], [[[call()]], 'chain operands'],
    [[[num(1), add, call()]], 'chain operands'], [[[num(1), num(2), call()]], 'chain result'],
    [[[call('Fee', 0)]], 'argument count'], [[[num(1), [2, 'Fee', 1, 1]]], 'chain entry'],
  ]) await test(chain, 'MacroUnsupportedError (' + reason)
}
