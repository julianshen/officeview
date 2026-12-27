// Numeric lookup instructions in one explicitly confirmed chain.
export async function lookupChecks(check) {
  const identity = 'Function Id(ByVal n As Double) As Double\nId = n\nEnd Function'
  const test = (chain, expected) => check(identity, expected, { chain })
  const n = x => [0, x], ref = i => [1, i], call = [2, 'Id', 1]
  const pack = (width, ...numbers) => [...numbers.map(n), [8, numbers.length / width, width]]
  const match = [9], lookup = column => [10, column]
  const prices = pack(2, 31, 100, 10, 25, 10, 500, -2, -5.5)
  await test([[n(10), ...prices, lookup(2), call]], [25])
  await test([[n(-2), call, ...prices, lookup(2)]], [-5.5])
  await test([[n(10), ...prices, lookup(1), call]], [10])
  for (const width of [1, 4]) {
    await test([[n(10), ...pack(width, 31, 10, 10, -2), match, call]], [2])
  }
  // Reuse recomputed keys and prices, then use a position as another key.
  await test([[n(5), call], [n(20), ref(0), [3]],
    [ref(0), n(1), n(5), n(8), [8, 3, 1], match, n(2), ref(1), [8, 1, 2], lookup(2)]], [5, 25, 25])
  const vector = Array.from({ length: 1024 }, (_, i) => i + 1)
  await test([[n(1024), ...pack(1, ...vector), match, call]], [1024])
  await test([[n(0), ...pack(1, 0), match, call]], [1])
  const many = length => [[n(1), call, ...Array.from({ length }, () => [...pack(1, 1), match]).flat()]]
  await test(many(31), [1])
  await test(many(32), 'MacroLimitError (chain calls')
  for (const op of [match, lookup(1)]) {
    await test([[n(42), call], [ref(0), ...pack(1, 1, 2), op]], 'MacroRuntimeError (lookup not found')
    await test([[n(1), ...pack(1, 1), op]], 'MacroUnsupportedError (chain function')
    await test([[n(1), n(1), op, call]], 'MacroUnsupportedError (lookup operands')
    await test([[...pack(1, 1), ...pack(1, 1), op, call]], 'MacroUnsupportedError (lookup operands')
    await test([[...pack(1, 1), op, call]], 'MacroUnsupportedError (chain operands')
  }
  await test([[n(1), ...prices, match, call]], 'MacroUnsupportedError (lookup vector')
  for (const col of [0, 3, 4294967295])
    await test([[n(1), ...prices, lookup(col), call]], 'MacroUnsupportedError (lookup column')
  // Check every lookup before evaluating even the first formula.
  await test([[n(1), n(0), [6], call], [ref(0), ...prices, lookup(3)]], 'MacroUnsupportedError (lookup column')

  // In a Sub only these two WorksheetFunction calls can read the snapshot.
  const grid = { workbook: [['Data', [
    [1, 1, 0, 31], [1, 2, 0, 100], [2, 1, 0, 10], [2, 2, 0, 25],
    [3, 1, 0, 10], [3, 2, 0, 500], [4, 1, 0, -2], [4, 2, 0, -5.5],
  ]], ['Other', [[1, 1, 0, 100]]]] }
  const sub = body => 'Sub Main()\n' + body + '\nEnd Sub'
  const run = (body, expected, options = grid) => check(sub(body), expected, options)
  const edit = (...changes) => ({ messages: [], value: null, changes })
  const dest = 'Range("D1").Value2 = '
  const position = 'WorksheetFunction.Match(10, Range("A1:A4"), 0)'
  await run('Dim r As Long\nr = ' + position + '\n' + dest + 'r', edit([0, 0, 3, 2]))
  await run('Range("D1").Offset(' + position + ', 0).Value = 7', edit([0, 2, 3, 7]))
  await run('Dim r As Long\nr = WorksheetFunction.VLookup(10, Range("A1:B4"), 2, False)\n' + dest + 'r', edit([0, 0, 3, 25]))
  await check(sub(dest + 'WorksheetFunction.Match(Key(), Range("A1:A4"), 0)') +
    '\nFunction Key() As Long\nRange("A2").Value = 9\nKey = 10\nEnd Function',
    edit([0, 1, 0, 9], [0, 0, 3, 3]), grid)
  for (const root of ['WorksheetFunction', 'Application.WorksheetFunction']) {
    await run(dest + root + '.Match(10, Range("A1:A4"), 0)', edit([0, 0, 3, 2]))
    await run(dest + root + '.Match(25, Range("A2:B2"), 0)', edit([0, 0, 3, 2]))
    await run(dest + root + '.VLookup(-2, Range("A1:B4"), 2, False)', edit([0, 0, 3, -5.5]))
    await run(dest + root + '.VLookup(Range("A3").Value, Range("A1").Resize(4,2), 2, 0)', edit([0, 0, 3, 25]))
  }
  await run('Range("B2").Value = 50\n' + dest + 'WorksheetFunction.VLookup(10, Range("A1:B4"), 2, False)',
    edit([0, 1, 1, 50], [0, 0, 3, 50]))
  await run(dest + 'WorksheetFunction.Match(100, Worksheets("Other").Range("A1"), 0)', edit([0, 0, 3, 1]))
  await run('Range("D2").Value = 1\nMsgBox "discard"\n' + dest + 'WorksheetFunction.Match(4, Range("A1:A4"), 0)',
    'MacroRuntimeError (lookup not found')
  await run(dest + 'WorksheetFunction.Match(31, Range("A1:B4"), 0)', 'MacroUnsupportedError (lookup vector')
  await run(dest + 'WorksheetFunction.VLookup(31, Range("A1:B4"), 3, False)', 'MacroUnsupportedError (lookup column')
  await run(dest + 'WorksheetFunction.Match(31, Range("A1:A1025"), 0)', 'MacroLimitError (range elements')
  await run(dest + 'WorksheetFunction.Match(31, Range("A1:A5"), 0)', 'MacroUnsupportedError (expected number')
  for (const [state, value, reason] of [[2, null, 'unavailable cell'], [4, 1, 'lookup date'], [0, '31', 'expected number']])
    await run(dest + 'WorksheetFunction.Match(31, Range("A1:A2"), 0)', 'MacroUnsupportedError (' + reason,
      { workbook: [['Data', [[1, 1, 0, 31], [2, 1, state, value]]]] })
  for (const expr of [
    'WorksheetFunction.Match(1, Range("A1:A4"))', 'WorksheetFunction.Match(1, Range("A1:A4"), 1)',
    'WorksheetFunction.VLookup(1, Range("A1:B4"), 2, True)', 'WorksheetFunction.VLookup(1, Range("A1:B4"), 2)',
    'WorksheetFunction.VLookup(1, Range("A1:B4"), 2+0, False)', 'WorksheetFunction.VLookup(1, Range("A1:B4"), 0, False)',
    'WorksheetFunction.VLookup(1, Range("A1:B4"), 2, False, 0)', 'WorksheetFunction.Match(1, 42, 0)',
    'Other.WorksheetFunction.Match(1, Range("A1"), 0)', 'Application.Match(1, Range("A1"), 0)',
    'Application.WorksheetFunction.SumSq(Range("A1:B4"))',
  ]) await run('If False Then\n' + dest + expr + '\nEnd If', 'MacroUnsupportedError (member')
  for (const name of ['Application', 'WorksheetFunction'])
    await run('Dim ' + name + ' As Long', 'MacroUnsupportedError (ambiguous declaration')
  await check('Function Main() As Double\nMain = WorksheetFunction.Match(1, Range("A1"), 0)\nEnd Function',
    'MacroUnsupportedError (unbound member', { pure: true })
}
