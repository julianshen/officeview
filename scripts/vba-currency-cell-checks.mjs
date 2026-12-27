// Currency is a property of the cell format, not of its stored binary64 value.
export async function currencyCellChecks(check, sub) {
  const grid = [[1, 1, 32, 1.23456], [2, 1, 32, -2.34567]]
  const run = (body, result, cells = grid, active = 0) =>
    check(sub(body), Array.isArray(result) ? { messages: [], value: null, changes: result } : result,
      { workbook: [['Data', cells]], active })
  const write = 'Range("B1").Value2 = '
  await run(write + 'Range("A1").Value', [[0, 0, 1, 1.2346]])
  await run(write + 'Range("A1").Value2', [[0, 0, 1, 1.23456]])
  await run(write + 'Round(Range("A1").Value, 2)', [[0, 0, 1, 1.23]])
  await run(write + 'Round(Range("A1").Value2, 2)', 'MacroUnsupportedError (Round arguments')
  for (const [prop, one, two] of [['Value', 1.2346, -2.3457], ['Value2', 1.23456, -2.34567]]) {
    const src = 'Range("A1:A2").' + prop
    const expected = [[0, 0, 1, one], [0, 1, 1, two]]
    await run('Range("B1:B2").Value2 = ' + src, [...expected].reverse())
    await run('Dim a() As Variant\na = ' + src + '\nRange("B1:B2").Value2 = a', expected)
  }
  for (const v of [true, '7', null]) await run(write + 'Cells(1,1).Value', [[0, 0, 1, v]], [[1, 1, 32, v]])
  for (const [cells, active] of [[grid, 0], [[], 1 << 17]]) {
    await run('Cells(1,1).Value2 = 1.98766\n' + write + 'Cells(1,1).Value',
      [[0, 0, 0, 1.98766], [0, 0, 1, 1.9877]], cells, active)
  }
  await run('MsgBox "discard"\nRange("C1").Value = 1\n' + write + 'Cells(1,1).Value',
    'MacroRuntimeError (overflow', [[1, 1, 32, 1e16]])
  await run(write + 'Cells(1,1).Value2', [[0, 0, 1, 1e16]], [[1, 1, 32, 1e16]])
  await run('', 'MacroProtectionError (cell state', [[1, 1, 32 | 4, 10]])
}
