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

  // A Currency written through Value, as Excel for Mac 16.118 stored it
  // (validation V58). The amount is rounded to cents with ties away from
  // zero whatever the cell's format. Only a General cell takes the default
  // currency format, reported here under currency.
  const formatted = (changes, ...currency) => ({ messages: [], value: null, changes, currency })
  for (const [amount, stored] of [[7.125, 7.13], [-7.125, -7.13], [7.135, 7.14], [7.1249, 7.12], [7.1251, 7.13],
    [0.005, 0.01], [0.0049, 0], [1234567.895, 1234567.9]]) {
    await run('Range("A1").Value = CCur(' + amount + ')', formatted([[0, 0, 0, stored]], 'A1'), [])
  }
  await run('Range("A1").Value2 = CCur(7.125)', [[0, 0, 0, 7.125]], [])
  // 128 is a number format such as 0.000 and 160 a currency one. Both stay.
  for (const state of [128, 128 | 32]) await run('Range("A1").Value = CCur(7.125)', [[0, 0, 0, 7.13]], [[1, 1, state, 1]])
  await run('Range("A1").Value = CCur(7.125)', [[0, 0, 0, 7.13]], [], 1 << 19)
  // The format outlives the amount: a later Double is stored as written.
  await run('Range("A1").Value = CCur(7.125)\nRange("A1").Value = 1.5', formatted([[0, 0, 0, 1.5]], 'A1'), [])
  await run('Range("A1").Value = CCur(7.125)\nRange("A1").Value = CDbl(7.125)', formatted([[0, 0, 0, 7.125]], 'A1'), [])
  await run('Range("A1").Value = CCur(7.125)\nRange("A1").ClearContents', formatted([[0, 0, 0, null]], 'A1'), [])
  // Reading a currency cell through Value yields a Currency, so copying it
  // rounds the amount and formats a General target. Value2 copies the number.
  const source = [[1, 5, 128 | 32, 7.125]]
  await run('Range("A1").Value = Range("E1").Value', formatted([[0, 0, 0, 7.13]], 'A1'), source)
  await run('Range("A1").Value = Range("E1").Value2', [[0, 0, 0, 7.125]], source)
  await run('Range("A1").Value2 = Range("E1").Value', [[0, 0, 0, 7.125]], source)
  // Every cell of one assignment, and each cell by its own format.
  await run('Range("A1:A3").Value = CCur(7.125)', formatted([[0, 0, 0, 7.13], [0, 1, 0, 7.13], [0, 2, 0, 7.13]], 'A1', 'A3'),
    [[2, 1, 128, 1]])
  await run('Dim c As Range\nFor Each c In Range("A1:A2")\nc.Value = CCur(7.125)\nNext', formatted([[0, 0, 0, 7.13], [0, 1, 0, 7.13]], 'A1', 'A2'), [])
  await run('Dim c As Range\nFor Each c In Range("A1:A2")\nc.Value2 = CCur(7.125)\nNext', [[0, 0, 0, 7.125], [0, 1, 0, 7.125]], [])
  // The reformatted cell is no longer plain, so sorting it is refused.
  await run('Range("A1").Value = 3@\nRange("A2").Value = 1@\nRange("A1:A2").Sort Key1:=Range("A1"), Order1:=xlAscending, Header:=xlNo',
    'MacroUnsupportedError (sort cell', [])
}
