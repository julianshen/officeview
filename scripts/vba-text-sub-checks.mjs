// Exact text keys for MATCH and VLOOKUP in a Sub.
export async function textSubChecks(check) {
  const book = (...rows) => ({ workbook: [['Data', rows.flatMap((cells, row) =>
    cells.map((value, col) => [row + 1, col + 1, 0, value]))]] })
  const run = (body, expected, options = grid) => check('Sub Main()\n' + body + '\nEnd Sub', expected, options)
  const edit = (...changes) => ({ messages: [], value: null, changes })
  const grid = book(['SKU-31', 100, 7], ['ab-10', 25, 8], ['AB-10', 500, 9], [' x ', -5.5, 10], ['10', 3, 11])
  const dest = 'Range("E1").Value2 = '
  const match = (key, range = 'A1:A5') => dest + 'WorksheetFunction.Match(' + key + ', Range("' + range + '"), 0)'
  const price = (key, column = 2, range = 'A1:C5') =>
    dest + 'WorksheetFunction.VLookup(' + key + ', Range("' + range + '"), ' + column + ', False)'
  const found = value => edit([0, 0, 4, value])
  const text = 'MacroUnsupportedError (lookup text'
  const number = 'MacroUnsupportedError (expected number'
  const missing = 'MacroRuntimeError (lookup not found'

  // Case is ignored and the first duplicate wins. Spaces and digits are text.
  for (const [key, row, value] of [['"SKU-31"', 1, 100], ['"sku-31"', 1, 100], ['"Ab-10"', 2, 25],
    ['" X "', 4, -5.5], ['"10"', 5, 3]]) {
    await run(match(key), found(row))
    await run(price(key), found(value))
  }
  await run(price('"ab-10"', 3), found(8))
  for (const key of ['"x"', '"SKU-31 "', '"SKU"', '"10.0"']) {
    await run(match(key), missing)
    await run(price(key), missing)
  }
  await run(match('"b"', 'A1:C1'), found(2), book(['a', 'B', 'b']))
  await run('Dim k As String\nk = "SKU-" & "31"\n' + price('k'), found(100))
  await run('Dim r As Long\nr = WorksheetFunction.VLookup("ab-10", Range("A1:C5"), 2, 0)\n' + dest + 'r', found(25))
  await run(price('Range("A3").Value'), found(25))
  await run(dest + 'Application.WorksheetFunction.Match("ab-10", Range("A1").Resize(5, 1), 0)', found(2))
  // Lookups see earlier writes, and a failed one discards them.
  await run('Range("A1").Value = "new"\nRange("B1").Value = 42\n' + price('"NEW"'),
    edit([0, 0, 0, 'new'], [0, 0, 1, 42], [0, 0, 4, 42]))
  await run('Range("D2").Value = 1\nMsgBox "discard"\n' + match('"none"'), missing)

  // Neither side is converted.
  await run(match('10'), number)
  await run(price('10'), number)
  await run(match('"10"'), text, book([10], ['10']))
  await run(price('"10"'), text, book([10, 1, 1]))
  for (const key of ['True', 'DateSerial(2024, 1, 1)', 'CCur(1)']) await run(match(key), number)

  // The key and every searched cell must be plain text, even after a hit.
  const long = 'k'.repeat(255)
  await run(match('"' + long + '"', 'A1'), found(1), book([long.toUpperCase()]))
  for (const bad of ['', 'a*', 'a?', 'a~', 'caf\u00e9', 'a\tb', 'a\u00a0b', long + 'k']) {
    await run('Dim k As String\nk = Range("D1").Value\n' + match('k', 'A1'), text, book(['a', 0, 0, bad]))
    await run(match('"a"', 'A1:A2'), text, book(['a'], [bad]))
    await run(price('"a"', 2, 'A1:B2'), text, book(['a', 1], [bad, 2]))
  }
  for (const bad of [5, true]) await run(match('"a"', 'A1:A2'), text, book(['a'], [bad]))
  await run(match('"SKU-31"', 'A1:A6'), text)

  // Every other column is numeric, even one that is not returned.
  await run(price('"a"', 2, 'A1:C2'), number, book(['a', 1, 1], ['b', 2, 'note']))
  await run(price('"a"', 3, 'A1:C2'), number, book(['a', 1, 1], ['b', true, 2]))
  await run(price('"a"', 2, 'A1:B2'), number, book(['a', 1], ['b']))
  await run(price('"SKU-31"', 1), 'MacroUnsupportedError (lookup column')
  await run(price('"SKU-31"', 4), 'MacroUnsupportedError (lookup column')
  await run(match('"SKU-31"', 'A1:B5'), 'MacroUnsupportedError (lookup vector')
  await run(match('"SKU-31"', 'A1:A1025'), 'MacroLimitError (range elements')

  // Dates and unavailable cells stop the lookup wherever they are.
  for (const [state, value, reason] of [[2, null, 'unavailable cell'], [4, 1, 'lookup date']]) {
    const cells = [[1, 1, 0, 'a'], [1, 2, 0, 1], [2, 1, 0, 'b'], [2, 2, state, value]]
    await run(price('"a"', 2, 'A1:B2'), 'MacroUnsupportedError (' + reason, { workbook: [['Data', cells]] })
    await run(match('"a"', 'A1:A2'), 'MacroUnsupportedError (' + reason,
      { workbook: [['Data', [[1, 1, 0, 'a'], [2, 1, state, value]]]] })
  }

  // A full vector fits the work budget. Repeated scans of long text do not.
  const full = book(...Array.from({ length: 1024 }, (_, i) => [i === 1023 ? 'last' : 'k'.repeat(16)]))
  await run(match('"LAST"', 'A1:A1024'), found(1024), full)
  const heavy = book(...Array.from({ length: 1024 }, () => [long]))
  await run('Dim i As Long\nFor i = 1 To 20\n' + match('"' + long + '"', 'A1:A1024') + '\nNext', 'MacroLimitError (work budget', heavy)
}
