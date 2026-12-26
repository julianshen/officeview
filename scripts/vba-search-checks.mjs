// Synthetic E8 search fixtures. Run only through test-macro-worker's
// isolated host. Workbook cells are [row, column, state, value], 1-based.
export async function searchChecks(check) {
  const sub = body => 'Sub Main()\n' + body + '\nEnd Sub'
  const edit = (...changes) => ({ messages: [], value: null, changes })
  const test = (body, expected, options) => check(sub(body), expected, options)

  const grid = { workbook: [['Data', [[1, 1, 0, 1], [1, 2, 0, 2], [2, 1, 0, 3], [2, 2, 0, 4], [1, 4, 0, 10], [2, 4, 0, 20], [4, 1, 0, 99]]]] }
  const words = { workbook: [['Data', [[1, 1, 0, 'apple'], [2, 1, 0, 'Apple'], [3, 1, 0, 'banana'], [4, 1, 0, 'apple']]]] }
  const find = (what, after, direction = 'xlNext', matchCase = 'False') =>
    `Find(${what}, ${after}, xlValues, xlWhole, xlByRows, ${direction}, ${matchCase}, False, False)`

  // End from a filled cell stops at the edge of its contiguous block;
  // from an empty cell it lands on the next filled cell (or the far edge).
  await test('Range("H1").Value = Range("A1").End(xlDown).Row', edit([0, 0, 7, 2]), grid)
  await test('Range("H1").Value = Range("A3").End(xlDown).Row', edit([0, 0, 7, 4]), grid)
  await test('Range("H1").Value = Range("A1").End(xlToRight).Column', edit([0, 0, 7, 2]), grid)
  await test('Range("H1").Value = Range("A4").End(xlUp).Row', edit([0, 0, 7, 2]), grid)
  await test('Range("H1").Value = Range("C1").End(xlToLeft).Column', edit([0, 0, 7, 2]), grid)

  // Distant sparse cells are found without scanning the gap.
  const sparse = { workbook: [['Data', [[1, 1, 0, 5], [1048576, 16384, 0, 6]]]] }
  await test('Range("H1").Value = Range("A1").End(xlDown).Row', edit([0, 0, 7, 1048576]), sparse)
  await test('Range("H1").Value = Range("A1").End(xlToRight).Column', edit([0, 0, 7, 16384]), sparse)

  await test('Range("H1").Value = Cells(Rows.Count, 1).End(xlUp).Row', edit([0, 0, 7, 4]), grid)
  await test('Range("H1").Value = Cells(1, Columns.Count).End(xlToLeft).Column', edit([0, 0, 7, 4]), grid)
  await test('With Worksheets("Data")\n.Range("A1").Value = .Rows.Count\nEnd With\n' +
    'Range("B1").Value = Worksheets(1).Columns.Count', edit([0, 0, 0, 1048576], [0, 0, 1, 16384]), grid)
  await test('Range("A900000").Value = 42\nRange("A4").ClearContents\n' +
    'Range("H1").Value = Cells(ActiveSheet.Rows.Count,1).End(xlUp).Row\n' +
    'Range("H2").Value = Range("A900000").End(xlUp).Row',
    edit([0, 899999, 0, 42], [0, 3, 0, null], [0, 0, 7, 900000], [0, 1, 7, 2]), grid)
  for (const name of ['Rows', 'Columns'])
    await test('Dim ' + name + ' As Long', 'MacroUnsupportedError (ambiguous declaration')

  // Row and Column read back a single cell.
  await test(`Range("H1").Value = Range("Z100").Row
Range("H2").Value = Range("Z100").Column`, edit([0, 0, 7, 100], [0, 1, 7, 26]), grid)

  // Find starts after the After cell (exclusive) and wraps, including back
  // to the After cell itself; matching is case-insensitive unless asked.
  await test(`Range("H1").Value = Range("A1:A4").${find('"apple"', 'Range("A4")')}.Row`, edit([0, 0, 7, 1]), words)
  await test(`Range("H1").Value = Range("A1:A4").${find('"apple"', 'Range("A4")')}.Row
Range("H2").Value = Range("A1:A4").${find('"apple"', 'Range("A1")')}.Row
Range("H3").Value = Range("A1:A4").${find('"apple"', 'Range("A2")')}.Row`, edit([0, 0, 7, 1], [0, 1, 7, 2], [0, 2, 7, 4]), words)
  await test(`Range("H1").Value = Range("A1:A4").${find('"apple"', 'Range("A1")', 'xlNext', 'True')}.Row`, edit([0, 0, 7, 4]), words)
  await test(`Range("H1").Value = Range("A1:A4").${find('"apple"', 'Range("A1")', 'xlPrevious')}.Row`, edit([0, 0, 7, 4]), words)

  // Search order decides between duplicate text matches in a 2x2 block.
  const nines = { workbook: [['Data', [[1, 1, 0, 'x'], [1, 2, 0, 'x'], [2, 1, 0, 'x'], [2, 2, 0, 'x']]]] }
  const byRows = `Range("H1").Value = Range("A1:B2").Find("x", Range("A1"), xlValues, xlWhole, xlByRows, xlNext, False, False, False).Row
Range("H2").Value = Range("A1:B2").Find("x", Range("A1"), xlValues, xlWhole, xlByRows, xlNext, False, False, False).Column`
  await test(byRows, edit([0, 0, 7, 1], [0, 1, 7, 2]), nines)
  const byColumns = `Range("H1").Value = Range("A1:B2").Find("x", Range("A1"), xlValues, xlWhole, xlByColumns, xlNext, False, False, False).Row
Range("H2").Value = Range("A1:B2").Find("x", Range("A1"), xlValues, xlWhole, xlByColumns, xlNext, False, False, False).Column`
  await test(byColumns, edit([0, 0, 7, 2], [0, 1, 7, 1]), nines)
  await test('Range("H1").Value = Range("A1:B2").Find("x", Range("B2"), xlValues, xlWhole, xlByColumns, xlPrevious, False, False, False).Row',
    edit([0, 0, 7, 1]), nines)

  const locate = 'Range("A1:A2").' + find('"apple"', 'Range("A2")')
  const read = 'Range("H1").Value = ' + locate + '.Row'
  for (const [state, value, reason] of [[8, 'apple', 'search format'], [2, null, 'unavailable cell'], [0, 1, 'search value']])
    await test(read, 'MacroUnsupportedError (' + reason, { workbook: [['Data', [[1, 1, state, value], [2, 1, 0, 'apple']]]] })
  await test('Range("A1").Value = "apple"\n' + read, 'MacroUnsupportedError (search format', { active: 65536 })
  await test('Range("H1").Value = 1\n' + locate + '.ClearContents', 'MacroProtectionError (read-only cell',
    { workbook: [['Data', [[1, 1, 1, 'apple']]]] })
  await test(read.replace('A1:A2', 'A2'), 'MacroUnsupportedError (search range', words)
  await test(read.replace('Range("A2")', 'Range("A3")'), 'MacroUnsupportedError (search start', words)
  await test('If False Then\n' + read.replace('xlWhole', 'xlPart') + '\nEnd If', 'MacroUnsupportedError (member', words)
  await test(read, 'MacroProtectionError (cell state', { workbook: [['Data', [[1, 1, 0x80000000, 'apple']]]] })
  await test(read, 'MacroProtectionError (sheet scope', { ...words, active: 0x80000000 })
  // Empty and wildcard searches are refused, not searched literally.
  await test(`Range("H1").Value = Range("A1:C2").${find('""', 'Range("B2")')}.Row`, 'MacroUnsupportedError', grid)
  await test(`Range("H1").Value = Range("A1:A4").${find('"a*e"', 'Range("A4")')}.Row`, 'MacroUnsupportedError', words)

  // A found cell is writable; a missing result dereferenced is a named
  // runtime error.
  await test(`Range("A1:A4").${find('"banana"', 'Range("A4")')}.Value = "ripe"`, edit([0, 2, 0, 'ripe']), words)
  await test(`Range("H1").Value = Range("A1:A4").${find('"zzz"', 'Range("A4")')}.Row`, 'MacroRuntimeError', words)

  // Exactly 4096 searched cells pass; 4097 refuse before any iteration.
  await test(`Range("H1").Value = Range("A1:A4096").${find('"x"', 'Range("A1")')}.Row`,
    edit([0, 0, 7, 4096]), { workbook: [['Data', [[4096, 1, 0, 'x']]]] })
  await test(`Range("H1").Value = Range("A1:A4097").${find('"x"', 'Range("A1")')}.Row`, 'MacroLimitError (search cells',
    { workbook: [['Data', [[4097, 1, 0, 'x']]]] })

  // Rollback: a staged write and message are discarded when the search misses.
  await test(`Range("H1").Value = 99
MsgBox "discard"
Range("H2").Value = Range("A1:A4").${find('"zzz"', 'Range("A4")')}.Row`, 'MacroRuntimeError', words)

  // Refusals: options are explicit, After is a literal single cell on the
  // searched sheet, and End is single-cell only.
  for (const body of [
    'Range("H1").Value = Range("A1:A4").Find("apple").Row',
    'Dim x As String\nx = "A4"\nRange("H1").Value = Range("A1:A4").' + find('"apple"', 'Range(x)') + '.Row',
    'Range("H1").Value = Range("A1:B2").End(xlDown).Row',
  ]) await test(body, 'MacroUnsupportedError', words)
  await test('Range("H1").Value = Range("A1:A4").' + find('"apple"', 'Worksheets("Out").Range("A1")') + '.Row',
    'MacroUnsupportedError', { workbook: [...words.workbook, ['Out', [[1, 1, 0, 7]]]] })
  await test('Dim xlDown As Long', 'MacroUnsupportedError (ambiguous declaration')

  // Named ranges search and navigate like their rectangles; an ASCII
  // search refuses a non-ASCII cell.
  const namedWords = { workbook: words.workbook, named: [[0, 'Words', 1, 1, 4, 1], [0, 'Top', 1, 1, 1, 1]] }
  await test(`Range("H1").Value = Range("Words").${find('"banana"', 'Range("A4")')}.Row`, edit([0, 0, 7, 3]), namedWords)
  await test('Range("H1").Value = Range("Top").End(xlDown).Row', edit([0, 0, 7, 4]), namedWords)
  await test(`Range("H1").Value = Range("A1:A2").${find('"cafe"', 'Range("A2")')}.Row`, 'MacroUnsupportedError',
    { workbook: [['Data', [[1, 1, 0, 'café']]]] })
}
