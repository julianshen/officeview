// SUM and SUMPRODUCT (including weighted averages) in a Sub.
export async function productSubChecks(check) {
  const cells = (...rows) => rows.flatMap((values, row) => values.map((value, col) => [row + 1, col + 1, 0, value]))
  const book = (...rows) => ({ workbook: [['Data', cells(...rows)]] })
  // Col A: weights (sum 10), Col B: values (sum 126), Col C: fractional weights (sum 8), Col D: zero-sum weights (sum 0).
  const rows = [
    [2, 10, 0.5, 1],
    [3, 20, 1.5, -2],
    [5, -4, 2, 1],
    [0, 100, 4, 0],
  ]
  const grid = {
    workbook: [
      ['Data', cells(...rows)],
      ['Other', cells([10, 3], [20, 5])],
    ],
  }
  const run = (body, expected, options = grid) => check('Sub Main()\n' + body + '\nEnd Sub', expected, options)
  const edit = (...changes) => ({ messages: [], value: null, changes })
  const found = value => edit([0, 0, 5, value])
  const dest = 'Range("F1").Value2 = '
  const call = (text, root = 'WorksheetFunction') => dest + root + '.' + text
  const A = 'Range("A1:A4")', B = 'Range("B1:B4")', C = 'Range("C1:C4")', D = 'Range("D1:D4")'
  const member = 'MacroUnsupportedError (member'
  const shape = 'MacroUnsupportedError (product shape'
  const numErr = 'MacroUnsupportedError (expected number'
  const dateErr = 'MacroUnsupportedError (product date'
  const unavail = 'MacroUnsupportedError (unavailable cell'
  const limitErr = 'MacroLimitError (range elements'
  const overflow = 'MacroRuntimeError (overflow'
  const divZero = 'MacroRuntimeError (division by zero'

  // Both WorksheetFunction and Application.WorksheetFunction roots for Sum and SumProduct.
  for (const root of ['WorksheetFunction', 'Application.WorksheetFunction']) {
    await run(call(`Sum(${A})`, root), found(10))
    await run(call(`Sum(${B})`, root), found(126))
    await run(call(`SumProduct(${A}, ${B})`, root), found(60))
    await run(call(`SumProduct(${A}, ${B}, ${C})`, root), found(60))
    await run(call(`SumProduct(${A}, ${B}, ${C}, ${D})`, root), found(-210))
  }

  // Weighted averages and Double return (values beyond 32-bit Long range).
  await run(dest + `WorksheetFunction.SumProduct(${A}, ${B}) / WorksheetFunction.Sum(${A})`, found(6))
  await run(dest + `Application.WorksheetFunction.SumProduct(${C}, ${B}) / Application.WorksheetFunction.Sum(${C})`, found(53.375))
  await run(`Dim d As Double\nd = WorksheetFunction.Sum(${A}) + WorksheetFunction.SumProduct(${A}, ${B})\n${dest}d`, found(70))
  await run(call('Sum(Range("A1:A2"))'), found(4000000000), book([2000000000], [2000000000]))
  await run(call('SumProduct(Range("A1:A2"), Range("B1:B2"))'), found(10000000000), book([1000000, 5000], [1000000, 5000]))

  // Zero total weights fail with ordinary division by zero and roll back staged writes and messages.
  await run(dest + `WorksheetFunction.SumProduct(${D}, ${B}) / WorksheetFunction.Sum(${D})`, divZero)
  await run('Range("E1").Value = 99\nMsgBox "discard"\n' +
    dest + `WorksheetFunction.SumProduct(${D}, ${B}) / WorksheetFunction.Sum(${D})`, divZero)
  await run(dest + 'WorksheetFunction.SumProduct(Range("A1:A2"), Range("B1:B2")) / WorksheetFunction.Sum(Range("A1:A2"))',
    divZero, book([0, 10], [0, 20]))

  // Maximum 30 ranges succeeds for SumProduct; 31 ranges and 1-range SumProduct fail bind in a Sub.
  const args = n => Array(n).fill('Range("A1:A2")').join(', ')
  await run(call(`SumProduct(${args(30)})`), found(1073741825), book([1], [2]))
  await run(call(`SumProduct(${args(31)})`), member, book([1], [2]))
  await run(call(`SumProduct(${A})`), member)

  // Geometry: 1x1 Cells, horizontal 1D, 2D rectangles, UsedRange, CurrentRegion, cross-sheet, With, Offset/Resize, End and tables.
  await run(call('Sum(Cells(1, 2))'), found(10))
  await run(call('SumProduct(Cells(1, 1), Cells(1, 2))'), found(20))
  await run(call('Sum(Range("A1:D1"))'), found(13.5))
  await run(call('SumProduct(Range("A1:D1"), Range("A2:D2"))'), found(204.75))
  await run(call('Sum(Range("A1:B2"))'), found(35))
  await run(call('SumProduct(Range("A1:B2"), Range("C1:D2"))'), found(-24.5))
  await run(call('Sum(ActiveSheet.UsedRange)'), found(20), book([2, 4], [6, 8]))
  await run(call('SumProduct(ActiveSheet.UsedRange, Range("A1").CurrentRegion)'), found(120), book([2, 4], [6, 8]))
  await run(call('Sum(Worksheets("Other").Range("A1:A2"))'), found(30))
  await run(call('SumProduct(Worksheets("Other").Range("A1:A2"), Range("A1:A2"))'), found(80))
  await run(call('SumProduct(Range("A1:A2"), Worksheets("Other").Range("B1:B2"))'), found(21))
  await run('With Worksheets("Other")\n' + dest + 'WorksheetFunction.SumProduct(.Range("A1:A2"), .Range("B1:B2")) / WorksheetFunction.Sum(.Range("B1:B2"))\nEnd With', found(16.25))
  await run(call('SumProduct(Range("A1").Resize(4, 1), Range("A1:A4").Offset(0, 1))'), found(60))
  await run('With Range("A1")\n' + call('Sum(.Resize(4, 1))') + '\nEnd With', found(10))
  await run(call('Sum(Range("A1").End(xlDown).Resize(1, 3))'), found(104))
  const tableBook = {
    workbook: [['Data', [
      [1, 1, 1, 'Weight'], [1, 2, 1, 'Rate'],
      [2, 1, 0, 2], [2, 2, 0, 10],
      [3, 1, 0, 3], [3, 2, 0, 20],
      [4, 1, 0, 5], [4, 2, 0, 12],
    ]]],
    tables: [[0, 'Lots', 1, 1, 4, 2, ['Weight', 'Rate']]],
  }
  const col = name => `ActiveSheet.ListObjects("Lots").ListColumns("${name}").DataBodyRange`
  await run(dest + `WorksheetFunction.SumProduct(${col('Weight')}, ${col('Rate')}) / WorksheetFunction.Sum(${col('Weight')})`, found(14), tableBook)

  // Earlier writes, nested calls and helper mutations before read.
  await run('Range("A1").Value = 12\n' + dest + `WorksheetFunction.SumProduct(${A}, ${B}) / WorksheetFunction.Sum(${A})`,
    edit([0, 0, 0, 12], [0, 0, 5, 8]))
  await run(dest + `WorksheetFunction.SumProduct(${A}, ${B}) / WorksheetFunction.Sum(Range("A1").Resize(WorksheetFunction.CountIf(${A}, ">=0"), 1))`, found(6))
  await check('Sub Main()\n' + call('SumProduct(Range("A1:A2"), Range("B1").Resize(RowsCount(), 1))') + '\nEnd Sub\n' +
    'Function RowsCount() As Long\nRange("A1").Value = 5\nRowsCount = 2\nEnd Function', edit([0, 0, 0, 5], [0, 0, 5, 110]), grid)

  // Full 1024-cell rectangles succeed; 1025 cells fail with range elements.
  const fullSum = book(...Array.from({ length: 1024 }, (_, i) => [i + 1]))
  await run(call('Sum(Range("A1:A1024"))'), found(524800), fullSum)
  const fullProd = book(...Array.from({ length: 1024 }, (_, i) => [1, i + 1]))
  await run(call('SumProduct(Range("A1:A1024"), Range("B1:B1024"))'), found(524800), fullProd)
  await run(call('Sum(Range("A1:A1025"))'), limitErr)
  await run(call('SumProduct(Range("A1:A1025"), Range("B1:B1025"))'), limitErr)

  // Equal shape is required (including same-area 4x1 vs 1x4 and 2x2 vs 1x4).
  for (const text of [
    `SumProduct(${A}, Range("B1:B3"))`,
    `SumProduct(${A}, Range("A1:D1"))`,
    'SumProduct(Range("A1:B2"), Range("A1:D1"))',
    `SumProduct(${A}, ${B}, Range("C1:C3"))`,
  ]) await run(call(text), shape)

  // Every cell is validated (no text, Boolean, blank, date or unavailable), even when multiplied by 0.
  for (const bad of ['note', true]) {
    await run(call('Sum(Range("A1:A2"))'), numErr, book([0], [bad]))
    await run(call('SumProduct(Range("A1:A2"), Range("B1:B2"))'), numErr, book([0, bad], [1, 2]))
  }
  await run(call('Sum(Range("A1:A2"))'), numErr, book([0]))
  await run(call('SumProduct(Range("A1:A2"), Range("B1:B2"))'), numErr, book([0], [1, 2]))
  for (const [state, value, reason] of [[4, 1, dateErr], [2, null, unavail]]) {
    await run(call('Sum(Range("A1:A2"))'), reason, { workbook: [['Data', [[1, 1, 0, 0], [2, 1, state, value]]]] })
    await run(call('SumProduct(Range("A1:A2"), Range("B1:B2"))'), reason,
      { workbook: [['Data', [[1, 1, 0, 0], [1, 2, state, value], [2, 1, 0, 1], [2, 2, 0, 2]]]] })
    await run(call('SumProduct(Range("A1:A2"), Range("B1:B2"))'), reason,
      { workbook: [['Data', [[1, 1, state, value], [1, 2, 0, 0], [2, 1, 0, 1], [2, 2, 0, 2]]]] })
  }

  // Overflow on element product or running sum, with rollback of staged writes and messages.
  await run(call('SumProduct(Range("A1:A2"), Range("B1:B2"))'), overflow, book([1e200, 1e200], [1, 1]))
  await run(call('SumProduct(Range("A1:A2"), Range("B1:B2"))'), overflow, book([1e308, 1], [1e308, 1]))
  await run(call('Sum(Range("A1:A2"))'), overflow, book([1e308], [1e308]))
  await run('Range("E1").Value = 1\nMsgBox "discard"\n' + call('Sum(Range("A1:A2"))'), overflow, book([1e308], [1e308]))

  // Arity, non-range operands, wrong root, dead code, step-name shadowing and pure-UDF refusal.
  for (const text of [
    'Sum()', `Sum(${A}, ${B})`, 'Sum(1)', 'Sum("A1:A4")', 'Sum(Range("A1").Value)',
    'Sum(Worksheets("Data"))', `Sum(${A}.Rows.Count)`,
    'SumProduct()', `SumProduct(${A})`, `SumProduct(${args(31)})`,
    `SumProduct(${A}, 1)`, `SumProduct(1, ${B})`, `SumProduct(${A}, Range("B1").Value)`, `SumProduct(${A}, "B1:B4")`,
  ]) await run('If False Then\n' + call(text) + '\nEnd If', member)
  for (const text of [`Sum(${A})`, `SumProduct(${A}, ${B})`])
    await run('If False Then\n' + call(text, 'Application') + '\nEnd If', member)
  for (const name of ['Offset', 'Resize', 'DataBodyRange']) {
    for (const text of [`Sum(${name}(1))`, `SumProduct(${name}(1), ${B})`, `SumProduct(${A}, ${name}(1))`]) {
      await check(`Sub Main()\n${call(text)}\nEnd Sub\nFunction ${name}(ByVal n As Long) As Double\n${name} = n\nEnd Function`, member, grid)
      await run(`Dim ${name}(1 To 2) As Double\nIf False Then\n${call(text)}\nEnd If`, member)
    }
  }
  for (const text of [`Sum(${A})`, `SumProduct(${A}, ${B})`])
    await check(`Function Main() As Double\nMain = WorksheetFunction.${text}\nEnd Function`,
      'MacroUnsupportedError (unbound member', { pure: true })
}
