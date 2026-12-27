// WorksheetFunction.Average, Min, Max and Count in a Sub.
export async function summarySubChecks(check) {
  const cells = (...rows) => rows.flatMap((values, row) =>
    values.flatMap((value, col) => value === undefined ? [] : [[row + 1, col + 1, 0, value]]))
  const book = (...rows) => ({ workbook: [['Data', cells(...rows)]] })
  // Col A: mixed (+, -, 0, numeric text, Boolean, absent A6) -> nums [10, -4, 0], avg 2, min -4, max 10, count 3.
  // Col B: all-negative + text + Boolean -> nums [-12, -4.5, -19.5], avg -12, min -19.5, max -4.5, count 3.
  // Col C: all-positive + empty text + null -> nums [20, 4, 12], avg 12, min 4, max 20, count 3.
  // Col D: no numbers (text, numeric text, Booleans, empty text, absent D6).
  const rows = [
    [10, -12, 20, 'SKU-1'],
    [-4, -4.5, '', '99'],
    [0, 'note', 4, true],
    ['10', false, null, false],
    [true, -19.5, 12, ''],
  ]
  const grid = {
    workbook: [
      ['Data', cells(...rows)],
      ['Other', cells([100, 'skip'], [true, 200])],
    ],
  }
  const run = (body, expected, options = grid) => check('Sub Main()\n' + body + '\nEnd Sub', expected, options)
  const edit = (...changes) => ({ messages: [], value: null, changes })
  const found = value => edit([0, 0, 7, value])
  const dest = 'Range("H1").Value2 = '
  const call = (text, root = 'WorksheetFunction') => dest + root + '.' + text
  const A = 'Range("A1:A6")', B = 'Range("B1:B6")', C = 'Range("C1:C5")', D = 'Range("D1:D6")'
  const member = 'MacroUnsupportedError (member'
  const dateErr = 'MacroUnsupportedError (summary date'
  const unavail = 'MacroUnsupportedError (unavailable cell'
  const limitErr = 'MacroLimitError (range elements'
  const overflow = 'MacroRuntimeError (overflow'
  const divZero = 'MacroRuntimeError (division by zero'

  // Both WorksheetFunction and Application.WorksheetFunction roots for all four functions.
  for (const root of ['WorksheetFunction', 'Application.WorksheetFunction']) {
    await run(call(`Average(${A})`, root), found(2))
    await run(call(`Min(${A})`, root), found(-4))
    await run(call(`Max(${A})`, root), found(10))
    await run(call(`Count(${A})`, root), found(3))
  }

  // Credits (all negative), positive-only, numeric zeros, sparse/text/Boolean skipping and cleared cells.
  await run(call(`Average(${B})`), found(-12))
  await run(call(`Min(${B})`), found(-19.5))
  await run(call(`Max(${B})`), found(-4.5))
  await run(call(`Count(${B})`), found(3))
  await run(call(`Average(${C})`), found(12))
  await run(call(`Min(${C})`), found(4))
  await run(call(`Max(${C})`), found(20))
  await run(call(`Count(${C})`), found(3))
  const zeros = book([0], ['0'], [false], [0])
  await run(call('Count(Range("A1:A4"))'), found(2), zeros)
  await run(call('Average(Range("A1:A4"))'), found(0), zeros)
  await run(call('Min(Range("A1:A4"))'), found(0), zeros)
  await run(call('Max(Range("A1:A4"))'), found(0), zeros)
  await run(call('Min(Range("A1:C1"))'), found(0), book([5, 0, 15]))
  await run(call('Max(Range("A1:C1"))'), found(0), book([-5, 0, -15]))
  await run('Range("A1").ClearContents\n' + call('Count(Range("A1:A3"))'), edit([0, 0, 0, null], [0, 0, 7, 2]))
  await run('Range("A1").ClearContents\n' + call('Average(Range("A1:A3"))'), edit([0, 0, 0, null], [0, 0, 7, -2]))

  // Saved text is skipped, but Excel could coerce text entered by a Sub.
  const written = { workbook: [['Data', [[1, 1, 16, '7'], [2, 1, 0, 1]]]] }
  const textError = 'MacroUnsupportedError (summary text'
  for (const fn of ['Average', 'Min', 'Max', 'Count']) {
    const summary = call(fn + '(Range("A1:A2"))')
    await run('Range("A1").Value = "7"\nMsgBox "discard"\n' + summary, textError)
    await run(summary, textError, written)
  }
  await run(call('Count(Range("A1:A2"))'), found(1), book(['7'], [1]))
  await run('Range("A1").Value = 7\n' + call('Average(Range("A1:A2"))'), edit([0, 0, 0, 7], [0, 0, 7, 4]), written)
  await run('Range("A1").ClearContents\n' + call('Count(Range("A1:A2"))'), edit([0, 0, 0, null], [0, 0, 7, 1]), written)
  for (const [state, value] of [[16, 7], [17, '7'], [18, '7'], [32, '7']])
    await run(call('Count(Range("A1:A2"))'), 'MacroProtectionError (cell state', { workbook: [['Data', [[1, 1, state, value]]]] })

  // No numbers: Min/Max/Count yield 0; Average fails with division by zero and rolls back staged effects.
  for (const ref of [D, 'Range("F1:G3")']) {
    await run(call(`Count(${ref})`), found(0))
    await run(call(`Min(${ref})`), found(0))
    await run(call(`Max(${ref})`), found(0))
    await run(call(`Average(${ref})`), divZero)
  }
  await run('Range("E1").Value = 99\nMsgBox "discard"\n' + call(`Average(${D})`), divZero)

  // Overlapping ranges count shared cells twice; mixed shapes and multiple sheets combine in argument/row-major order.
  await run(call('Count(Range("A1:A2"), Range("A2:A3"))'), found(4))
  await run(call('Average(Range("A1:A2"), Range("A2:A3"))'), found(0.5))
  await run(call('Min(Range("A1:A2"), Range("A2:A3"))'), found(-4))
  await run(call('Max(Range("A1:A2"), Range("A2:A3"))'), found(10))
  const mixedArgs = 'Range("A1:A3"), Cells(5, 3), Range("D1:D5"), Worksheets("Other").Range("A1:B2")'
  await run(call(`Average(${mixedArgs})`), found(53))
  await run(call(`Count(${mixedArgs})`), found(6))
  await run(call(`Min(${mixedArgs})`), found(-4))
  await run(call(`Max(${mixedArgs})`), found(200))
  await run(call('Average(Range("A1:C2"))'), found(1.9))
  await run(call('Count(Range("A1:C2"))'), found(5))

  // Maximum 30 ranges succeeds; 31 ranges fails bind.
  const repeat = n => Array(n).fill('Range("A1:A2")').join(', ')
  const pair = book([2], [6])
  await run(call(`Count(${repeat(30)})`), found(60), pair)
  await run(call(`Average(${repeat(30)})`), found(4), pair)
  await run(call(`Min(${repeat(30)})`), found(2), pair)
  await run(call(`Max(${repeat(30)})`), found(6), pair)
  for (const fn of ['Average', 'Min', 'Max', 'Count'])
    await run(call(`${fn}(${repeat(31)})`), member, pair)

  // Double returns (including Count, and values beyond 32-bit Long).
  await run(`Dim d As Double\nd = WorksheetFunction.Average(${A}) + WorksheetFunction.Min(${A}) + WorksheetFunction.Max(${A}) + WorksheetFunction.Count(${A})\n${dest}d`, found(11))
  await run('Dim r As Long\nr = WorksheetFunction.Count(Range("A1:A3"))', 'MacroUnsupportedError (implicit conversion')
  const big = book([4000000000], [6000000000])
  await run(call('Average(Range("A1:A2"))'), found(5000000000), big)
  await run(call('Min(Range("A1:A2"))'), found(4000000000), big)
  await run(call('Max(Range("A1:A2"))'), found(6000000000), big)

  // UsedRange, CurrentRegion, Offset/Resize, nested With, table DataBodyRange, helper mutations and nested calls.
  const rect2d = book([10, 'skip'], [true, 30])
  await run(call('Average(ActiveSheet.UsedRange)'), found(20), rect2d)
  await run(call('Count(Range("A1").CurrentRegion)'), found(2), rect2d)
  await run(call('Min(ActiveSheet.UsedRange)'), found(10), rect2d)
  await run(call('Max(ActiveSheet.UsedRange)'), found(30), rect2d)
  await run(call('Average(Range("A1").Resize(3, 1), Range("A1:A3").Offset(0, 2))'), found(6))
  await run('With Worksheets("Other")\nWith .Range("A1:B2")\n' +
    call('Average(.Offset(0, 0), Worksheets("Data").Range("A1:A3"))') + '\nEnd With\nEnd With', found(61.2))
  await run('With Worksheets("Data")\nWith .Range("B1:B5")\n' +
    call('Max(.Offset(0, 0))') + '\nEnd With\nEnd With', found(-4.5))
  const tableBook = {
    workbook: [['Data', [
      [1, 1, 1, 'Score'], [1, 2, 1, 'Bonus'],
      [2, 1, 0, 10], [2, 2, 0, 'na'],
      [3, 1, 0, 'skip'], [3, 2, 0, 20],
      [4, 1, 0, 30], [4, 2, 0, 0],
    ]]],
    tables: [[0, 'Scores', 1, 1, 4, 2, ['Score', 'Bonus']]],
  }
  const col = name => `ActiveSheet.ListObjects("Scores").ListColumns("${name}").DataBodyRange`
  await run(call(`Average(${col('Score')}, ${col('Bonus')})`), found(15), tableBook)
  await run(call(`Count(${col('Score')}, ${col('Bonus')})`), found(4), tableBook)
  await run(call(`Min(${col('Score')}, ${col('Bonus')})`), found(0), tableBook)
  await run(call(`Max(${col('Score')}, ${col('Bonus')})`), found(30), tableBook)
  await check('Sub Main()\n' + call('Average(Range("A1:A2"), Range("C1").Resize(RowsCount(), 1))') + '\nEnd Sub\n' +
    'Function RowsCount() As Long\nRange("A1").Value = 20\nRowsCount = 3\nEnd Function',
    edit([0, 0, 0, 20], [0, 0, 7, 10]), grid)
  await run(call('Round(WorksheetFunction.Average(Range("B1:B2")), 1)'), found(-8.3))

  // Per-range 1024-cell limit succeeds (single and multi-range); 1025 fails with range elements.
  const full = book(...Array.from({ length: 1024 }, (_, i) => [i + 1]))
  await run(call('Count(Range("A1:A1024"))'), found(1024), full)
  await run(call('Average(Range("A1:A1024"))'), found(512.5), full)
  await run(call('Min(Range("A1:A1024"))'), found(1), full)
  await run(call('Max(Range("A1:A1024"))'), found(1024), full)
  const twoFull = book(...Array.from({ length: 1024 }, () => [1, 3]))
  await run(call('Count(Range("A1:A1024"), Range("B1:B1024"))'), found(2048), twoFull)
  await run(call('Average(Range("A1:A1024"), Range("B1:B1024"))'), found(2), twoFull)
  for (const fn of ['Average', 'Min', 'Max', 'Count']) {
    await run(call(`${fn}(Range("A1:A1025"))`), limitErr)
    await run(call(`${fn}(Range("A1:A2"), Range("B1:B1025"))`), limitErr)
  }

  // Average overflow (with rollback); Min/Max/Count do not sum so 1e308 succeeds.
  const huge = book([1e308], [1e308])
  await run(call('Average(Range("A1:A2"))'), overflow, huge)
  await run('Range("E1").Value = 1\nMsgBox "discard"\n' + call('Average(Range("A1:A2"))'), overflow, huge)
  await run(call('Min(Range("A1:A2"))'), found(1e308), huge)
  await run(call('Max(Range("A1:A2"))'), found(1e308), huge)
  await run(call('Count(Range("A1:A2"))'), found(2), huge)

  // Date-formatted cells (even holding text) and unavailable cells are refused in any argument, with rollback.
  for (const fn of ['Average', 'Min', 'Max', 'Count']) {
    for (const [state, value, reason] of [[4, 1, dateErr], [4, 'text', dateErr], [2, null, unavail]]) {
      await run(call(`${fn}(Range("A1:A2"))`), reason, { workbook: [['Data', [[1, 1, 0, 10], [2, 1, state, value]]]] })
      await run(call(`${fn}(Range("A1:A1"), Range("B1:B1"))`), reason, { workbook: [['Data', [[1, 1, 0, 10], [1, 2, state, value]]]] })
    }
  }
  await run('Range("E1").Value = 1\nMsgBox "discard"\n' + call('Count(Range("A1:A2"))'),
    dateErr, { workbook: [['Data', [[1, 1, 0, 10], [2, 1, 4, 1]]]] })

  // Wrong arity, scalars, wrong roots, dead-branch fake ranges, step-name shadowing and pure-UDF refusal.
  for (const fn of ['Average', 'Min', 'Max', 'Count']) {
    for (const text of [
      `${fn}()`, `${fn}(1)`, `${fn}(1, 2)`, `${fn}("A1:A3")`, `${fn}(Range("A1").Value)`,
      `${fn}(Range("A1:A3"), 0)`, `${fn}(Range("A1:A3").Rows.Count)`, `${fn}(Worksheets("Data"))`,
    ]) await run('If False Then\n' + call(text) + '\nEnd If', member)
    await run('If False Then\n' + call(`${fn}(Range("A1:A3"))`, 'Application') + '\nEnd If', member)
    await run('If False Then\n' + call(`${fn}(Range("A1:A3"))`, 'Other.WorksheetFunction') + '\nEnd If', member)
    for (const name of ['Offset', 'Resize', 'DataBodyRange']) {
      await check(`Sub Main()\n${call(`${fn}(${name}(1))`)}\nEnd Sub\nFunction ${name}(ByVal n As Long) As Double\n${name} = n\nEnd Function`, member, grid)
      await run(`Dim ${name}(1 To 2) As Double\nIf False Then\n${call(`${fn}(${name}(1))`)}\nEnd If`, member)
      await run(`Dim ${name} As Double\nIf False Then\n${call(`${fn}(${name})`)}\nEnd If`, member)
    }
    await check(`Function Main() As Double\nMain = WorksheetFunction.${fn}(Range("A1:A3"))\nEnd Function`,
      'MacroUnsupportedError (unbound member', { pure: true })
  }
}
