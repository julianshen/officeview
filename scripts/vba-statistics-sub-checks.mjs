// AVERAGEIF, AVERAGEIFS, MINIFS and MAXIFS in a Sub.
export async function statisticsSubChecks(check) {
  const cells = (...rows) => rows.flatMap((values, row) => values.map((value, col) => [row + 1, col + 1, 0, value]))
  const book = (...rows) => ({ workbook: [['Data', cells(...rows)]] })
  // Region, amount (mixed sign), quantity (positive), delta (all negative). F1 receives results.
  const rows = [
    ['East', 10, 1, -12],
    ['west', 20, 2, -4.5],
    ['EAST', -5.5, 3, -20],
    ['North', 0, 4, -1],
    ['West', 40, 5, -8],
  ]
  const grid = { workbook: [['Data', cells(...rows)], ['Other', cells([7, 100], [8, 200])]] }
  const run = (body, expected, options = grid) => check('Sub Main()\n' + body + '\nEnd Sub', expected, options)
  const edit = (...changes) => ({ messages: [], value: null, changes })
  const found = value => edit([0, 0, 5, value])
  const dest = 'Range("F1").Value2 = '
  const call = (text, root = 'WorksheetFunction') => dest + root + '.' + text
  const A = 'Range("A1:A5")', B = 'Range("B1:B5")', C = 'Range("C1:C5")', D = 'Range("D1:D5")'
  const type = 'MacroUnsupportedError (aggregate type'
  const criterion = 'MacroUnsupportedError (aggregate criterion'
  const shape = 'MacroUnsupportedError (aggregate shape'
  const member = 'MacroUnsupportedError (member'
  const divZero = 'MacroRuntimeError (division by zero'

  // Both WorksheetFunction and Application.WorksheetFunction roots for all four forms.
  for (const root of ['WorksheetFunction', 'Application.WorksheetFunction']) {
    await run(call(`AverageIf(${A}, "east", ${B})`, root), found(2.25))
    await run(call(`AverageIfs(${B}, ${A}, "west", ${C}, ">1")`, root), found(30))
    await run(call(`MinIfs(${D}, ${A}, "east")`, root), found(-20))
    await run(call(`MaxIfs(${D}, ${A}, "east")`, root), found(-12))
  }

  // Two-argument AverageIf averages matching cells in its own numeric range.
  for (const [text, expected] of [
    ['">=20"', 30], ['"<=10"', 1.5], ['"<>20"', 11.125], ['"=20"', 20], ['"<0"', -5.5], ['0', 0], ['-5.5', -5.5],
  ]) await run(call(`AverageIf(${B}, ${text})`), found(expected))
  await run(call(`AverageIf(${A}, "WEST", ${B})`), found(30))
  await run(call(`AverageIfs(${B}, ${A}, "<>East", ${C}, ">=2")`), found(20))
  await run(call(`AverageIfs(${D}, ${A}, "east")`), found(-16))

  // MinIfs and MaxIfs across negative-only, positive-only, mixed-sign and zero matches.
  await run(call(`MaxIfs(${D}, ${A}, "west")`), found(-4.5))
  await run(call(`MinIfs(${D}, ${A}, "west")`), found(-8))
  await run(call(`MaxIfs(${D}, ${C}, ">=2", ${C}, "<=4")`), found(-1))
  await run(call(`MinIfs(${D}, ${C}, ">=2", ${C}, "<=4")`), found(-20))
  await run(call(`MinIfs(${B}, ${B}, ">0")`), found(10))
  await run(call(`MaxIfs(${B}, ${B}, ">0")`), found(40))
  await run(call(`MinIfs(${B}, ${A}, "west")`), found(20))
  await run(call(`MaxIfs(${B}, ${A}, "east")`), found(10))
  await run(call(`MinIfs(${B}, ${A}, "east")`), found(-5.5))
  await run(call(`MinIfs(${B}, ${A}, "<>east", ${C}, "<=4")`), found(0))
  await run(call(`MinIfs(${B}, ${A}, "North")`), found(0))
  await run(call(`MaxIfs(${B}, ${A}, "North")`), found(0))

  // No matches: MinIfs and MaxIfs yield 0; AverageIf and AverageIfs fail with division by zero.
  await run(call(`MinIfs(${D}, ${A}, "none")`), found(0))
  await run(call(`MaxIfs(${D}, ${A}, "none")`), found(0))
  await run(call(`MinIfs(${B}, ${A}, "east", ${C}, ">10")`), found(0))
  await run(call(`MaxIfs(${B}, ${A}, "east", ${C}, ">10")`), found(0))
  await run(call(`AverageIf(${A}, "none", ${B})`), divZero)
  await run(call(`AverageIf(${B}, ">100")`), divZero)
  await run(call(`AverageIfs(${B}, ${A}, "east", ${C}, ">10")`), divZero)
  // No-match runtime error rolls back staged cell writes and messages.
  await run('Range("E1").Value = 999\nMsgBox "discard"\n' + call(`AverageIf(${A}, "none", ${B})`), divZero)
  await run('Range("E1").Value = 999\nMsgBox "discard"\n' + call(`AverageIfs(${B}, ${A}, "east", ${C}, ">10")`), divZero)

  // Eight pairs is the most for AverageIfs, MinIfs and MaxIfs.
  const pairs = n => Array(n).fill(`${A}, "east"`).join(', ')
  await run(call(`AverageIfs(${B}, ${pairs(8)})`), found(2.25))
  await run(call(`MinIfs(${D}, ${pairs(8)})`), found(-20))
  await run(call(`MaxIfs(${D}, ${pairs(8)})`), found(-12))
  for (const fn of ['AverageIfs', 'MinIfs', 'MaxIfs']) await run(call(`${fn}(${B}, ${pairs(9)})`), member)

  // Cross-sheet, Offset/Resize, 1x1 Cells, horizontal 1D, 2D rectangles, With, End and tables.
  await run(call('AverageIf(Worksheets("Other").Range("A1:A2"), ">7", Range("B1:B2"))'), found(20))
  await run(call('MaxIfs(Worksheets("Other").Range("B1:B2"), Range("C1:C2"), ">=1")'), found(200))
  await run(call('MinIfs(Worksheets("Other").Range("B1:B2"), Range("C1:C2"), ">=1")'), found(100))
  await run(call('AverageIfs(Range("B1").Resize(5, 1), Range("B1:B5").Offset(0, -1), "west", Range("C1:C5"), ">0")'), found(30))
  await run(call('AverageIf(Cells(2, 1), "west", Cells(2, 2))'), found(20))
  await run(call('MinIfs(Cells(2, 4), Cells(2, 1), "west")'), found(-4.5))
  await run(call('MaxIfs(Cells(2, 4), Cells(2, 1), "west")'), found(-4.5))
  await run(call('AverageIf(Range("B1:C1"), ">=1")'), found(5.5))
  await run('With Worksheets("Other")\n' + call('AverageIf(.Range("A1:A2"), ">=7", .Range("B1:B2"))') + '\nEnd With', found(150))
  await run('With Range("A1")\n' + call('MaxIfs(Range("D1:D5"), .Resize(5, 1), "east")') + '\nEnd With', found(-12))
  await run(call('AverageIf(Range("B1").End(xlDown).Resize(1, 2), ">0")'), found(22.5))
  await run(call('AverageIf(ActiveSheet.UsedRange, ">=20")'), found(30), book([10, 20], [30, 40]))
  await run(call('MinIfs(Range("A1").CurrentRegion, Range("A1").CurrentRegion, ">=20")'), found(20), book([10, 20], [30, 40]))
  await run(call('MaxIfs(ActiveSheet.UsedRange, ActiveSheet.UsedRange, "<0")'), found(-2), book([-10, -2], [-30, -5]))
  await run(call('MinIfs(ActiveSheet.UsedRange, ActiveSheet.UsedRange, "<0")'), found(-30), book([-10, -2], [-30, -5]))
  const tableBook = {
    workbook: [['Data', [
      [1, 1, 1, 'Region'], [1, 2, 1, 'Amount'], [1, 3, 1, 'Delta'],
      [2, 1, 0, 'East'], [2, 2, 0, 10], [2, 3, 0, -12],
      [3, 1, 0, 'West'], [3, 2, 0, 30], [3, 3, 0, -4],
      [4, 1, 0, 'east'], [4, 2, 0, 20], [4, 3, 0, -8],
    ]]],
    tables: [[0, 'Orders', 1, 1, 4, 3, ['Region', 'Amount', 'Delta']]],
  }
  const col = name => `ActiveSheet.ListObjects("Orders").ListColumns("${name}").DataBodyRange`
  await run(call(`AverageIf(${col('Region')}, "east", ${col('Amount')})`), found(15), tableBook)
  await run(call(`MinIfs(${col('Delta')}, ${col('Region')}, "east")`), found(-12), tableBook)
  await run(call(`MaxIfs(${col('Delta')}, ${col('Region')}, "east")`), found(-8), tableBook)

  // Expressions, helper writes before read, nested calls, Long assignment and repeated loop scratch reset.
  await run('Dim k As String\nk = "ea" & "st"\n' + call(`AverageIf(${A}, k, ${B})`), found(2.25))
  await run(call(`MaxIfs(${D}, ${A}, Range("A2").Value)`), found(-4.5))
  await run(call(`MinIfs(${B}, ${C}, ">" & "2")`), found(-5.5))
  await check('Sub Main()\n' + call(`AverageIf(${A}, Key(), ${B})`) + '\nEnd Sub\n' +
    'Function Key() As String\nRange("B1").Value = 25.5\nKey = "east"\nEnd Function', edit([0, 0, 1, 25.5], [0, 0, 5, 10]), grid)
  await check('Sub Main()\n' + call(`MaxIfs(${B}, ${A}, Key())`) + '\nEnd Sub\n' +
    'Function Key() As String\nRange("B1").Value = 25.5\nKey = "east"\nEnd Function', edit([0, 0, 1, 25.5], [0, 0, 5, 25.5]), grid)
  await run(call(`AverageIfs(${B}, ${D}, WorksheetFunction.MaxIfs(${D}, ${A}, "west"))`), found(20))
  await run(call(`AverageIf(${B}, WorksheetFunction.MinIfs(${B}, ${A}, "west"))`), found(20))
  await run(call(`MaxIfs(${B}, ${C}, WorksheetFunction.CountIf(${A}, "west"))`), found(20))
  await run(call(`MinIfs(${D}, ${B}, WorksheetFunction.AverageIf(${A}, "west", ${B}) - 10)`), found(-4.5))
  await run(`Dim r As Long\nr = WorksheetFunction.MaxIfs(${D}, ${A}, "east")\n${dest}r`, found(-12))
  await run(`Dim r As Long\nr = WorksheetFunction.MinIfs(${D}, ${A}, "none")\n${dest}r`, found(0))
  await run(`Dim i As Long
Dim s As Double
For i = 1 To 2
If i = 1 Then
s = s + WorksheetFunction.AverageIf(${C}, ">3", ${B}) + WorksheetFunction.MaxIfs(${D}, ${C}, ">3")
Else
s = s + WorksheetFunction.AverageIf(${C}, "<=2", ${B}) + WorksheetFunction.MinIfs(${D}, ${C}, "<=2")
End If
Next i
${dest}s`, found(22))

  // Overflow on AverageIf/AverageIfs summation; MinIfs/MaxIfs do not sum so 1e308 succeeds.
  await run(call('AverageIf(Range("A1:A2"), 1, Range("B1:B2"))'), 'MacroRuntimeError (overflow', book([1, 1e308], [1, 1e308]))
  await run(call('AverageIfs(Range("B1:B2"), Range("A1:A2"), 1)'), 'MacroRuntimeError (overflow', book([1, 1e308], [1, 1e308]))
  await run(call('MinIfs(Range("B1:B2"), Range("A1:A2"), 1)'), found(1e308), book([1, 1e308], [1, 1e308]))
  await run(call('MaxIfs(Range("B1:B2"), Range("A1:A2"), 1)'), found(1e308), book([1, 1e308], [1, 1e308]))

  // Shapes must match exactly and stay within 1,024 cells per range.
  for (const text of [
    `AverageIf(${A}, "east", Range("B1"))`,
    `AverageIf(${A}, "east", Range("B1:F1"))`,
    `AverageIfs(${B}, ${A}, "east", Range("C1:C4"), 1)`,
    `MinIfs(${B}, Range("A1:A4"), "east")`,
    `MaxIfs(Range("B1:F1"), ${A}, "east")`,
  ]) await run(call(text), shape)
  for (const text of [
    'AverageIf(Range("A1:A1025"), ">0")',
    'AverageIfs(Range("B1:B1025"), Range("A1:A1025"), "east")',
    'MinIfs(Range("B1:B1025"), Range("A1:A1025"), "east")',
    'MaxIfs(Range("B1:B1025"), Range("A1:A1025"), "east")',
  ]) await run(call(text), 'MacroLimitError (range elements')

  // Every cell is validated even when excluded; 2-arg AverageIf refuses text ranges.
  await run(call(`AverageIf(${A}, "east")`), type)
  const bad = (value, state = 0) => ({ workbook: [['Data', [...cells(['a', 1], ['b']), [2, 2, state, value]]]] })
  for (const value of ['1', '', true, null]) {
    await run(call('AverageIf(Range("A1:A2"), "a", Range("B1:B2"))'), type, bad(value))
    await run(call('AverageIfs(Range("B1:B2"), Range("A1:A2"), "none")'), type, bad(value))
    await run(call('MinIfs(Range("B1:B2"), Range("A1:A2"), "none")'), type, bad(value))
    await run(call('MaxIfs(Range("B1:B2"), Range("A1:A2"), "none")'), type, bad(value))
  }
  await run(call('MinIfs(Range("B1:B2"), Range("A1:A2"), "a")'), type, bad(1, 4))
  await run(call('MaxIfs(Range("B1:B2"), Range("A1:A2"), "a")'), 'MacroUnsupportedError (unavailable cell', bad(null, 2))
  await run(call('AverageIf(Range("A1:A3"), "a", Range("B1:B3"))'), type, book(['a', 1], ['b', 2]))
  await run(call('MinIfs(Range("B1:B2"), Range("A1:A2"), "a")'), type, book(['a', 1], ['b*', 2]))
  await run(call('MaxIfs(Range("B1:B2"), Range("A1:A2"), "a")'), type, book(['a', 1], [2, 2]))
  for (const text of ['"*"', '""', '">east"', '"==1"', '" 10"', 'True', 'CCur(1)', 'DateSerial(2024, 1, 1)', '"caf\u00e9"'])
    await run(call(`MinIfs(${B}, ${A}, ${text})`), criterion)

  // Arity, non-range operands, dead code, shadowing and pure-function restrictions.
  for (const text of [
    `AverageIf(${A})`, `AverageIf(${A}, "a", ${B}, 1)`,
    `AverageIfs(${B})`, `AverageIfs(${B}, ${A})`, `AverageIfs(${B}, ${A}, "a", ${C})`,
    `MinIfs(${B})`, `MinIfs(${B}, ${A})`, `MinIfs(${B}, ${A}, "a", ${C})`,
    `MaxIfs(${B})`, `MaxIfs(${B}, ${A})`, `MaxIfs(${B}, ${A}, "a", ${C})`,
    'AverageIf(1, 1)', 'AverageIf("B1:B5", 1)', 'AverageIf(Range("B1").Value, 1)', `AverageIf(${A}, ${B})`, `AverageIf(${A}, "a", 5)`,
    `MinIfs(1, ${A}, "a")`, `MaxIfs(${B}, 1, 1)`, `AverageIfs(${B}, Range("A1").Row, 1)`,
    `MinIfs(${B}, ${A}.Rows.Count, 1)`, `MaxIfs(Worksheets("Data"), ${A}, "a")`,
  ]) await run('If False Then\n' + call(text) + '\nEnd If', member)
  for (const fn of ['AverageIf', 'MinIfs', 'MaxIfs'])
    await run('If False Then\n' + call(`${fn}(${B}, ${A}, "a")`, 'Application') + '\nEnd If', member)
  for (const name of ['Offset', 'Resize', 'DataBodyRange']) {
    for (const text of [`AverageIf(${B}, 1, ${name}(1))`, `AverageIfs(${name}(1), ${B}, 1)`, `MinIfs(${name}(1), ${B}, 1)`, `MaxIfs(${B}, ${name}(1), 1)`]) {
      await check(`Sub Main()\n${call(text)}\nEnd Sub\nFunction ${name}(ByVal n As Long) As Double\n${name} = n\nEnd Function`, member, grid)
      await run(`Dim ${name}(1 To 2) As Double\nIf False Then\n${call(text)}\nEnd If`, member)
    }
  }
  for (const text of [`AverageIf(${A}, "a", ${B})`, `AverageIfs(${B}, ${A}, "a")`, `MinIfs(${B}, ${A}, "a")`, `MaxIfs(${B}, ${A}, "a")`])
    await check(`Function Main() As Double\nMain = WorksheetFunction.${text}\nEnd Function`,
      'MacroUnsupportedError (unbound member', { pure: true })
}
