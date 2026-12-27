// SUMIF, COUNTIF, SUMIFS and COUNTIFS in a Sub.
export async function aggregateSubChecks(check) {
  const cells = (...rows) => rows.flatMap((values, row) => values.map((value, col) => [row + 1, col + 1, 0, value]))
  const book = (...rows) => ({ workbook: [['Data', cells(...rows)]] })
  // Region, amount, quantity. F1 is where results go.
  const rows = [['East', 10, 1], ['west', 20, 2], ['EAST', -5.5, 3], ['North', 0, 4], ['West', 40, 5]]
  const grid = { workbook: [['Data', cells(...rows)], ['Other', cells([7, 100], [8, 200])]] }
  const run = (body, expected, options = grid) => check('Sub Main()\n' + body + '\nEnd Sub', expected, options)
  const edit = (...changes) => ({ messages: [], value: null, changes })
  const found = value => edit([0, 0, 5, value])
  const dest = 'Range("F1").Value2 = '
  const call = (text, root = 'WorksheetFunction') => dest + root + '.' + text
  const A = 'Range("A1:A5")', B = 'Range("B1:B5")', C = 'Range("C1:C5")'
  const type = 'MacroUnsupportedError (aggregate type'
  const criterion = 'MacroUnsupportedError (aggregate criterion'
  const shape = 'MacroUnsupportedError (aggregate shape'
  const member = 'MacroUnsupportedError (member'

  for (const root of ['WorksheetFunction', 'Application.WorksheetFunction']) {
    await run(call(`SumIf(${A}, "east", ${B})`, root), found(4.5))
    await run(call(`CountIf(${A}, "WEST")`, root), found(2))
    await run(call(`SumIfs(${B}, ${A}, "west", ${C}, ">2")`, root), found(40))
    await run(call(`CountIfs(${A}, "west", ${C}, "<=2")`, root), found(1))
  }
  // The sum range defaults to the criteria range.
  await run(call(`SumIf(${B}, ">0")`), found(70))
  for (const [text, count] of [['20', 1], ['"20"', 1], ['"=20"', 1], ['"<>20"', 4], ['"<20"', 3], ['"<=20"', 4],
    ['">20"', 1], ['">=20"', 2], ['-5.5', 1], ['"=-5.5"', 1], ['0', 1], ['99', 0]])
    await run(call(`CountIf(${B}, ${text})`), found(count))
  // Conditions compare 15 significant digits. Sums keep the raw amounts.
  const precise = book([0.30000000000000004, 434.99999999999994], [0.4, 1])
  for (const text of ['A1:A2"), 0.3', 'A1:A2"), "0.3"', 'A1:A2"), 0.1 + 0.2', 'B1:B2"), 435', 'B1:B2"), ">=435"'])
    await run(call(`CountIf(Range("${text})`), found(1), precise)
  await run(call('CountIf(Range("B1:B2"), "<435")'), found(1), precise)
  await run(call('SumIf(Range("A1:A2"), 0.3, Range("B1:B2"))'), found(434.99999999999994), precise)
  await run(call('SumIfs(Range("B1:B2"), Range("B1:B2"), 435)'), found(434.99999999999994), precise)
  for (const [text, count] of [['"=east"', 2], ['"<>East"', 3], ['"none"', 0], ['"East "', 0], ['"<>none"', 5]])
    await run(call(`CountIf(${A}, ${text})`), found(count))
  await run(call(`SumIf(${A}, "none", ${B})`), found(0))

  // Eight pairs is the most.
  const pairs = n => Array(n).fill(`${A}, "east"`).join(', ')
  await run(call(`CountIfs(${pairs(8)})`), found(2))
  await run(call(`SumIfs(${B}, ${pairs(8)})`), found(4.5))
  await run(call(`CountIfs(${pairs(9)})`), member)
  await run(call(`SumIfs(${B}, ${pairs(9)})`), member)

  // Each range keeps its own sheet and rectangle.
  await run(call('SumIf(Worksheets("Other").Range("A1:A2"), 8, Range("B1:B2"))'), found(20))
  await run(call('SumIf(Range("C1:C2"), 2, Worksheets("Other").Range("B1:B2"))'), found(200))
  await run(call('SumIfs(Range("B1").Resize(5, 1), Range("B1:B5").Offset(0, -1), "west", Range("C1:C5"), ">0")'), found(60))
  await run(call('CountIf(Cells(2, 1), "west")'), found(1))
  await run(call('SumIf(Range("B1:C1"), ">1")'), found(10))
  await run('With Worksheets("Other")\n' + call('SumIf(.Range("A1:A2"), ">7", .Range("B1:B2"))') + '\nEnd With', found(200))
  await run('With Range("A1")\n' + call('CountIf(.Resize(5, 1), "west")') + '\nEnd With', found(2))
  await run(call('CountIf(Range("B1").End(xlDown).Resize(1, 2), 40)'), found(1))
  await run(call('SumIf(ActiveSheet.UsedRange, ">=20")'), found(300), book([10, 20], [30, 250]))
  await run(call('SumIf(Range("A1").CurrentRegion, ">=20")'), found(300), book([10, 20], [30, 250]))

  // Criteria are ordinary expressions. Cells are read after all arguments.
  await run('Dim k As String\nk = "ea" & "st"\n' + call(`SumIf(${A}, k, ${B})`), found(4.5))
  await run(call(`CountIf(${A}, Range("A2").Value)`), found(2))
  await run(call(`CountIf(${C}, ">" & "2")`), found(3))
  await run('Range("B1").Value = 100\n' + call(`SumIf(${A}, "east", ${B})`), edit([0, 0, 1, 100], [0, 0, 5, 94.5]))
  await check('Sub Main()\n' + call(`SumIf(${A}, Key(), ${B})`) + '\nEnd Sub\n' +
    'Function Key() As String\nRange("B1").Value = 100\nKey = "east"\nEnd Function', edit([0, 0, 1, 100], [0, 0, 5, 94.5]), grid)
  await run(call(`SumIf(${B}, WorksheetFunction.CountIf(${A}, "west") * 10)`), found(20))
  await run('Dim r As Long\nr = WorksheetFunction.CountIf(' + A + ', "west")\n' + dest + 'r', found(2))
  await run(`If WorksheetFunction.CountIf(${A}, "west") > 1 Then\n${dest}1\nEnd If`, found(1))

  // Shapes agree exactly, unlike Excel's resized SUMIF sum range.
  await run(call(`SumIf(${A}, "east", Range("B1"))`), shape)
  await run(call(`SumIf(${A}, "east", Range("B1:F1"))`), shape)
  await run(call(`SumIfs(${B}, ${A}, "east", Range("C1:C4"), 1)`), shape)
  await run(call('CountIf(Range("A1:A1025"), "east")'), 'MacroLimitError (range elements')

  // Every cell is checked, even where an earlier pair has already failed.
  const bad = (value, state = 0) => ({ workbook: [['Data',
    [...cells(['a', 1], ['b']), [2, 2, state, value]]]] })
  for (const value of ['1', '', true, null]) {
    await run(call('SumIf(Range("A1:A2"), "a", Range("B1:B2"))'), type, bad(value))
    await run(call('SumIfs(Range("B1:B2"), Range("A1:A2"), "none")'), type, bad(value))
    await run(call('CountIfs(Range("A1:A2"), "none", Range("B1:B2"), 1)'), type, bad(value))
  }
  await run(call('SumIf(Range("A1:A2"), "a", Range("B1:B2"))'), type, bad(1, 4))
  await run(call('SumIf(Range("A1:A2"), "a", Range("B1:B2"))'), 'MacroUnsupportedError (unavailable cell', bad(null, 2))
  await run(call('SumIf(Range("A1:A3"), "a", Range("B1:B3"))'), type, book(['a', 1], ['b', 2]))
  await run(call('CountIf(Range("A1:B1"), "a")'), type, book(['a', 1]))
  await run(call('CountIf(Range("A1:A2"), "a")'), type, book(['a'], ['b*']))

  for (const text of ['"*"', '"ea?t"', '"~a"', '""', '"="', '"<>"', '">east"', '"<=east"', '"==1"', 'True',
    'CCur(1)', 'DateSerial(2024, 1, 1)', '"caf\u00e9"']) await run(call(`CountIf(${A}, ${text})`), criterion)
  await run(call('SumIf(Range("A1:A2"), 1)'), found(2), book([1], [1]))
  await run(call('SumIf(Range("A1:A2"), 1, Range("B1:B2"))'), 'MacroRuntimeError (overflow', book([1, 1e308], [1, 1e308]))

  for (const ambiguous of ['1-2', '1/2', '12:30', 'Jan-5', '5Jan', 'Jan5', '1jan2020', '10am', '10 a', '10 p', '50%', '$5', '1,000', '(5)', ' 10', '12345678901234567'])
    await run(call('CountIf(' + A + ', "' + ambiguous + '")'), criterion)
  await run(call('CountIf(Range("A1:A2"), "SKU-31")'), found(1), book(['sku-31'], ['SKU-32']))

  // Only a range can be a range operand, in dead code too.
  for (const text of [
    `SumIf(${A})`, `SumIf(${A}, "a", ${B}, 1)`, `CountIf(${A}, "a", ${B})`, `SumIfs(${B}, ${A})`, `CountIfs(${A}, "a", ${B})`,
    'CountIf(1, 1)', 'CountIf("A1:A5", 1)', 'CountIf(Range("A1").Value, 1)', 'CountIf(Range("A1").Row, 1)',
    `CountIf(${A}, ${B})`, `SumIf(${A}, "a", 5)`, 'CountIf(Worksheets("Data"), 1)', `CountIf(${A}.Rows.Count, 1)`,
    'AverageA(Range("B1:B5"))',
  ]) await run('If False Then\n' + call(text) + '\nEnd If', member)
  await run('If False Then\n' + call(`CountIf(${A}, "a")`, 'Application') + '\nEnd If', member)
  await run('Dim v(1 To 2) As Double\nIf False Then\n' + call('CountIf(v(1), 1)') + '\nEnd If', member)
  // A macro's own function or array can share a step's name. Neither is a range.
  const names = ['Offset', 'Resize', 'Find', 'UsedRange', 'CurrentRegion', 'DataBodyRange', 'HeaderRowRange']
  for (const name of names) {
    for (const [open, close] of [['', ''], ['If False Then\n', '\nEnd If']]) {
      for (const text of [`CountIf(${name}(1), 1)`, `SumIf(${B}, 1, ${name}(1))`, `SumIfs(${name}(1), ${B}, 1)`, `CountIfs(${B}, 1, ${name}(1), 1)`]) {
        await check(`Sub Main()\n${open}${call(text)}${close}\nEnd Sub\nFunction ${name}(ByVal n As Long) As Double\n${name} = n\nEnd Function`, member, grid)
        await run(`Dim ${name}(1 To 2) As Double\n${open}${call(text)}${close}`, member)
      }
      await run(`Dim ${name} As Double\n${open}${call(`CountIf(${name}, 1)`)}${close}`, member)
    }
  }
  await check(`Function Main() As Double\nMain = WorksheetFunction.CountIf(${A}, "a")\nEnd Function`,
    'MacroUnsupportedError (unbound member', { pure: true })
  // A failure discards earlier writes and messages.
  await run('Range("D1").Value = 1\nMsgBox "discard"\n' + call(`CountIf(${A}, "*")`), criterion)
}
