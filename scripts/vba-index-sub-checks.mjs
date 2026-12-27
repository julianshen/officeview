// INDEX and XLOOKUP in a Sub.
export async function indexSubChecks(check) {
  const cells = (...rows) => rows.flatMap((values, row) => values.map((value, col) => [row + 1, col + 1, 0, value]))
  const book = (...rows) => ({ workbook: [['Data', cells(...rows)]] })
  // Col A: text keys (with duplicate & leading/trailing spaces & digit text),
  // Col B: numeric values/prices, Col C: secondary numeric values, Col D: numeric keys (with duplicate & negative & 0).
  const rows = [
    ['SKU-31', 100, 7, 31],
    ['ab-10', 25, 8, 10],
    ['AB-10', 500, 9, 10],
    [' x ', -5.5, 10, -2],
    ['10', 3, 11, 0],
  ]
  const grid = {
    workbook: [
      ['Data', cells(...rows)],
      ['Other', cells(['SKU-31', 1000, 1001], ['ab-10', 2000, 2002])],
    ],
  }
  const horiz = book(['a', 'B', 'b', ' c '], [10, 25, 500, -4.5], [7, 8, 8, -1])
  const run = (body, expected, options = grid) => check('Sub Main()\n' + body + '\nEnd Sub', expected, options)
  const edit = (...changes) => ({ messages: [], value: null, changes })
  const found = value => edit([0, 0, 5, value])
  const dest = 'Range("F1").Value2 = '
  const call = (text, root = 'WorksheetFunction') => dest + root + '.' + text
  const A = 'Range("A1:A5")', B = 'Range("B1:B5")', C = 'Range("C1:C5")', D = 'Range("D1:D5")', BC = 'Range("B1:C5")'
  const bounds = 'MacroRuntimeError (index bounds'
  const indexCol = 'MacroUnsupportedError (index column'
  const vector = 'MacroUnsupportedError (lookup vector'
  const missing = 'MacroRuntimeError (lookup not found'
  const textErr = 'MacroUnsupportedError (lookup text'
  const numErr = 'MacroUnsupportedError (expected number'
  const dateErr = 'MacroUnsupportedError (lookup date'
  const unavail = 'MacroUnsupportedError (unavailable cell'
  const limitErr = 'MacroLimitError (range elements'
  const member = 'MacroUnsupportedError (member'

  // Both WorksheetFunction and Application.WorksheetFunction roots for INDEX and XLOOKUP.
  for (const root of ['WorksheetFunction', 'Application.WorksheetFunction']) {
    await run(call(`Index(${BC}, 1, 1)`, root), found(100))
    await run(call(`Index(${BC}, 4, 1)`, root), found(-5.5))
    await run(call(`Index(${BC}, 5, 2)`, root), found(11))
    await run(call(`Index(${B}, 2)`, root), found(25))
    await run(call(`XLookup("SKU-31", ${A}, ${B})`, root), found(100))
    await run(call(`XLookup("Ab-10", ${A}, ${B}, 0, 0, 1)`, root), found(25))
    await run(call(`XLookup(10, ${D}, ${B})`, root), found(25))
    await run(call(`XLookup(-2, ${D}, ${B}, 0, 0, 1)`, root), found(-5.5))
  }

  // INDEX: 1-column 2-arg, 1x1, horizontal 1xN (3-arg), dynamic expressions, nested MATCH and nested INDEX.
  await run(call(`Index(${B}, 4)`), found(-5.5))
  await run(call('Index(Range("B2"), 1)'), found(25))
  await run(call('Index(Range("B2"), 1, 1)'), found(25))
  await run(call('Index(Range("B2:D2"), 1, 2)'), found(8))
  await run(call('Index(Range("B2:D2"), 1, 3)'), found(10))
  await run(call(`Index(${B}, WorksheetFunction.Match("ab-10", ${A}, 0))`), found(25))
  await run(call(`Index(${BC}, WorksheetFunction.Match("SKU-31", ${A}, 0), 2)`), found(7))
  await run(call(`Index(${BC}, WorksheetFunction.Match(" X ", ${A}, 0), WorksheetFunction.Match(10, Range("B4:C4"), 0))`), found(10))
  await run(call(`Index(${BC}, 1 + 2, 4 / 2)`), found(9))
  await run(call(`Index(${B}, WorksheetFunction.Index(${D}, 2) - 8)`), found(25))
  await run(`Dim r As Long\nr = WorksheetFunction.Index(${BC}, 2, 1)\n${dest}r`, found(25))

  // XLOOKUP: text & numeric exact matching, first duplicate wins, spaces/digits preserved, optional signed numeric fallback, horizontal & 1x1.
  for (const [key, expected] of [['"sku-31"', 100], ['"Ab-10"', 25], ['" X "', -5.5], ['"10"', 3]])
    await run(call(`XLookup(${key}, ${A}, ${B})`), found(expected))
  await run(call(`XLookup("10", ${A}, ${C})`), found(11))
  await run(call(`XLookup(0, ${D}, ${C})`), found(11))
  for (const [args, expected] of [
    [`"none", ${A}, ${B}, 0`, 0],
    [`"none", ${A}, ${B}, -1`, -1],
    [`"none", ${A}, ${B}, -5.5, 0`, -5.5],
    [`"none", ${A}, ${B}, 99.25, 0, 1`, 99.25],
    [`999, ${D}, ${B}, -42`, -42],
    [`"x", ${A}, ${B}, -7`, -7],
    [`"10.0", ${A}, ${B}, -8`, -8],
    [`"sku-31", ${A}, ${B}, -99`, 100],
  ]) await run(call(`XLookup(${args})`), found(expected))
  await run(call('XLookup("b", Range("A1:D1"), Range("A2:D2"))'), found(25), horiz)
  await run(call('XLookup(" C ", Range("A1:D1"), Range("A2:D2"))'), found(-4.5), horiz)
  await run(call('XLookup(8, Range("A3:D3"), Range("A2:D2"))'), found(25), horiz)
  await run(call('XLookup("miss", Range("A1:D1"), Range("A2:D2"), -3.25, 0, 1)'), found(-3.25), horiz)
  await run(call('XLookup("SKU-31", Range("A1"), Range("B1"))'), found(100))
  await run(call('XLookup(31, Cells(1, 4), Cells(1, 2))'), found(100))

  // Cross-sheet, Offset/Resize, Cells, With, UsedRange/CurrentRegion, table DataBodyRange, expressions, helper writes & nested composition.
  await run(call('Index(Worksheets("Other").Range("B1:C2"), 2, 2)'), found(2002))
  await run(call('Index(Range("B1").Resize(5, 2), 3, 1)'), found(500))
  await run(call('Index(Range("A1:B5").Offset(0, 1), 2, 2)'), found(8))
  await run(call('Index(Cells(4, 2), 1)'), found(-5.5))
  await run('With Worksheets("Other")\n' + call('Index(.Range("B1:C2"), 1, 2)') + '\nEnd With', found(1001))
  await run('With Range("B1:C5")\n' + call('Index(.Offset(0, 0), 5, 2)') + '\nEnd With', found(11))
  await run(call('Index(ActiveSheet.UsedRange, 2, 1)'), found(30), book([10, 20], [30, 40]))
  await run(call('Index(Range("A1").CurrentRegion, 1, 2)'), found(20), book([10, 20], [30, 40]))
  await run(call('XLookup("ab-10", Worksheets("Other").Range("A1:A2"), Range("B1:B2"))'), found(25))
  await run(call('XLookup("ab-10", Range("A1:A2"), Worksheets("Other").Range("B1:B2"))'), found(2000))
  await run('With Worksheets("Other")\n' + call('XLookup("SKU-31", .Range("A1:A2"), .Range("C1:C2"))') + '\nEnd With', found(1001))
  await run('Dim k As String\nk = "SKU-" & "31"\n' + call(`XLookup(k, ${A}, ${B})`), found(100))
  await run(call(`XLookup(Range("A3").Value, ${A}, ${B})`), found(25))
  await run(call(`Index(${BC}, WorksheetFunction.XLookup("ab-10", ${A}, ${C}) - 6, 2)`), found(8))
  const tableBook = {
    workbook: [['Data', [
      [1, 1, 1, 'Sku'], [1, 2, 1, 'Price'], [1, 3, 1, 'Qty'],
      [2, 1, 0, 'SKU-1'], [2, 2, 0, 10], [2, 3, 0, 2],
      [3, 1, 0, 'SKU-2'], [3, 2, 0, 25.5], [3, 3, 0, 4],
      [4, 1, 0, 'sku-2'], [4, 2, 0, 99], [4, 3, 0, 6],
    ]]],
    tables: [[0, 'Orders', 1, 1, 4, 3, ['Sku', 'Price', 'Qty']]],
  }
  const col = name => `ActiveSheet.ListObjects("Orders").ListColumns("${name}").DataBodyRange`
  await run(call(`Index(${col('Price')}, 2)`), found(25.5), tableBook)
  await run(call(`XLookup("SKU-2", ${col('Sku')}, ${col('Price')})`), found(25.5), tableBook)

  // Earlier writes are visible; helper writes before read take effect.
  await run('Range("B2").Value = 77\n' + call(`Index(${B}, 2)`), edit([0, 1, 1, 77], [0, 0, 5, 77]))
  await check('Sub Main()\n' + call(`Index(${B}, Pick())`) + '\nEnd Sub\n' +
    'Function Pick() As Long\nRange("B3").Value = 88\nPick = 3\nEnd Function', edit([0, 2, 1, 88], [0, 0, 5, 88]), grid)
  await check('Sub Main()\n' + call(`XLookup(Key(), ${A}, ${B})`) + '\nEnd Sub\n' +
    'Function Key() As String\nRange("B2").Value = 333\nKey = "ab-10"\nEnd Function', edit([0, 1, 1, 333], [0, 0, 5, 333]), grid)

  // Full 1024-cell rectangles and 255-char ASCII key succeed; 1025 cells fail with range elements.
  const fullIndex = book(...Array.from({ length: 1024 }, (_, i) => [i + 1]))
  await run(call('Index(Range("A1:A1024"), 1024)'), found(1024), fullIndex)
  const fullX = book(...Array.from({ length: 1024 }, (_, i) => [i === 1023 ? 'last' : 'k'.repeat(16), i + 1]))
  await run(call('XLookup("LAST", Range("A1:A1024"), Range("B1:B1024"))'), found(1024), fullX)
  const longKey = 'k'.repeat(255)
  await run(call(`XLookup("${longKey}", Range("A1"), Range("B1"))`), found(7), book([longKey.toUpperCase(), 7]))
  await run(call('Index(Range("A1:A1025"), 1)'), limitErr)
  await run(call('XLookup("SKU-31", Range("A1:A1025"), Range("B1:B1025"))'), limitErr)

  // INDEX faults: bounds (0, negative, >rows, >cols, fractional), rollback, 2-arg multi-col, bad coord types, off-hit cell validation.
  for (const text of [
    `Index(${B}, 0)`, `Index(${B}, -1)`, `Index(${B}, 6)`, `Index(${B}, 1.5)`,
    `Index(${BC}, 0, 1)`, `Index(${BC}, 6, 1)`, `Index(${BC}, 1, 0)`, `Index(${BC}, 1, -2)`,
    `Index(${BC}, 1, 3)`, `Index(${BC}, 1, 1.5)`,
  ]) await run(call(text), bounds)
  await run('Range("E1").Value = 1\nMsgBox "discard"\n' + call(`Index(${B}, 6)`), bounds)
  for (const badCoord of ['"1"', 'True', 'DateSerial(2024, 1, 1)', 'CCur(1)'])
    await run(call(`Index(${B}, ${badCoord})`), numErr)
  await run(call(`Index(${BC}, 1)`), indexCol)
  await run(call('Index(Range("B1:C1"), 1)'), indexCol)
  for (const off of ['note', true]) await run(call('Index(Range("A1:A2"), 1)'), numErr, book([10], [off]))
  await run(call('Index(Range("A1:A2"), 1)'), numErr, book([10]))
  await run(call('Index(Range("A1:A2"), 1)'), dateErr, { workbook: [['Data', [[1, 1, 0, 10], [2, 1, 4, 1]]]] })
  await run(call('Index(Range("A1:A2"), 1)'), unavail, { workbook: [['Data', [[1, 1, 0, 10], [2, 1, 2, null]]]] })

  // XLOOKUP faults: missing without fallback (with rollback), vector shape/orientation/length mismatches.
  await run(call(`XLookup("none", ${A}, ${B})`), missing)
  await run(call(`XLookup(999, ${D}, ${B})`), missing)
  await run('Range("E1").Value = 1\nMsgBox "discard"\n' + call(`XLookup("none", ${A}, ${B})`), missing)
  for (const text of [
    `XLookup("SKU-31", Range("A1:B5"), ${BC})`,
    `XLookup("SKU-31", ${A}, ${BC})`,
    `XLookup("SKU-31", ${A}, Range("B1:B4"))`,
    'XLookup("SKU-31", Range("A1:A3"), Range("B1:D1"))',
  ]) await run(call(text), vector)

  // XLOOKUP strict type validation across all key and return cells, even after hit or when fallback would apply.
  await run(call(`XLookup(10, ${A}, ${B})`), numErr)
  await run(call(`XLookup("10", ${D}, ${B})`), textErr)
  for (const key of ['True', 'DateSerial(2024, 1, 1)', 'CCur(1)']) await run(call(`XLookup(${key}, ${D}, ${B})`), numErr)
  for (const bad of ['', 'a*', 'a?', 'a~', 'caf\u00e9', 'a\tb', longKey + 'k']) {
    await run('Dim k As String\nk = Range("D1").Value\n' + call('XLookup(k, Range("A1"), Range("B1"))'), textErr, book(['a', 1, 0, bad]))
    await run(call('XLookup("a", Range("A1:A2"), Range("B1:B2"))'), textErr, book(['a', 1], [bad, 2]))
    await run(call('XLookup("miss", Range("A1:A2"), Range("B1:B2"), -1)'), textErr, book(['a', 1], [bad, 2]))
  }
  for (const bad of [5, true, null]) await run(call('XLookup("a", Range("A1:A2"), Range("B1:B2"))'), textErr, book(['a', 1], [bad, 2]))
  for (const bad of ['note', true]) {
    await run(call('XLookup("a", Range("A1:A2"), Range("B1:B2"))'), numErr, book(['a', 1], ['b', bad]))
    await run(call('XLookup("miss", Range("A1:A2"), Range("B1:B2"), -1)'), numErr, book(['a', 1], ['b', bad]))
  }
  await run(call('XLookup("a", Range("A1:A2"), Range("B1:B2"))'), numErr, book(['a', 1], ['b']))
  for (const [state, value, reason] of [[4, 1, dateErr], [2, null, unavail]]) {
    await run(call('XLookup("a", Range("A1:A2"), Range("B1:B2"))'), reason,
      { workbook: [['Data', [[1, 1, 0, 'a'], [1, 2, 0, 1], [2, 1, state, value], [2, 2, 0, 2]]]] })
    await run(call('XLookup("a", Range("A1:A2"), Range("B1:B2"))'), reason,
      { workbook: [['Data', [[1, 1, 0, 'a'], [1, 2, 0, 1], [2, 1, 0, 'b'], [2, 2, state, value]]]] })
    await run(call('XLookup("miss", Range("A1:A2"), Range("B1:B2"), -1)'), reason,
      { workbook: [['Data', [[1, 1, 0, 'a'], [1, 2, 0, 1], [2, 1, 0, 'b'], [2, 2, state, value]]]] })
  }

  // Holes, bad arities, non-literal fallback, bad modes, non-range operands, dead code, shadowing and pure-UDF refusal.
  await run(call(`XLookup("SKU-31", ${A}, ${B}, , 0)`), 'MacroSyntaxError (argument')
  for (const text of [
    `Index(${B})`, `Index(${BC}, 1, 1, 1)`, 'Index(42, 1)', 'Index("B1:B5", 1)',
    'Index(Range("B1").Value, 1)', 'Index(Worksheets("Data"), 1)',
    `XLookup("a", ${A})`, `XLookup("a", ${A}, ${B}, 0, 0, 1, 0)`,
    `XLookup("a", ${A}, ${B}, 1 + 1)`, `XLookup("a", ${A}, ${B}, Range("B1").Value)`,
    `XLookup("a", ${A}, ${B}, "missing")`, `XLookup("a", ${A}, ${B}, True)`,
    `XLookup("a", ${A}, ${B}, 0, -1)`, `XLookup("a", ${A}, ${B}, 0, 1)`, `XLookup("a", ${A}, ${B}, 0, 2)`,
    `XLookup("a", ${A}, ${B}, 0, 0 + 0)`, `XLookup("a", ${A}, ${B}, 0, False)`,
    `XLookup("a", ${A}, ${B}, 0, 0, -1)`, `XLookup("a", ${A}, ${B}, 0, 0, 2)`, `XLookup("a", ${A}, ${B}, 0, 0, 0)`,
    `XLookup("a", ${A}, ${B}, 0, 0, 1 + 0)`,
    `XLookup("a", 1, ${B})`, `XLookup("a", ${A}, 1)`, `XLookup("a", Range("A1").Value, ${B})`, `XLookup("a", ${A}, Range("B1").Value)`,
  ]) await run('If False Then\n' + call(text) + '\nEnd If', member)
  await run(`Dim f As Long\nf = 0\nIf False Then\n${call(`XLookup("a", ${A}, ${B}, f)`)}\nEnd If`, member)
  for (const text of [`Index(${B}, 1)`, `XLookup("a", ${A}, ${B})`])
    await run('If False Then\n' + call(text, 'Application') + '\nEnd If', member)
  for (const name of ['Offset', 'Resize', 'DataBodyRange']) {
    for (const text of [`Index(${name}(1), 1)`, `XLookup("a", ${name}(1), ${B})`, `XLookup("a", ${A}, ${name}(1))`]) {
      await check(`Sub Main()\n${call(text)}\nEnd Sub\nFunction ${name}(ByVal n As Long) As Double\n${name} = n\nEnd Function`, member, grid)
      await run(`Dim ${name}(1 To 2) As Double\nIf False Then\n${call(text)}\nEnd If`, member)
    }
  }
  for (const text of [`Index(${B}, 1)`, `XLookup("a", ${A}, ${B})`])
    await check(`Function Main() As Double\nMain = WorksheetFunction.${text}\nEnd Function`,
      'MacroUnsupportedError (unbound member', { pure: true })
}
