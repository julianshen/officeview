// Synthetic fixed-table snapshots for test-macro-worker.mjs. Coordinates in
// the input are one-based. Changes, filter bounds and hidden rows are zero-based.
export async function tableRowChecks(check, sub) {
  const headers = ['Region', 'Amount', 'Priority', 'ID']
  const rows = [
    ['West', 20, 1, 'w'],
    ['East', 10, 2, 'a'],
    ['WEST', 30, 2, 'x'],
    ['EAST', 10, 1, 'b'],
  ]
  const cells = [headers, ...rows].flatMap((row, i) => row.map((value, j) => [2 + i, 2 + j, i ? 0 : 1, value]))
  const book = {
    workbook: [['Data', cells], ['Other', []]],
    tables: [[0, 'Orders', 2, 2, 6, 5, headers]],
    tableRows: [0],
  }
  const test = (body, expected, options = book) => check(sub(body), expected, options)
  const done = (extra = {}) => ({ messages: [], value: null, ...extra })
  const unsupported = feature => 'MacroUnsupportedError (' + feature
  const table = 'ActiveSheet.ListObjects("Orders")'
  const full = table + '.Range', body = table + '.DataBodyRange'
  const amount = table + '.ListColumns("Amount").DataBodyRange'
  const sort = (target, key, header) => `${target}.Sort Key1:=${key}, Order1:=xlAscending, Header:=${header}`
  const byAmount = sort(full, amount, 'xlYes')
  const west = full + '.AutoFilter Field:=1, Criteria1:="West"'
  const filter = (...hidden) => [0, 1, 1, 5, 4, ...hidden]

  // Each expected pair is [destination row, source row] in worksheet
  // coordinates. Assert all four columns in write order, including tied keys.
  const moves = (...pairs) => headers.flatMap((_, j) =>
    pairs.map(([to, from]) => [0, to - 1, j + 1, rows[from - 3][j]]))
  const ascending = moves([3, 4], [4, 6], [6, 5], [5, 3])
  for (const statement of [
    byAmount,
    sort(body, 'Range("C4")', 'xlNo'),
    sort('Range("B2:E6")', 'Range("C3:C6")', 'xlYes'),
    `With ${full}\n.Sort Range("C2"), xlAscending, Header:=xlYes\nEnd With`,
  ]) await test(statement, done({ changes: ascending }))
  const keys = `Key1:=${table}.ListColumns(1).DataBodyRange, Order1:=xlAscending, Key2:=${amount}, Order2:=xlDescending`
  await test(`${body}.Sort ${keys}, Header:=xlNo`, done({ changes: moves([3, 4], [4, 6], [6, 3]) }))
  await test(`Call ${full}.Sort(${keys}, Key3:=Range("D3"), Order3:=xlAscending, Header:=xlYes)`,
    done({ changes: moves([3, 6], [6, 3]) }))
  await test(byAmount + '\n' + west, done({ changes: ascending, filter: filter(2, 3) }))

  // The sheet flag grants only the exact rectangle, with explicit header semantics.
  for (const [target, header, key = 'Range("C3")'] of [
    [full, 'xlNo'], [body, 'xlYes'], [amount, 'xlNo'], ['Range("B3:E5")', 'xlNo'],
    ['Range("B2:F6")', 'xlYes'], ['Range("G3:G6")', 'xlNo', 'Range("G3")'],
  ]) await test(sort(target, key, header), unsupported('table rows'))
  for (const key of ['Range("C2")', 'Range("C3:C5")', 'Range("C3:D6")', 'Range("F3")',
    'Worksheets("Other").Range("C3:C6")', table + '.ListColumns(2).Range'])
    await test(sort(body, key, 'xlNo'), unsupported('sort key'))
  await test(sort(full, table + '.ListColumns(2).Range', 'xlYes'), unsupported('sort key'))
  await test(`${full}.Sort ${keys}, Key3:=Range("C5"), Order3:=xlAscending, Header:=xlYes`, unsupported('sort key'))
  await test(`${full}.Sort ${amount}, xlAscending`, 'MacroUnsupportedError')
  for (const target of [body, table + '.ListColumns(1).Range', 'Range("B2:D6")', 'Range("B2:E7")', 'Range("G2:G6")'])
    await test(target + '.AutoFilter 1, "West"', unsupported('table rows'))
  for (const op of [byAmount, west]) await test(op, unsupported('table rows'), { ...book, tableRows: [] })
  await test(west, done({ filter: filter(3, 5) }))
  await test('Range("B2:E6").AutoFilter 1, "West"\n' + full + '.AutoFilter 3, 2', done({ filter: filter(2, 3, 5) }))
  await test(full + '.AutoFilter 5, "West"', unsupported('filter field'))
  await test(full + '.AutoFilter 1, "W*"', unsupported('filter criterion'))

  // The filter survives visible writes. Clearing it makes ordinary reads legal again.
  const double = 'c.Value2 = c.Value2 * 2'
  const visible = (statement = double, source = amount, setup = west) =>
    `Dim c As Range\n${setup}\nFor Each c In ${source}.SpecialCells(xlCellTypeVisible)\n${statement}\nNext c`
  const doubled = [[0, 2, 2, 40], [0, 4, 2, 60]]
  await test(visible(), done({ changes: doubled, filter: filter(3, 5) }))
  await test(visible() + '\nActiveSheet.ShowAllData\nMsgBox Range("B4").Value2',
    { messages: ['East'], value: null, changes: doubled })
  await test(visible(double, 'col', `Dim col As Range\nSet col = ${amount}\n${west}`),
    done({ changes: doubled, filter: filter(3, 5) }))
  await test(visible(double, amount, full + '.AutoFilter 1, "South"'), unsupported('no visible cells'))
  await test(visible(double, amount, ''), unsupported('visible range'))
  for (const source of [body, table + '.ListColumns(2).Range'])
    await test(visible(double, source), unsupported('For Each source'))
  for (const source of ['Range("C4:C6")', 'Range("C2:C6")', 'Range("F3:F6")'])
    await test(visible(double, source), unsupported('visible range'))
  for (const op of [byAmount, 'MsgBox Range("B4").Value2', amount + '.Value2 = 0', 'Range("G1").Value2 = 1'])
    await test(west + '\n' + op, unsupported('filtered sheet'))
  for (const change of ['ActiveSheet.ShowAllData', west])
    await test(visible(double + '\n' + change), unsupported('filter changed'))
  await test(west + '\nWorksheets("Other").ShowAllData', unsupported('filter sheet'))

  // Recheck the table after receiver capture, including changes during argument evaluation.
  await test(`With ${body}\nRange("B7").Value2 = 1\n.Sort Range("C3"), xlAscending, Header:=xlNo\nEnd With`,
    unsupported('table size'))
  await test(`Dim data As Range\nSet data = ${full}\nRange("F2").Value = 1\ndata.AutoFilter 1, "West"`,
    unsupported('table size'))
  await check(sub(full + '.AutoFilter 1, Grow()') +
    '\nPrivate Function Grow() As String\nRange("E7").Value2 = 1\nGrow = "West"\nEnd Function',
    unsupported('table size'), book)
  await check(sub(sort(body, 'Cells(Grow(), 3)', 'xlNo')) +
    '\nPrivate Function Grow() As Long\nRange("F4").Value2 = 1\nGrow = 3\nEnd Function',
    unsupported('table size'), book)

  // Protection and limit errors abort the entire result despite Resume Next.
  const discard = 'On Error Resume Next\nRange("H1").Value = 9\nMsgBox "discard"\n'
  await test(discard + byAmount + '\nRange("C2").Value2 = 0', 'MacroProtectionError (read-only cell')
  const stateAt = (r, c, state) => ({
    ...book, workbook: [['Data', cells.map(cell => cell[0] === r && cell[1] === c ? [r, c, state, cell[3]] : cell)]],
  })
  await test(discard + byAmount, 'MacroProtectionError (read-only cell', stateAt(6, 5, 1))
  await test(discard + visible(), 'MacroProtectionError (read-only cell', stateAt(5, 3, 1))
  await test(discard + byAmount, unsupported('sort cell'), stateAt(5, 4, 64))
  await test(discard + west, unsupported('filter format'), stateAt(5, 2, 64))
  await test(discard + west, 'MacroProtectionError (table header', stateAt(2, 2, 0))

  // A flagged sheet must have one table of its own and no disabled-layout bit.
  for (const options of [
    { ...book, tables: undefined },
    { ...book, tableRows: [1] },
    { ...book, workbook: [['Data', cells, true]] },
    { ...book, workbook: [['Data', [...cells, [9, 2, 1, 'Item']]]],
      tables: [...book.tables, [0, 'Extra', 9, 2, 10, 2, ['Item']]] },
  ]) await test('MsgBox "discard"', 'MacroProtectionError (table layout', options)

  // The full rectangle counts its header toward 4096 cells. A sparse body
  // of exactly 4096 cells is still sortable and needs no writes.
  const tall = count => ({
    workbook: [['Data', [[1, 1, 1, 'Amount']]]], tableRows: [0],
    tables: [[0, 'Orders', 1, 1, count + 1, 1, ['Amount']]],
  })
  await test(sort(body, amount, 'xlNo'), done(), tall(4096))
  for (const op of [byAmount, full + '.AutoFilter 1, 2']) await test(op, 'MacroLimitError (range elements', tall(4096))
  // Cross the old exclusion buffer on the last field. Replacing the
  // criterion must remove its prior mask while retaining field one's.
  const wide = (height, width) => {
    const labels = Array.from({length: width}, (_, i) => 'Field' + i)
    const data = labels.map((name, i) => [1, i + 1, 1, name])
    data.push([2, 1, 0, 1], [height + 1, width, 0, 1])
    return { workbook: [['Data', data]], tableRows: [0],
      tables: [[0, 'Orders', 1, 1, height + 1, width, labels]] }
  }
  const large = wide(1000, 8), empty = field => full + '.AutoFilter ' + field + ', "="'
  await test(empty(1) + '\n' + empty(8), done({filter:[0,0,0,1000,7,1,1000]}), large)
  await test(empty(8) + '\n' + full + '.AutoFilter 8, "<>"', done({filter:[0,0,0,1000,7,
    ...Array.from({length:999}, (_, i) => i + 1)]}), large)
  await test(empty(16), done({filter:[0,0,0,511,15,511]}), wide(511,16))
  const limit = 'MacroLimitError (range elements'
  await test(empty(1), limit, wide(512,16))
  await test(empty(1), limit, wide(1001,8))
  await test('Range("A1:H1001").AutoFilter 1, "="', limit, {workbook: large.workbook})
  await test('Range("A1:G1001").AutoFilter 1, "="', unsupported('table rows'), large)
  await test(sort(full, 'Range("A2")', 'xlYes'), limit, large)
  await test('Range("I2").Value2 = 5\n' + empty(1), unsupported('table size'), large)

  const reversed = tall(1002)
  for (let r = 2; r <= 1003; r++) reversed.workbook[0][1].push([r, 1, 0, 1004 - r])
  await test(discard + byAmount, 'MacroLimitError (writes', reversed)
}
