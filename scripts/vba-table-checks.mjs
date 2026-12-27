// Synthetic E7 table fixtures. Run only through test-macro-worker's
// isolated host. Tables are [sheet from 0, name, row, column, last row,
// last column, headers], coordinates 1-based and inclusive of the header.
export async function tableChecks(check) {
  const sub = body => 'Sub Main()\n' + body + '\nEnd Sub'
  const edit = (...changes) => ({ messages: [], value: null, changes })
  const orders = [0, 'Orders', 1, 1, 4, 2, ['Price', 'Amount']]
  const book = {
    workbook: [['Data', [
      [1, 1, 1, 'Price'], [1, 2, 1, 'Amount'],
      [2, 1, 0, 10], [2, 2, 0, 2],
      [3, 1, 0, 20], [3, 2, 0, 3],
      [4, 1, 0, 5], [4, 2, 0, 4],
    ]], ['Out', [[1, 1, 0, 7]]]],
    tables: [orders],
  }
  const test = (body, expected, options = book) => check(sub(body), expected, options)
  const sumBody = source => `Dim c As Range
Dim n As Long
For Each c In ${source}
n = n + c.Value2
Next c
Range("D1").Value = n`

  // Data body, whole table and header row are readable through the table.
  await test(sumBody('Worksheets("Data").ListObjects("Orders").ListColumns("Amount").DataBodyRange'), edit([0, 0, 3, 9]))
  await test(sumBody('Worksheets("Data").ListObjects("Orders").ListColumns(1).DataBodyRange'), edit([0, 0, 3, 35]))
  await test('Range("D1").Value = Worksheets("Data").ListObjects("Orders").Range.Count', edit([0, 0, 3, 8]))
  await test('Range("D1").Value = Worksheets("Data").ListObjects("Orders").HeaderRowRange.Resize(1, 1).Value', edit([0, 0, 3, 'Price']))
  await test('Range("D1").Value = Worksheets("Data").ListObjects("Orders").ListRows.Count', edit([0, 0, 3, 3]))
  await test('Range("D1").Value = Worksheets("Data").ListObjects("Orders").ListColumns.Count', edit([0, 0, 3, 2]))
  await test('Range("D1").Value = ActiveSheet.ListObjects("Orders").ListColumns("Amount").Range.Count', edit([0, 0, 3, 4]))
  await test('Range("D1").Value = Worksheets("data").ListObjects("orders").ListColumns("amount").DataBodyRange.Count', edit([0, 0, 3, 3]))
  await test(`With Worksheets("Data").ListObjects("Orders").HeaderRowRange
Range("D1").Value = .Resize(1, 1).Value
End With`, edit([0, 0, 3, 'Price']))

  // Data cells stay writable; the structure does not.
  await test('Worksheets("Data").ListObjects("Orders").ListColumns("Amount").DataBodyRange.Value = 0',
    edit([0, 1, 1, 0], [0, 2, 1, 0], [0, 3, 1, 0]))

  // Header writes are refused by every path, including bulk and With forms.
  for (const body of [
    'Range("A1").Value = "New"',
    'Worksheets("Data").ListObjects("Orders").HeaderRowRange.Value = "New"',
    'Worksheets("Data").ListObjects("Orders").Range.Value = 1',
    'With Worksheets("Data").ListObjects("Orders").HeaderRowRange\n.Value = "New"\nEnd With',
  ]) await test(body, 'MacroProtectionError')

  // A failed bulk write discards earlier staged writes and messages.
  await test(`Range("D1").Value = 99
MsgBox "discard"
Worksheets("Data").ListObjects("Orders").HeaderRowRange.Value = "New"`, 'MacroProtectionError')

  // Two tables and a defined name coexist in one run.
  await test(`Dim c As Range
Dim n As Long
For Each c In Worksheets("Data").ListObjects("Orders").ListColumns("Amount").DataBodyRange
n = n + c.Value2
Next c
Range("D1").Value = n + Range("TaxRate").Value2 * Worksheets("Data").ListObjects("Totals").DataBodyRange.Count`,
    edit([0, 0, 3, 13]),
    {
      workbook: [['Data', [
        [1, 1, 1, 'Price'], [1, 2, 1, 'Amount'], [1, 4, 0, 2],
        [2, 1, 0, 10], [2, 2, 0, 2],
        [3, 1, 0, 20], [3, 2, 0, 3],
        [4, 1, 0, 5], [4, 2, 0, 4],
        [6, 1, 1, 'Item'], [6, 2, 1, 'Qty'],
        [7, 1, 0, 3], [7, 2, 0, 4],
      ]]],
      tables: [orders, [0, 'Totals', 6, 1, 7, 2, ['Item', 'Qty']]],
      named: [[0, 'TaxRate', 1, 4, 1, 4]],
    })

  // Header protection applies through a defined name as well.
  await test('Range("Hdr").Value = "New"', 'MacroProtectionError',
    { workbook: book.workbook, tables: book.tables, named: [[0, 'Hdr', 1, 1, 1, 1]] })

  // Unknown names, columns and owners are refused; tables are not defined names.
  for (const body of [
    'Range("D1").Value = Worksheets("Data").ListObjects("Missing").Range.Count',
    'Range("D1").Value = Worksheets("Out").ListObjects("Orders").Range.Count',
    'Range("D1").Value = Worksheets("Data").ListObjects("Orders").ListColumns("Missing").Range.Count',
    'Worksheets("Data").ListObjects("Orders").ListRows.Add',
    'Range("Orders").Value = 1',
  ]) await test(body, 'MacroUnsupportedError')

  for (const addr of ['A5', 'C1']) {
    const write = 'Range("' + addr + '").Value = 9'
    await test(write, edit(addr === 'A5' ? [0, 4, 0, 9] : [0, 0, 2, 9]))
    await test(write + '\nRange("D1").Value = ActiveSheet.ListObjects("Orders").ListRows.Count',
      'MacroUnsupportedError (table size')
  }
  for (const expression of ['1.0', '0', '3', '"Missing"']) {
    await test('Range("D1").Value = ActiveSheet.ListObjects("Orders").ListColumns(' + expression + ').Range.Count',
      'MacroUnsupportedError (table column')
  }
  const wide = width => {
    const titles = Array.from({ length: width }, (_, i) => 'Column ' + (i + 1))
    return {
      workbook: [['Data', titles.map((title, i) => [1, i + 1, 1, title])]],
      tables: [[0, 'Wide', 1, 1, 2, width, titles]],
    }
  }
  const count = 'Range("A3").Value = ActiveSheet.ListObjects("Wide").ListColumns.Count'
  await test(count, edit([0, 2, 0, 512]), wide(512))
  await test(count, 'MacroLimitError (table columns', wide(513))

  // Bad tables are refused at open, whatever the macro does.
  const bad = (tables, workbook = book.workbook) => ({ workbook, tables })
  for (const tables of [
    [[0, 'Orders', 1, 1, 1, 2, ['Price', 'Amount']]],
    [[0, 'Orders', 4, 1, 2, 2, ['Price', 'Amount']]],
    [[0, 'Orders', 1, 1, 4, 16385, ['Price', 'Amount']]],
    [[0, 'A1', 1, 1, 4, 2, ['Price', 'Amount']]],
    [[0, 'Orders', 1, 1, 4, 2, ['Price', 'Price']]],
    [[0, 'Orders', 1, 1, 4, 2, ['Price', 'Amount']], [0, 'orders', 6, 1, 7, 2, ['Price', 'Amount']]],
    [[0, 'Orders', 1, 1, 4, 2, ['Price', 'Amount']], [0, 'Other', 3, 1, 5, 2, ['Price', 'Amount']]],
  ]) await test('MsgBox "discard"', 'MacroProtectionError', bad(tables))
  await test('MsgBox "discard"', 'MacroProtectionError',
    bad([[0, 'Orders', 1, 1, 4, 2, ['Price', 'Amount']]],
      [['Data', [[1, 1, 1, 'Price'], [1, 2, 1, 'Wrong']]]]))

  // Limits: 4096 iterated data cells pass, 4097 refuse; 65 tables refuse.
  const tall = rows => {
    const cells = [[1, 1, 1, 'Price'], [1, 2, 1, 'Amount']]
    for (let r = 2; r <= rows + 1; r++) cells.push([r, 1, 0, 1], [r, 2, 0, 1])
    return { workbook: [['Data', cells]], tables: [[0, 'Big', 1, 1, rows + 1, 2, ['Price', 'Amount']]] }
  }
  await test(sumBody('Worksheets("Data").ListObjects("Big").ListColumns(1).DataBodyRange'), edit([0, 0, 3, 4096]), tall(4096))
  await test(sumBody('Worksheets("Data").ListObjects("Big").ListColumns(1).DataBodyRange'), 'MacroLimitError', tall(4097))
  const many = length => ({
    workbook: [['Data', Array.from({ length }, (_, i) => [3 * i + 1, 1, 1, 'H'])]],
    tables: Array.from({ length }, (_, i) => [0, 'Tbl_' + i, 3 * i + 1, 1, 3 * i + 2, 1, ['H']]),
  })
  const readLast = 'Range("D1").Value = ActiveSheet.ListObjects("Tbl_63").DataBodyRange.Count'
  await test(readLast, edit([0, 0, 3, 1]), many(64))
  await test(readLast, 'MacroProtectionError (tables', many(65))
}
