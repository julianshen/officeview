// Synthetic checks for Range.Sort and Range.AutoFilter, for invocation inside
// scripts/test-macro-worker.mjs. The row orders are this viewer's stated
// rules. None of them has been measured against Excel.
const DATE = 4, WRITTEN = 16, UNSAFE = 64

// The writes that put row perm[i] of rows at position i, in the worker's
// order: one column at a time, each cycle from its first row. A blank that
// replaces a blank is not written.
function moved(rows, perm, top = 0, left = 0, sheet = 0) {
  const changes = []
  for (let col = 0; col < rows[0].length; col++) {
    const order = [...perm]
    const put = (to, value) => {
      if (value !== null || rows[to][col] !== null) changes.push([sheet, top + to, left + col, value])
    }
    for (let start = 0; start < order.length; start++) {
      if (order[start] === start) continue
      let at = start
      for (let from = order[at]; from !== start; from = order[at]) {
        put(at, rows[from][col])
        order[at] = at
        at = from
      }
      put(at, rows[start][col])
      order[at] = at
    }
  }
  return changes
}
// Editable cells for rows whose first cell is at the one-based row and column.
function cells(rows, top = 1, left = 1) {
  return rows.flatMap((row, r) => row.flatMap((value, c) => value === null ? [] : [[top + r, left + c, 0, value]]))
}

export async function sortFilterChecks(check, sub) {
  const unsupported = feature => 'MacroUnsupportedError (' + feature
  const done = (extra = {}) => ({ messages: [], value: null, ...extra })
  const sorted = (rows, perm, top, left) => done({ changes: moved(rows, perm, top, left) })
  const book = (rows, extra = []) => ({ workbook: [['Data', [...cells(rows), ...extra]]] })

  const grid = [['c', 3], ['a', 1], ['b', 2], ['d', 1]]
  // Ascending numbers. The two rows with 1 keep their order.
  await check(sub('Call Range("A1:B4").Sort(Range("B1"), xlAscending, Header:=xlNo)'), sorted(grid, [1, 3, 2, 0]), book(grid))
  await check(sub('Range("A1:B4").Sort Range("B3"), xlAscending, Header:=xlNo'), sorted(grid, [1, 3, 2, 0]), book(grid))
  await check(sub('Range("A1:B4").Sort Key1:=Range("B1"), Order1:=xlAscending, Header:=xlNo'), sorted(grid, [1, 3, 2, 0]), book(grid))
  // Descending reverses the keys and still keeps equal rows in order.
  await check(sub('Call Range("A1:B4").Sort(Range("B1"), xlDescending, Header:=xlNo)'), sorted(grid, [0, 2, 1, 3]), book(grid))
  await check(sub('Call Range("A1:B4").Sort(Range("A1"), xlAscending, Header:=xlNo)'), sorted(grid, [1, 2, 0, 3]), book(grid))
  await check(sub('Call Range("A1:B4").Sort(Range("A1"), xlDescending, Header:=xlNo)'), sorted(grid, [3, 0, 2, 1]), book(grid))
  // A named header choice keeps the first row. Omitting the choice is refused.
  await check(sub('Range("A1:B4").Sort Key1:=Range("B1"), Order1:=xlAscending, Header:=xlYes'),
    sorted(grid.slice(1), [0, 2, 1], 1), book(grid))
  await check(sub('Range("A1:B4").Sort Key1:=Range("B2"), Order1:=xlDescending, Header:=xlNo'), sorted(grid, [0, 2, 1, 3]), book(grid))
  await check(sub('Range("A1:B2").Sort Key1:=Range("B1"), Order1:=xlAscending, Header:=xlYes'), done(), book(grid))
  await check(sub('Call Range("A1:B4").Sort(Range("A1"), xlAscending)'), unsupported('member'), book(grid))
  // Rows already in order are not written.
  await check(sub('Call Range("A1:B3").Sort(Range("B1"), xlAscending, Header:=xlNo)'), done(), book([['a', 1], ['b', 1], ['c', 2]]))
  // The rectangle bounds the rows and columns that move.
  await check(sub('Call Range("B2:B4").Sort(Range("B2"), xlDescending, Header:=xlNo)'), sorted([[1], [2], [1]], [1, 0, 2], 1, 1), book(grid))
  await check(sub('Call Cells(1, 1).Resize(4, 2).Sort(Cells(1, 2), xlAscending, Header:=xlNo)'), sorted(grid, [1, 3, 2, 0]), book(grid))

  // Text compares without case, and equal text keeps its order.
  const letters = [['b'], ['B'], ['a'], ['A 1'], ['10'], ['9']]
  await check(sub('Call Range("A1:A6").Sort(Range("A1"), xlAscending, Header:=xlNo)'), sorted(letters, [4, 5, 2, 3, 0, 1]), book(letters))
  await check(sub('Call Range("A1:A6").Sort(Range("A1"), xlDescending, Header:=xlNo)'), sorted(letters, [0, 1, 3, 2, 5, 4]), book(letters))
  // Numbers come before text going up and after it going down. A blank is last both ways.
  const mixed = [['x'], [2], [null], ['A'], [1], [-3.5]]
  await check(sub('Call Range("A1:A6").Sort(Range("A1"), xlAscending, Header:=xlNo)'), sorted(mixed, [5, 4, 1, 3, 0, 2]), book(mixed))
  await check(sub('Call Range("A1:A6").Sort(Range("A1"), xlDescending, Header:=xlNo)'), sorted(mixed, [0, 3, 1, 4, 5, 2]), book(mixed))
  // Blank cells beside the key move with their rows.
  const sparse = [[2, null], [1, 'k'], [null, 'z']]
  await check(sub('Call Range("A1:B3").Sort(Range("A1"), xlAscending, Header:=xlNo)'), sorted(sparse, [1, 0, 2]), book(sparse))

  // Later statements see the new order, and a second sort starts from it.
  await check(sub('Call Range("A1:B4").Sort(Range("A1"), xlAscending, Header:=xlNo)\nMsgBox Range("A3").Value'),
    { messages: ['c'], value: null, changes: moved(grid, [1, 2, 0, 3]) }, book(grid))
  await check(sub('Call Range("A1:B4").Sort(Range("A1"), xlAscending, Header:=xlNo)\nRange("C1").Value = Range("B1").Value + Range("B4").Value'),
    done({ changes: [...moved(grid, [1, 2, 0, 3]), [0, 0, 2, 2]] }), book(grid))
  // Formats that are the same down a column stay where they are.
  await check(sub('Call Range("A1:A2").Sort(Range("A1"), xlAscending, Header:=xlNo)'), done({ changes: [[0, 0, 0, 45000], [0, 1, 0, 45001]] }),
    { workbook: [['Data', [[1, 1, DATE, 45001], [2, 1, DATE, 45000]]]] })
  // Another sheet sorts by its own cells.
  await check(sub('Call Worksheets("Other").Range("A1:A2").Sort(Worksheets("Other").Range("A1"), xlAscending, Header:=xlNo)'),
    done({ changes: [[1, 0, 0, 1], [1, 1, 0, 2]] }), { workbook: [['Data', []], ['Other', cells([[2], [1]])]] })

  // Refused before any cell changes.
  for (const [body, feature, options] of [
    ['Call Range("A1:B4").Sort(Range("C1"), xlAscending, Header:=xlNo)', 'sort key', book(grid)],
    ['Call Range("A1:B4").Sort(Range("A5"), xlAscending, Header:=xlNo)', 'sort key', book(grid)],
    ['Call Range("A1:B4").Sort(Range("B1:B2"), xlAscending, Header:=xlNo)', 'sort key', book(grid)],
    ['Call Range("A1:B4").Sort(Worksheets("Other").Range("B1"), xlAscending, Header:=xlNo)', 'sort key',
      { workbook: [['Data', cells(grid)], ['Other', []]] }],
    ['Call Range("A1").Sort(Range("A1"), xlAscending, Header:=xlNo)', 'sort range', book(grid)],
    ['Call Range("A1:B4").Sort(Range("B1"), xlAscending, Header:=xlNo)', 'unavailable cell', book(grid.slice(0, 3), [[4, 1, 2, null]])],
    ['Call Range("A1:B4").Sort(Range("B1"), xlAscending, Header:=xlNo)', 'sort cell', book(grid.slice(0, 3), [[4, 1, UNSAFE, 'd'], [4, 2, 0, 1]])],
    ['Call Range("A1:B4").Sort(Range("B1"), xlAscending, Header:=xlNo)', 'sort format', book(grid.slice(0, 3), [[4, 1, 0, 'd'], [4, 2, DATE, 45000]])],
    ['Call Range("A1:B4").Sort(Range("B1"), xlAscending, Header:=xlNo)', 'sort key type', book(grid.slice(0, 3), [[4, 1, 0, 'd'], [4, 2, 0, true]])],
    ['Call Range("A1:B4").Sort(Range("A1"), xlAscending, Header:=xlNo)', 'sort key text', book(grid.slice(0, 3), [[4, 1, 0, 'a-b']])],
    ['Call Range("A1:B4").Sort(Range("A1"), xlAscending, Header:=xlNo)', 'sort key text', book(grid.slice(0, 3), [[4, 1, 0, 'caf\u00e9']])],
    ['Call Range("A1:B4").Sort(Range("A1"), xlAscending, Header:=xlNo)', 'sort key text', book(grid.slice(0, 3), [[4, 1, 0, '']])],
    ['Call Range("A1:B4").Sort(Range("A1"), xlAscending, Header:=xlNo)', 'sort key text', book(grid.slice(0, 3), [[4, 1, WRITTEN, '12']])],
    ['Range("A4").Value = "12"\nCall Range("A1:B4").Sort(Range("A1"), xlAscending, Header:=xlNo)', 'sort key text', book(grid)],
    ['Call Range("A1:B4").Sort(Range("B1"), xlAscending, Header:=xlNo)', 'sheet layout', { workbook: [['Data', cells(grid), true]] }],
    ['Call Range("A1:D2").Sort(Range("A1"), xlAscending, Header:=xlNo)', 'table rows',
      { workbook: [['Data', [...cells([[2], [1]]), [1, 4, 1, 'H'], [2, 4, 0, 5]]]], tables: [[0, 'T', 1, 4, 2, 4, ['H']]] }],
    ['Call Range("A1:B4").Sort(Range("B1"), xlGuess)', 'member', book(grid)],
    ['Call Range("A1:B4").Sort(Range("B1"), 1)', 'member', book(grid)],
    ['Range("A1:B4").Sort Key1:=Range("B1"), Order1:=xlAscending, Header:=xlGuess', '', book(grid)],
  ]) await check(sub(body), unsupported(feature), options)
  // A formula is read-only even when the sort would leave it in place.
  await check(sub('Call Range("A1:B4").Sort(Range("B1"), xlAscending, Header:=xlNo)'), 'MacroProtectionError (read-only cell',
    book(grid.slice(0, 3), [[4, 1, 1, 'd'], [4, 2, 0, 1]]))
  await check(sub('Call Range("A1:A4097").Sort(Range("A1"), xlAscending, Header:=xlNo)'), 'MacroLimitError (range elements', book(grid))
  // A text written by this run may be elsewhere in the row, as only the key decides the order.
  await check(sub('Range("A2").Value = "x-1"\nCall Range("A1:B2").Sort(Range("B1"), xlAscending, Header:=xlNo)'),
    done({ changes: [[0, 1, 0, 'c'], [0, 0, 0, 'x-1'], [0, 0, 1, 1], [0, 1, 1, 3]] }), book(grid.slice(0, 2)))
  // One run can change a thousand cells. A sort that needs more changes none.
  const reversed = Array.from({ length: 1002 }, (_, i) => [1002 - i])
  await check(sub('Call Range("A1:A1002").Sort(Range("A1"), xlAscending, Header:=xlNo)'), 'MacroLimitError (writes', book(reversed))
  await check(sub('Dim x As Long\nx = Range("A1:B4").Sort(Range("B1"), xlAscending)'), 'MacroUnsupportedError', book(grid))

  // AutoFilter keeps the first row and each row whose field cell holds the criterion.
  const sales = [['Region', 'Qty'], ['East', 1], ['west', 2], ['EAST', 3], ['North', 2], [null, 2]]
  const shown = (...hidden) => done({ filter: [0, 0, 0, 5, 1, ...hidden] })
  await check(sub('Range("A1:B6").AutoFilter 1, "east"'), shown(2, 4, 5), book(sales))
  await check(sub('Call Range("A1:B6").AutoFilter(1, "East")'), shown(2, 4, 5), book(sales))
  await check(sub('Call Range("A1:B6").AutoFilter(Field:=2, Criteria1:=2)'), shown(1, 3), book(sales))
  await check(sub('Range("A1:B6").AutoFilter Field:=2, Criteria1:=2.0'), shown(1, 3), book(sales))
  await check(sub('Dim n As Long\nn = 1\nRange("A1:B6").AutoFilter n + 1, n * 3'), shown(1, 2, 4, 5), book(sales))
  await check(sub('Range("A1:B6").AutoFilter 1, "South"'), shown(1, 2, 3, 4, 5), book(sales))
  await check(sub('Range("A1:B6").AutoFilter 1, "SKU-31"'), shown(1, 2, 3, 4, 5), book(sales))
  // A formula's value is compared like any other, and nothing is written.
  await check(sub('Range("A1:A3").AutoFilter 1, 7'), done({ filter: [0, 0, 0, 2, 0, 2] }),
    { workbook: [['Data', [[1, 1, 0, 'N'], [2, 1, 1, 7], [3, 1, 1, 8]]]] })
  // The rectangle sets the header row and the first field.
  await check(sub('Range("B2:B6").AutoFilter 1, 2'), done({ filter: [0, 1, 1, 5, 1, 3] }), book(sales))
  // A filter sees the rows where an earlier sort left them.
  await check(sub('Call Range("A1:B4").Sort(Range("A1"), xlAscending, Header:=xlNo)\nRange("A1:B4").AutoFilter 1, "c"'),
    done({ changes: moved(grid, [1, 2, 0, 3]), filter: [0, 0, 0, 3, 1, 1, 3] }), book(grid))
  for (const ambiguous of ['1,000', '$5', '(5)', '1/2/2026', 'Jan 5'])
    await check(sub('Range("A1:B6").AutoFilter 2, "' + ambiguous + '"'), unsupported('filter criterion'), book(sales))
  // A handler cannot turn a failed sort or a blocked access into success.
  await check(sub('On Error Resume Next\nMsgBox "discard"\nRange("A1:B4").Sort Range("B1"), xlAscending, Header:=xlNo'),
    'MacroProtectionError (read-only cell', book(grid.slice(0, 3), [[4, 1, 1, 'd'], [4, 2, 0, 1]]))
  await check(sub('On Error Resume Next\nRange("A1:B6").AutoFilter 1, "East"\nMsgBox Range("A2").Value'),
    unsupported('filtered sheet'), book(sales))
  // Each captured receiver occupies one ordinary operand slot.
  await check(sub('With Range("A1:B4")\n.Sort Key1:=Range("B1"), Order1:=xlAscending, Header:=xlNo\nEnd With'),
    sorted(grid, [1, 3, 2, 0]), book(grid))
  await check(sub('With Range("A1:B6")\nCall .AutoFilter(Field:=1, Criteria1:="East")\nEnd With'), shown(2, 4, 5), book(sales))
  await check(sub('With ActiveSheet\n.AutoFilter 1, "East"\nEnd With'), unsupported('member'), book(sales))
  // Resolve a range, then run a helper that filters its sheet before the
  // function reads it. Capturing the range cannot preserve access.
  for (const expression of ['CountIf(Range("A2:A3"), Hide())', 'Index(Range("A2:A3"), Hide())'])
    await check(sub('Dim n As Double\nn = WorksheetFunction.' + expression) +
      '\nFunction Hide() As Long\nRange("A1:A3").AutoFilter 1, 7\nHide = 1\nEnd Function',
      unsupported('filtered sheet'), book([['Amount'], [1], [7]]))
  await check(sub('Dim cell As Range\nFor Each cell In Range("A2:A3")\nRange("A1:B6").AutoFilter 1, "East"\nNext cell'),
    unsupported('filtered sheet'), book(sales))
  // Another sheet stays usable after the filter.
  await check(sub('Range("A1:B6").AutoFilter 1, "East"\nWorksheets("Other").Range("A1").Value = 5'),
    { messages: [], value: null, changes: [[1, 0, 0, 5]], filter: [0, 0, 0, 5, 1, 2, 4, 5] },
    { workbook: [['Data', cells(sales)], ['Other', []]] })

  for (const [body, feature, options = book(sales)] of [
    ['Range("A1:B6").AutoFilter 0, "East"', 'filter field'],
    ['Range("A1:B6").AutoFilter 3, "East"', 'filter field'],
    ['Range("A1:B6").AutoFilter 1.5, "East"', 'filter field'],
    ['Range("A1:B6").AutoFilter "1", "East"', 'filter field'],
    ['Range("A1:B6").AutoFilter 1, "E*"', 'filter criterion'],
    ['Range("A1:B6").AutoFilter 1, "Ea?t"', 'filter criterion'],
    ['Range("A1:B6").AutoFilter 1, "=East"', 'filter criterion'],
    ['Range("A1:B6").AutoFilter 1, "<>East"', 'filter criterion'],
    ['Range("A1:B6").AutoFilter 1, ""', 'filter criterion'],
    ['Range("A1:B6").AutoFilter 1, " East"', 'filter criterion'],
    ['Range("A1:B6").AutoFilter 2, "2"', 'filter criterion'],
    ['Range("A1:B6").AutoFilter 2, "1e3"', 'filter criterion'],
    ['Range("A1:B6").AutoFilter 1, "true"', 'filter criterion'],
    ['Range("A1:B6").AutoFilter 1, True', 'filter criterion'],
    ['Range("A1:B6").AutoFilter 1, 2', 'filter value'],
    ['Range("A1:B6").AutoFilter 2, 2', 'filter value', { workbook: [['Data', [...cells(sales.slice(0, 5)), [6, 2, 0, true]]]] }],
    ['Range("A1:B6").AutoFilter 1, "East"', 'filter value', { workbook: [['Data', [...cells(sales.slice(0, 5)), [6, 1, 0, 'caf\u00e9']]]] }],
    ['Range("A1:B6").AutoFilter 2, 2', 'filter format', { workbook: [['Data', [...cells(sales.slice(0, 5)), [6, 2, DATE, 45000]]]] }],
    ['Range("A1:B6").AutoFilter 2, 2', 'filter format', { workbook: [['Data', [...cells(sales.slice(0, 5)), [6, 2, UNSAFE, 2]]]] }],
    ['Range("A1:B6").AutoFilter 2, 2', 'unavailable cell', { workbook: [['Data', [...cells(sales.slice(0, 5)), [6, 2, 2, null]]]] }],
    ['Range("A1:B1").AutoFilter 1, "East"', 'filter range'],
    ['Range("A1:B6").AutoFilter 1, "East"', 'sheet layout', { workbook: [['Data', cells(sales), true]] }],
    ['Range("A1:B6").AutoFilter 1, "East"\nRange("A1:B6").AutoFilter 2, 2', 'filtered sheet'],
    ['Range("A1:B6").AutoFilter 1, "East"\nWorksheets("Other").Range("A1:A2").AutoFilter 1, 2', 'second filter',
      { workbook: [['Data', cells(sales)], ['Other', cells([['N'], [2]])]] }],
    ['Range("A1:B6").AutoFilter 1, "East"\nRange("D1").Value = 1', 'filtered sheet'],
    ['Range("A1:B6").AutoFilter 1, "East"\nMsgBox Range("A1").Value', 'filtered sheet'],
    ['Range("A1:B6").AutoFilter 1, "East"\nRange("D1").ClearContents', 'filtered sheet'],
    ['Range("A1:B6").AutoFilter 1, "East"\nCall Range("A2:B6").Sort(Range("B2"), xlAscending, Header:=xlNo)', 'filtered sheet'],
    ['Range("A1:B6").AutoFilter 1, "East"\nDim x As Double\nx = WorksheetFunction.Sum(Range("B2:B6"))', 'filtered sheet'],
    ['Range("A1:B2").AutoFilter 1, "x"', 'table rows',
      { workbook: [['Data', [[1, 1, 1, 'H'], [2, 1, 0, 'x']]]], tables: [[0, 'T', 1, 1, 2, 1, ['H']]] }],
  ]) await check(sub(body), unsupported(feature), options)
  await check(sub('Range("A1:A4097").AutoFilter 1, "East"'), 'MacroLimitError (range elements', book(sales))
  await check(sub('Dim x As Long\nx = Range("A1:B6").AutoFilter(1, "East")'), 'MacroUnsupportedError', book(sales))
}
