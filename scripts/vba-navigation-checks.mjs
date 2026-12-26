// Synthetic E5 navigation fixtures. Run only through test-macro-worker's
// isolated host. Workbook cells are [row, column, state, value], 1-based.
export async function navigationChecks(check) {
  const sub = body => 'Sub Main()\n' + body + '\nEnd Sub'
  const edit = (...changes) => ({ messages: [], value: null, changes })
  const test = (body, expected, options) => check(sub(body), expected, options)

  const grid = { workbook: [['Data', [[1, 1, 0, 1], [1, 2, 0, 2], [2, 1, 0, 3], [2, 2, 0, 4], [1, 4, 0, 10], [2, 4, 0, 20], [4, 1, 0, 99]]]] }
  const six = { workbook: [['Data', [[1, 1, 0, 1], [1, 2, 0, 2], [1, 3, 0, 3], [2, 1, 0, 4], [2, 2, 0, 5], [2, 3, 0, 6]]]] }

  // Offset writes land on the shifted cell, signed and chained.
  await test('Range("A1").Offset(1, 2).Value = 9', edit([0, 1, 2, 9]), grid)
  await test('Range("B2").Offset(-1, -1).Value = 8', edit([0, 0, 0, 8]), grid)
  await test('Range("A1").Offset(1, 1).Offset(1, 1).Value = 7', edit([0, 2, 2, 7]), grid)

  // Offset then Resize: counts and iteration follow the new rectangle.
  await test('Range("D1").Value = Range("A1").Offset(1, 1).Resize(2, 3).Count', edit([0, 0, 3, 6]), six)
  await test(`Dim c As Range
Dim n As Long
For Each c In Range("A1").Resize(2, 3)
n = n + c.Value2
Next c
Range("D1").Value = n`, edit([0, 0, 3, 21]), six)
  await test(`Dim r As Long
r = 3
Range("D1").Value = Range("A1").Resize(r, 2).Count`, edit([0, 0, 3, 6]), six)

  // Out-of-grid shifts and resizes are refused.
  await test('Range("A1").Offset(-1, 0).Value = 1', 'MacroProtectionError (range bounds', grid)
  await test('Range("A1").Offset(0, 16384).Value = 1', 'MacroProtectionError (range bounds', grid)
  await test('Range("A1").Resize(0, 1).Value = 1', 'MacroProtectionError (range bounds', grid)
  await test('Range("XFD1").Resize(1, 2).Value = 1', 'MacroProtectionError (range bounds', grid)

  // UsedRange spans the bounding box of every used cell, gaps included.
  await test('Range("F1").Value = Worksheets("Data").UsedRange.Count', edit([0, 0, 5, 16]), grid)
  await test(`Dim c As Range
Dim n As Long
For Each c In Worksheets("Data").UsedRange
If Not IsEmpty(c.Value2) Then
n = n + c.Value2
End If
Next c
Range("F1").Value = n`, edit([0, 0, 5, 139]), grid)

  // CurrentRegion stops at blank rows and columns.
  const regionSum = anchor => `Dim c As Range
Dim n As Long
For Each c In Range("${anchor}").CurrentRegion
n = n + c.Value2
Next c
Range("F1").Value = n`
  await test(regionSum('B2'), edit([0, 0, 5, 10]), grid)
  await test(regionSum('D1'), edit([0, 0, 5, 30]), grid)
  await test(regionSum('A1'), edit([0, 0, 5, 5]), { workbook: [['Data', [[1, 1, 0, 5], [1, 3, 0, 7]]]] })

  // A With receiver is captured once, even when its offset calls a helper.
  const bump = '\nPrivate Function Bump(ByRef i As Long) As Long\ni = i + 1\nBump = i\nEnd Function'
  await check(sub(`Dim i As Long
With Range("A1").Offset(Bump(i), 1)
i = 2
.Value = Bump(i)
.Value = .Value + 1
End With`) + bump, edit([0, 1, 1, 4]), grid)

  // The range-element limit applies to iterated navigation results.
  await test(`Dim c As Range
Dim n As Long
For Each c In Range("A1").Resize(4096, 1)
n = n + 1
Next c
Range("B1").Value = n`, edit([0, 0, 1, 4096]))
  await test('Dim c As Range\nFor Each c In Range("A1").Resize(4097, 1)\nNext', 'MacroLimitError (range elements')

  // A protected cell reached through Offset rolls back the whole run.
  await test(`Range("C1").Value = 99
MsgBox "discard"
Range("A1").Offset(1, 1).Value = 2`, 'MacroProtectionError (read-only cell',
    { workbook: [['Data', [[2, 2, 1, 4]]]] })
  // Distinct worksheet extents and overlay writes. An empty sheet starts
  // at A1, then only its actual records contribute to the used box.
  await test('Range("C1").Value = ActiveSheet.UsedRange.Count', edit([0,0,2,1]))
  await test(`With Worksheets("Out")
.Range("C3").Value = 2
.Range("D5").Value = 1
.Range("C3").ClearContents
Range("B1").Value = .UsedRange.Count
End With`, edit([1,2,2,null], [1,4,3,1], [0,0,1,6]), { workbook: [['Data', []], ['Out', []]] })
  await test('Range("A1").Value = Range("A1:XFD1048576").Count', 'MacroRuntimeError (overflow')
  await test('Range("A1").Value = Range("A1:B2").CurrentRegion.Count', 'MacroUnsupportedError (region source', grid)
  await test('Range("A1").Value = Range("C1").CurrentRegion.Count', 'MacroUnsupportedError (region anchor', grid)
  await test('Range("A1").Value = Range("A1").Offset(0.5, 0).Count', 'MacroUnsupportedError (range index', grid)
  await test('Range("A1").Value = Range("A1").Resize(1, 2147483647).Count', 'MacroProtectionError (range bounds')
  await test('Range("A1").Value = Range("A1").CurrentRegion.Count', 'MacroUnsupportedError (unavailable cell',
    { workbook: [['Data', [[1,1,0,7], [1,2,2,null]]]] })
  await test('Range("D1").Value = Range("A1").CurrentRegion.Count', edit([0,0,3,3]),
    { workbook: [['Data', [[1,1,0,false], [1,2,1,''], [1,3,0,0]]]] })
  const column = n => ({ workbook: [['Data', Array.from({length:n}, (_,i) => [i+1,1,0,i])]] })
  await test('Range("D1").Value = Range("A1").CurrentRegion.Count', edit([0,0,3,4096]), column(4096))
  await test('Range("D1").Value = Range("A1").CurrentRegion.Count', 'MacroLimitError (region cells', column(4097))

  // A diagonal neighbor is part of the region. A blank write is a
  // materialized record for UsedRange but cannot join two regions.
  await test('Range("F1").Value = Range("A1").CurrentRegion.Count', edit([0,0,5,4]),
    { workbook: [['Data', [[1,1,0,1], [2,2,0,2]]]] })
  await test('Range("D5").ClearContents\nRange("B1").Value = ActiveSheet.UsedRange.Count',
    edit([0,4,3,null], [0,0,1,20]), { workbook: [['Data', [[1,1,0,1]]]] })
  await test('Range("C1").Value = Range("A1").CurrentRegion.Count', 'MacroUnsupportedError (blank text',
    { workbook: [['Data', [[1,1,0,1], [1,2,0,'']]]] })
  await check(sub('Range("B1").Value = ActiveSheet.UsedRange.Offset(Extend(), 0).Rows.Count') +
    '\nPrivate Function Extend() As Long\nRange("B10").Value = 7\nExtend = 1\nEnd Function',
    edit([0,9,1,7], [0,0,1,4]), grid)
  await check(sub('Range("A1").Resize(Height(), 2).Value = Range("B1:C1").Value') +
    '\nPrivate Function Height() As Long\nHeight = 1\nEnd Function',
    edit([0,0,0,2], [0,0,1,3]), six)

  // Writes during destination evaluation must never change a delayed copy.
  const change = '\nPrivate Function Shift() As Long\nRange("A1").Value = 8\nShift = 1\nEnd Function'
  await check(sub('Range("A1").Offset(Shift(), 0).Resize(1, 2).Value = Range("A1:B1").Value') + change,
    'MacroUnsupportedError (range source changed', grid)
  await check(sub('Range("A1").Offset(Shift(), 0).Value = Range("A1").Value') + change,
    edit([0,0,0,8], [0,1,0,1]), grid)
  await test(`Dim a() As Variant
a = Range("A1").CurrentRegion.Value2
Range("A1").Offset(0, 5).Resize(2, 2).Value2 = a`,
    edit([0,0,5,1], [0,0,6,2], [0,1,5,3], [0,1,6,4]), grid)
  await test(`Dim cell As Range
For Each cell In Range("Block")
cell.Offset(0, 2).Value2 = cell.Value2
Next cell`, edit([0,0,2,1], [0,1,2,3]), { ...grid, named: [[0, 'Block', 1, 1, 2, 1]] })
  for (const bad of ['Range("A1").Offset(1)', 'Range("A1").Resize(1,2,3)', 'ActiveSheet.CurrentRegion',
    'Range("A1").UsedRange', 'Range("A1").Offset(1,2).Parent']) {
    await test('If False Then\nRange("B1").Value = ' + bad + '.Count\nEnd If', 'MacroUnsupportedError')
  }
}
