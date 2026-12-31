// Synthetic, whole-day examples. Only test-macro-worker's isolated host
// may invoke these procedures. Each check uses a new confirmed run.
export async function dateChecks(check, sub) {
  const fn = (body, type = 'Long', params = '') => 'Function Main(' + params + ') As ' + type + '\n' + body + '\nEnd Function'
  const pure = { pure: true }
  const result = value => ({ messages: [], value })
  const edit = (...changes) => ({ messages: [], value: null, changes })

  for (const [expression, expected] of [
    ['Year(#1/1/0100#)', 100], ['Day(#12/31/9999#)', 31],
    ['Year(DateSerial(2026, 0, 15))', 2025], ['Day(DateSerial(2024, 3, 0))', 29],
    ['Month(DateSerial(2023, 14, 29))', 2], ['Day(DateSerial(1900, 2, 29))', 1],
    ['Year(DateSerial(2024, -12, 31))', 2022], ['Day(DateSerial(2024, 3, -1))', 28],
    ['Weekday(#12/30/1899#)', 7], ['Weekday(#12/31/1899#)', 1],
    ['Weekday(#2/29/2024#)', 5], ['Weekday(#12/29/1899#)', 6],
    ['Day(DateAdd("m", 1, #1/31/2024#))', 29], ['Day(DateAdd("M", -1, #3/31/2100#))', 28],
    ['Day(DateAdd("q", 1, #11/30/1999#))', 29], ['Day(DateAdd("yyyy", 1, #2/29/2024#))', 28],
    ['Year(DateAdd("y", -1, #1/1/2024#))', 2023], ['Day(DateAdd("d", 1, #2/28/1900#))', 1],
    ['DateDiff("d", #1/1/0100#, #12/31/9999#)', 3615899],
    ['DateDiff("y", #3/1/2024#, #2/28/2024#)', -2],
    ['DateDiff("m", #1/31/2025#, #2/1/2025#)', 1],
    ['DateDiff("q", #4/1/2025#, #3/31/2025#)', -1],
    ['DateDiff("YYYY", #12/31/1999#, #1/1/2000#)', 1],
    ['DateDiff("d", CDate(-657434), #1/1/0100#)', 0],
    ['DateDiff("d", CDate(2958465), #12/31/9999#)', 0],
    ['Day(CDate(60))', 28], ['Day(CDate(0))', 30], ['Day(CDate(#1/15/2000#))', 15],
    ['Month(#1/31/2024# + 1)', 2], ['Day(1 + #2/28/2000#)', 29], ['Year(#1/1/2024# - 1)', 2023],
  ]) await check(fn('Main = ' + expression), result(expected), pure)

  await check(fn('Main = #3/1/1900# - #2/28/1900#', 'Double'), result(1), pure)
  await check(fn('Main = #1/1/2000# < #1/1/2001#', 'Boolean'), result(true), pure)
  await check(fn(`Dim a() As Date
Dim v As Variant
Dim fixedDates(1 To 2) As Date
ReDim a(1 To 1)
a(1) = #2/28/2024#
ReDim Preserve a(1 To 2)
If a(2) <> #12/30/1899# Then
Main = -1
Exit Function
End If
a(2) = a(1) + 1
For Each v In a
Main = Main + Day(v)
Next
fixedDates(1) = a(2)
Erase a
Erase fixedDates
Main = Main + Day(fixedDates(1))`), result(87), pure)
  await check(fn(`Dim d As Date
d = #1/31/2024#
Main = Advance(d) + Day(d)`) + `
Private Function Advance(ByRef due As Date, Optional ByVal cutoff As Date = #2/29/2024#) As Long
due = DateAdd("m", 1, due)
If due = cutoff Then
Advance = 100
End If
End Function`, result(129), pure)
  await check(fn(`Select Case #2/29/2024#
Case #1/1/2024#
Main = 1
Case #2/1/2024# To #2/29/2024#
Main = 2
Case Is > #3/1/2024#
Main = 3
End Select`), result(2), pure)

  for (const [expression, reason] of [
    ['#2/29/1900#', 'MacroUnsupportedError (date value'],
    ['#2/29/24#', 'MacroUnsupportedError (date literal'],
    ['CDate("1/1/2025")', 'MacroUnsupportedError (date argument'],
    ['CDate(0.5)', 'MacroUnsupportedError (date precision'],
    ['CDate(-657435)', 'MacroRuntimeError (date range'],
    ['CDate(2958466)', 'MacroRuntimeError (date range'],
    ['DateSerial(99,1,1)', 'MacroUnsupportedError (date year'],
    ['DateSerial(100,1,0)', 'MacroRuntimeError (date range'],
    ['DateSerial(2024,32768,1)', 'MacroRuntimeError (date range'],
    ['DateSerial(2024,1,-32769)', 'MacroRuntimeError (date range'],
    ['DateSerial(2024,1.5,1)', 'MacroUnsupportedError (date argument'],
    ['DateAdd("d", 1, #12/31/9999#)', 'MacroRuntimeError (date range'],
    ['DateAdd("m", -1, #1/1/0100#)', 'MacroRuntimeError (date range'],
    ['DateAdd("q", 2147483647, #1/1/2000#)', 'MacroRuntimeError (date range'],
    ['DateAdd("h", 1, #1/1/2024#)', 'MacroUnsupportedError (date interval'],
    ['DateDiff("ww", #1/1/2024#, #1/2/2024#)', 'MacroUnsupportedError (date interval'],
    ['Year(45351)', 'MacroUnsupportedError (date argument'],
    ['Day(#1/1/2024#, 1)', 'MacroUnsupportedError (built-in signature'],
    ['#1/1/2024# + 0.5', 'MacroUnsupportedError (date operator'],
    ['#1/1/2024# = 1', 'MacroUnsupportedError (date comparison'],
    ['#1/1/0100# - 1', 'MacroRuntimeError (date range'],
    ['#12/31/9999# + 1', 'MacroRuntimeError (date range'],
  ]) await check(fn('Main = ' + expression, 'Variant'), reason, pure)
  for (const name of ['Now', 'Date', 'Time', 'DateValue', 'Timer']) {
    await check(fn('If False Then\nMain = ' + name + '()\nEnd If'), 'MacroUnsupportedError', pure)
  }
  await check(fn('Select Case #1/1/2024#\nCase 1\nEnd Select'), 'MacroUnsupportedError (incompatible Case literals', pure)
  await check(fn('Select Case #1/1/2024#\nCase #1/1/2024#, 1\nEnd Select'), 'MacroUnsupportedError (mixed Case literals', pure)
  await check(fn('Main = 3', 'Long', 'Optional ByVal d As Date = 0'), 'MacroUnsupportedError (Optional default type', pure)
  await check(sub('Cells(1,1).Value = 5\nMsgBox "discard"\nDim d As Date\nd = DateSerial(10000,1,1)'), 'MacroRuntimeError (date range')

  // Worksheet serials differ from calendar days before March 1900 and
  // throughout a 1904 workbook. A date bit on a cell is independent of protection.
  for (const [epoch, serial, next] of [[0, 59, 61], [0, 45351, 45352], [1, 43889, 43890], [1, 0, 1]]) {
    const options = { epoch, workbook: [['Data', [[1,1,4,serial],[1,2,4,null]]]] }
    await check(sub(`Dim due As Date
due = Range("A1").Value
Range("B1").Value = DateAdd("d", 1, due)
Range("C1").Value = Range("A1").Value2
Range("D1").Value = Day(Range("B1").Value)
Range("E1").Value = Range("B1").Value2`),
      edit([0,0,1,next],[0,0,2,serial],[0,0,3,serial === 0 ? 2 : 1],[0,0,4,next]), options)
    // A Sub's write is shifted into the 1904 system. A function's returned
    // Date is not: Excel puts the automation serial in the cell (V58).
    await check(fn('Main = startDay + 1', 'Date', 'ByVal startDay As Date'), result(epoch ? next + 1462 : next), { pure: true, epoch, args: [serial] })
  }
  // A date format affects numbers only. It survives overwrites and clearing.
  await check(sub(`Range("B1").Value = Range("A1").Value
Range("A1").Value = True
Range("C1").Value = Range("A1").Value
Range("A1").ClearContents
Range("D1").Value = IsEmpty(Range("A1").Value)
Range("A1").Value2 = 59
Range("E1").Value = Day(Range("A1").Value)`),
    edit([0,0,1,"pending"],[0,0,0,59],[0,0,2,true],[0,0,3,true],[0,0,4,28]),
    { workbook: [['Data', [[1,1,4,'pending']]]] })
  await check(sub('Range("B1").Value = Range("A1").Value'), 'MacroUnsupportedError (unavailable cell',
    { workbook: [['Data', [[1,1,6,null]]]] })
  await check(sub('Range("B1").Value = 1'), 'MacroProtectionError (cell state', { workbook: [['Data', [[1,1,7,null]]]] })
  await check(sub('Range("B1").Value = 1'), 'MacroUnsupportedError (worksheet date', { workbook: [['Data', [[1,1,4,60]]]] })
  await check(fn('Main = #12/31/9999#', 'Date'), result(2958465), pure)
  await check(fn('Main = #12/31/9999#', 'Date'), 'MacroUnsupportedError (worksheet date', { pure: true, epoch: 1 })
  await check(fn('Main = #12/31/5999#', 'Date'), result(1497495), { pure: true, epoch: 1 })
  await check(fn('Main = #1/1/1900#', 'Date'), result(1), pure)
  await check(fn('Main = #1/1/1904#','Date'), result(1462), { pure: true, epoch: 1 })
  await check(fn('Main = #12/30/1899#','Date'), result(0), { pure: true, epoch: 1 })
  await check(fn('Main = #12/29/1899#','Date'), 'MacroUnsupportedError (worksheet date', { pure: true, epoch: 1 })
  for (const [epoch, serial] of [[0, 60], [0, 0], [0, 2958466], [1, -1], [1, 2957004], [0, 61.5]]) {
    await check(fn('Main = Year(d)', 'Long', 'ByVal d As Date'), 'MacroUnsupportedError (worksheet date', { pure: true, epoch, args: [serial] })
  }
  await check(fn('Main = #12/31/1903#', 'Date'), result(1461), { pure: true, epoch: 1 })
  await check(sub('Range("A1").Value = 60'), 'MacroUnsupportedError (worksheet date', { workbook: [['Data', [[1,1,4,61]]]] })
  await check(sub('Range("A1").Value = #1/1/2024#'), 'MacroProtectionError (read-only cell', { workbook: [['Data', [[1,1,5,61]]]] })
  await check(sub('Range("A1").Value = 1'), 'MacroProtectionError (date system', { epoch: 2 })
}
