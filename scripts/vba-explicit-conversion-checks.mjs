// Checks are run by the same confirmed, isolated host as the currency cases.
export async function explicitConversionChecks(check, sub) {
  const fn = (expr, type = 'Double') => 'Function Main() As ' + type + '\nMain = ' + expr + '\nEnd Function'
  const good = (expr, expected, type) => check(fn(expr, type), { messages: [], value: expected }, { pure: true })
  const bad = (expr, feature) => check(fn(expr, 'Variant'), 'MacroUnsupportedError (' + feature, { pure: true })
  for (const [expr, expected] of [
    ['CDbl(1.25)', 1.25], ['CDbl(300)*200', 60000], ['CDbl(2000000000)*3', 6000000000],
    ['CDbl(0.0001@)', 0.0001], ['CDbl(-1.25@)+0.5', -0.75],
    ['CDbl(True)', -1], ['CDbl(False)', 0], ['CDbl(CBool(-9))', -1],
  ]) await good(expr, expected)
  await bad('CDbl(922337203685477.5807@)', 'numeric precision')

  for (const [input, expected] of [
    ['False',false], ['True',true], ['0',false], ['-2',true], ['1.25',true], ['0.0',false],
    ['0@',false], ['-0.0001@',true], ['922337203685477.5807@',true],
  ]) await good('CBool(' + input + ')', expected, 'Boolean')

  for (const [input, expected] of [
    ['True','True'], ['False','False'], ['Empty',''], ['"007"','007'], ['"客户"','客户'],
    ['-12','-12'], ['0','0'], ['CInt(-32768)','-32768'], ['CLng(-2147483648.0)','-2147483648'],
    ['20.0','20'], ['2147483647','2147483647'], ['-31@','-31'],
  ]) await good('CStr(' + input + ')', expected, 'String')
  await good('"INV-" & CStr(CLng(12.5))', 'INV-12', 'String')
  for (const name of ['CBool','CDbl','CStr']) {
    for (const args of ['', '1, 2']) await bad(name + '(' + args + ')', 'built-in signature')
    await bad(name + '(#12/31/2026#)', name + ' argument')
    await check(sub('Dim ' + name + ' As Long'), 'MacroUnsupportedError (ambiguous declaration')
  }
  for (const name of ['CDbl','CBool']) {
    for (const arg of ['"1"', '"True"', '"1,25"', 'Empty']) await bad(name + '(' + arg + ')', name + ' argument')
  }
  for (const arg of ['0.1', '-1.5@', '2147483648.0','922337203685477.5807@'])
    await bad('CStr(' + arg + ')', 'CStr argument')

  const total = 'Function Total(ByVal units As Long) As Double\n' +
    'If CBool(units) Then\nTotal = CDbl(units) * 3\nEnd If\nEnd Function'
  await check(total, [1000000000,3000000000], { chain: [[[0,1000000000]],[[1,0],[2,'Total',1]]] })
  await check(total, [0], { chain: [[[0,0],[2,'Total',1]]] })
  await check('Function Main(Optional ByVal v As Variant) As String\nMain = CStr(v)\nEnd Function',
    'MacroUnsupportedError (missing argument', { pure: true })
  await check(sub('If CBool(Range("A1").Value2) Then\nRange("B1").Value2 = "PO-" & CStr(Range("A2").Value2)\nEnd If'),
    { messages: [], value: null, changes: [[0,0,1,'PO-12']] }, { workbook: [['Data', [[1,1,0,1],[2,1,0,12]]]] })
  await check(sub('Range("A1").Value2 = 7\nMsgBox "discard"\nRange("B1").Value2 = CDbl("1.3")'),
    'MacroUnsupportedError (CDbl argument')
}
