// E4 synthetic snapshots. Only the dedicated browser harness dispatches these.
export async function rangeChecks(check) {
  const num = n => [0, n], ref = i => [1, i], call = (name = 'Total', argc = 1) => [2, name, argc]
  const rect = (rows, cols) => [8, rows, cols]
  const pack = (width, ...values) => [...values.map(num), rect(values.length / width, width)]
  const fn = (body, params = 'ByVal items As Range') =>
    'Function Total(' + params + ') As Double\n' + body + '\nEnd Function'
  const run = (source, chain, expected) => check(source, expected, { chain })
  const matrix = pack(3, 1, 2, 3, 4, 5, 6)
  const total = fn(`Dim cell As Range
For Each cell In items
Total = Total * 10 + cell.Value2
Next cell`)
  await run(total, [[...matrix, call()]], [123456])
  await run(total, [[num(3)], [num(1), ref(0), num(5), ref(0), rect(2, 2), call()]], [3, 1353])
  await run(fn('Total = items.Rows.Count * 100 + items.Columns.Count * 10 + items.Count'),
    [[...matrix, call()]], [236])
  await run(fn('Total = items.Cells(2, 1).Value * 10 + items.Cells(1, 3).Value2'), [[...matrix, call()]], [43])
  await run(fn('Total = items.Value * 2 + items.Value2'), [[...pack(1, 2.5), call()]], [7.5])

  // The first rectangle stays on the stack across another worksheet call.
  const two = fn('Total = lefts.Cells(2, 1).Value2 + adjust * rights.Cells(1, 2).Value2',
    'ByVal lefts As Range, ByVal adjust As Double, ByVal rights As Range')
  const scale = 'Function Scale(ByVal block As Range) As Double\nScale = block.Value2 * 2\nEnd Function'
  await run(two + '\n' + scale, [[...matrix, ...pack(1, 5), call('Scale'), ...pack(2, 6, 7), call('Total', 3)]], [74])
  await run(total, [[...pack(1, 1, 2), call(), ...pack(2, 3, 4), call(), [3]],
    [ref(0), num(5), rect(2, 1), call()]], [46, 465])
  const mixed = fn('Total = adjustment + items.Value2 + extra',
    'ByVal adjustment As Double, ByVal items As Range, Optional ByVal extra As Long = 3')
  await run(mixed, [[num(-1), ...pack(1, 3), call('Total', 2)]], [5])
  await run(mixed, [[num(-1), ...pack(1, 3), num(7), call('Total', 3)]], [9])

  const nested = fn(`Dim a As Range
Dim b As Range
For Each a In items
For Each b In items
Total = Total * 10 + Twice(a.Value2) + b.Value
Next
Next`) + '\nPrivate Function Twice(ByVal x As Double) As Double\nTwice = 2 * x\nEnd Function'
  await run(nested, [[...pack(2, 1, 2), call()]], [3456])
  const indices = fn('Total = items.Cells(Pick(1), Pick(2)).Value2') +
    '\nPrivate Function Pick(ByVal n As Long) As Long\nPick = n + 1\nEnd Function'
  await run(indices, [[...matrix, call()]], [6])
  await run(nested, [[...pack(32, ...Array(1024).fill(0)), call()]], 'MacroLimitError (work budget')
  const early = fn('Dim c As Range\nFor Each c In items\nTotal = c.Value2\nExit For\nNext')
  await run(early, [[...matrix, call()]], [1])
  const big = fn('Dim c As Range\nFor Each c In items\nTotal = Total + c.Value2\nNext')
  await run(big, [[...pack(32, ...Array(1024).fill(1)), call()]], [1024])
  await run(big, [[...pack(1, ...Array(1025).fill(1)), call()]], 'MacroLimitError (range elements')
  await run(total, [[num(1), rect(4294967295, 4294967295), call()]], 'MacroLimitError (range elements')

  // Validate the complete plan before even the first arithmetic operation.
  await run(total, [[num(1), num(0), [6]], [ref(0), call()]], 'MacroUnsupportedError (range argument')
  await run(fn('Total = x', 'ByVal x As Long'), [[...matrix, call()]], 'MacroUnsupportedError (range argument')
  for (const [ops, reason] of [
    [[num(1), rect(0, 1), call()], 'range dimensions'],
    [[num(1), rect(1, 0), call()], 'range dimensions'],
    [[num(1), rect(1, 2), call()], 'chain operands'],
    [[num(1), num(2), [3], rect(1, 1), call()], 'range input'],
    [[...matrix, rect(1, 1), call()], 'range input'],
    [[...matrix, call(), rect(1, 1), call()], 'range input'],
    [[...matrix, [7]], 'range operand'],
    [[num(1), ...matrix, [3]], 'range operand'],
    [[...matrix, num(1), [4]], 'range operand'],
    [[...matrix], 'chain result'],
  ]) await run(total, [ops], 'MacroUnsupportedError (' + reason)
  await run(total, [[num(1)], [ref(0), rect(2, 1), call()]], 'MacroUnsupportedError (chain operands')
  await run(total, [[...pack(1, 1), call()], [ref(0), call()]], 'MacroUnsupportedError (range argument')

  // Read-only at bind time even in unchosen branches. No calls through a
  // parameter, ambient sheet reads, writes, aliasing or local range calls.
  for (const statement of [
    'items.Value = 5', 'items.Cells(1,1).Value2 = 5', 'items.ClearContents',
    'Total = Range("A1").Value', 'Total = Cells(1,1).Value', 'Total = ActiveSheet.Range("A1").Value',
    'Total = items.Offset(1,0).Value', 'Total = items.Cells(1,1).Offset(1,0).Value',
    'Total = items', 'Total = items(1)', 'Total = Total(items)', 'Total = Total(1)',
    'Dim c As Range\nFor Each c In items\nc.Value = 2\nNext',
    'Dim c As Range\nFor Each c In items\nNext\nTotal = c.Value2',
  ]) await run(fn('If False Then\n' + statement + '\nEnd If\nTotal = 1'), [[...matrix, call()]], 'MacroUnsupportedError')
  await check(total, 'MacroUnsupportedError (range parameter', { pure: true, name: 'Total', args: [4] })
  const helper = 'Function Main(ByVal n As Double) As Double\nMain = Total(n)\nEnd Function'
  await run(total + '\n' + helper, [[num(1), call('Main')]], 'MacroUnsupportedError (range argument')
  for (const args of ['0,1', '1,0', '-1,1', '1,4', '3,1', '2147483647,1']) {
    await run(fn('Total = items.Cells(' + args + ').Value2'), [[...matrix, call()]], 'MacroProtectionError (range bounds')
  }
  await run(fn('Total = items.Value'), [[...matrix, call()]], 'MacroUnsupportedError (array read')
  await run(fn('Total = items.Cells(1.5,1).Value2'), [[...matrix, call()]], 'MacroUnsupportedError (range index')
}
