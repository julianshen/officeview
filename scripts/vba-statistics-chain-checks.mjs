// Raw postfix inputs exercise validation independently of the formula planner.
// The harness dispatches each case to the isolated worker after a click.
export async function statisticsChainChecks(check) {
  const source = 'Function Id(ByVal n As Double) As Double\nId = n\nEnd Function'
  const test = (chain, expected) => check(source, expected, { chain })
  const id = [2, 'Id', 1], n = x => [0, x], text = x => [11, x]
  const rect = (width, ...items) => [...items.map(x => Array.isArray(x) ? x : typeof x === 'string' ? text(x) : n(x)),
    [8, items.length / width, width]]
  const avg = [12, 4, 2], avgIf = [12, 4, 3], avgIfs = [12, 5, 3], min = [12, 6, 3], max = [12, 7, 3]
  const run = (ops, expected) => test([[...ops, id]], typeof expected === 'number' ? [expected] : expected)
  const values = rect(2, -8, 4, 10, 0)
  const category = rect(2, 'East', 'West', 'east', 'EAST')
  const east = [...category, text('east')], missing = [...category, text('South')]
  await run([...values, text('>=0'), avg], 4.66666666666667)
  await run([...east, ...values, avgIf], 0.666666666666667)
  await run([...values, ...east, avgIfs], 0.666666666666667)
  await run([...values, ...east, ...values, text('>0'), [12, 5, 5]], 10)
  await run([...values, ...east, min], -8)
  await run([...values, ...east, max], 10)
  await run([...values, ...east, ...values, text('>0'), [12, 6, 5]], 10)
  await run([...values, ...east, ...values, text('<0'), [12, 7, 5]], -8)
  for (const op of [min, max]) await run([...values, ...missing, op], 0)
  await run([...values, n(123), avg], 'MacroRuntimeError (division by zero')
  await run([...missing, ...values, avgIf], 'MacroRuntimeError (division by zero')
  await run([...values, ...missing, avgIfs], 'MacroRuntimeError (division by zero')
  await run([...rect(1, 1e308, 1e308), text('>0'), avg], 'MacroRuntimeError (overflow')
  // A preceding formula supplies a matching zero. It contributes to the denominator.
  await test([[n(0), id], [...rect(1, [1, 0], 9), text('>=0'), avg, id]], [0, 4.5])
  await run([...values, ...values, ...east, max, avg], 10)
  const pairs = Array.from({ length: 8 }, () => east).flat()
  for (const [kind, value] of [[5, 0.666666666666667], [6, -8], [7, 10]])
    await run([...values, ...pairs, [12, kind, 17]], value)
  await run([...rect(1, ...Array(1024).fill(5)), text('>0'), avg], 5)
  await test([[...values, ...east, max]], 'MacroUnsupportedError (chain function')

  // Reject malformed plans before evaluating a division by zero in cell one.
  const refuse = (ops, reason) => test([[n(1), n(0), [6]], [...ops, id]], 'MacroUnsupportedError (' + reason)
  for (const [kind, argc] of [[4, 1], [4, 4], [5, 2], [6, 4], [7, 19], [8, 3], [0xffffffff, 3]])
    await refuse([...values, ...east, [12, kind, argc]], 'aggregate arguments')
  await refuse([...east, avg], 'aggregate type')
  await refuse([...east, ...category, avgIf], 'aggregate type')
  for (const op of [avgIfs, min, max]) {
    await refuse([...category, ...east, op], 'aggregate type')
    await refuse([...rect(2, -8, 'bad', 10, 0), ...east, op], 'aggregate type')
    await refuse([...rect(1, 1, 2, 3, 4), ...east, op], 'aggregate shape')
    await refuse([...values, ...category, text('10'), op], 'aggregate type')
    await refuse([n(1), ...east, op], 'aggregate operands')
    await refuse([...values, ...category, ...values, op], 'aggregate operands')
    await refuse([op], 'chain operands')
  }
}
