// A skipped cell carries no value. Only a range consumed by a statistic may contain one.
export async function summaryChainChecks(check) {
  const source = 'Function Id(ByVal n As Double) As Double\nId = n\nEnd Function'
  const id = [2, 'Id', 1], n = v => [0, v], ref = i => [1, i], skip = [18]
  const rect = (width, ...cells) => [...cells.map(v => Array.isArray(v) ? v : n(v)), [8, cells.length / width, width]]
  const average = [17, 0, 1], min = [17, 1, 1], max = [17, 2, 1], count = [17, 3, 1]
  const test = (chain, expected) => check(source, expected, { chain })
  const run = (ops, result) => test([[...ops, id]], typeof result === 'number' ? [result] : result)
  const sparse = rect(2, 0, skip, skip, 10), empty = rect(1, skip, skip)
  await run([...sparse, average], 5)
  await run([...sparse, count], 2)
  await run([...rect(1, skip, 6, 7), min], 6)
  await run([...rect(1, skip, -6, -7), max], -6)
  await run([...empty, average], 'MacroRuntimeError (division by zero')
  for (const fn of [min, max, count]) await run([...empty, fn], 0)
  await run([...sparse, ...rect(3, 4, skip, 6), ...empty, [17, 0, 3]], 5)
  await run([...sparse, count, ...sparse, average, [3]], 7)
  await test([[n(6), id], [...rect(1, ref(0), skip, 4), average]], [6, 5])
  await run([...rect(1, 1, 1, 0), average], 0.666666666666667)
  const big = rect(1, 1e308, 1e308)
  await run([...big, average], 'MacroRuntimeError (overflow')
  await run([...big, count], 2)
  await run([...big, max], 1e308)
  await run([...rect(1, ...Array(1023).fill(skip), 1), count], 1)
  await run([...rect(1, ...Array(1025).fill(skip)), count], 'MacroLimitError (range elements')
  await run([...Array(30).fill(rect(1, skip, 8)).flat(), [17, 3, 30]], 30)
  const sums = k => Array.from({ length: k }, (_, i) => [...sparse, count, ...(i ? [[3]] : [])]).flat()
  await run(sums(31), 62)
  await run(sums(32), 'MacroLimitError (chain calls')
  await test([[...sparse, count]], 'MacroUnsupportedError (chain function')
  for (const op of [[17, 4, 1], [17, 0, 0], [17, 3, 31], [17, 3, 4294967295]])
    await run([...sparse, op], 'MacroUnsupportedError (summary arguments')
  await run([...sparse, [17, 0, 2]], 'MacroUnsupportedError (chain operands')
  for (const bad of [[n(4)], [[11, 'x']], rect(1, [11, 'x'], skip)])
    await run([...bad, count], 'MacroUnsupportedError (summary operands')

  // A second valid summary must not make a stray marker or a different range safe.
  const refused = 'MacroUnsupportedError (summary input'
  for (const bad of [[skip], [skip, n(2), [3]], [...empty, [15, 1]], [...empty, n(1), [13, 2]],
    [n(1), ...empty, [9]], [...empty, n(0), [12, 1, 2]], [skip, ...sparse, count, [3]]])
    await run(bad, refused)
  await check('Function Total(ByVal data As Range) As Double\nTotal = data.Count\nEnd Function',
    refused, { chain: [[...sparse, [2, 'Total', 1]]] })
  await test([[n(1), n(0), [6]], [ref(0), skip, [3], id]], refused)
}
