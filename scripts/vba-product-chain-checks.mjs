// Reviewed formula streams, including requests the host would never encode.
export async function productChainChecks(check) {
  const source = 'Function Id(ByVal n As Double) As Double\nId = n\nEnd Function'
  const test = (chain, expected) => check(source, expected, { chain })
  const id = [2, 'Id', 1], n = value => [0, value], ref = i => [1, i], product = count => [15, count]
  const rect = (width, ...cells) => [...cells.map(v => Array.isArray(v) ? v : n(v)), [8, cells.length / width, width]]
  const run = (ops, result) => test([[...ops, id]], typeof result === 'number' ? [result] : result)
  const prices = rect(1, 12.25, 8.5, 3.75, 2), weights = rect(1, 2, 1, 4, 3)
  const total = [...prices, ...weights, product(2)]
  await run(total, 54)
  await test([total, [ref(0), n(10), [6], id]], [54, 5.4])
  await test([[n(2), id], [...rect(1, ref(0), -4), ...rect(1, 3, ref(0)), product(2)]], [2, -2])
  await run([...rect(2, 1, 2, 3, 4), product(1)], 10)
  await run([...rect(3, 1, 2, 3, 4, 5, 6), ...rect(3, 6, 5, 4, 3, 2, 1), product(2)], 56)
  await run([...rect(2, 2, 3), ...rect(2, -4, 7), ...rect(2, 0.5, 0), product(3)], -4)
  await run([...Array(30).fill(rect(1, 2)).flat(), product(30)], 1073741824)
  await run([...total, ...weights, product(1), [6]], 5.4)
  await test([[...rect(1, 8, 3), ...rect(1, 1, -1), product(2)],
    [ref(0), n(1), n(-1), [3], [6], id]], 'MacroRuntimeError (division by zero')
  const overflow = 'MacroRuntimeError (overflow'
  await run([...rect(1, 1e308), ...rect(1, 2), ...rect(1, 0), product(3)], overflow)
  await run([...rect(1, 1e308, 1e308), product(1)], overflow)
  const vector = count => rect(1, ...Array(count).fill(1))
  await run([...vector(1024), product(1)], 1024)
  await run([...vector(1025), product(1)], 'MacroLimitError (range elements')
  // Two rectangles plus both pack operations, SUMPRODUCT and a real UDF.
  await run([...vector(1022), ...vector(1022), product(2)], 1022)
  await run([...vector(1023), ...vector(1023), product(2)], 'MacroLimitError (chain operations')
  const calls = count => [n(1), ...Array(count).fill([...rect(1, 1), product(1), [3]]).flat()]
  await run(calls(31), 32)
  await run(calls(32), 'MacroLimitError (chain calls')
  await test([total], 'MacroUnsupportedError (chain function')
  for (const count of [0, 31, 4294967295]) await run([...prices, product(count)], 'MacroUnsupportedError (product arguments')
  await run([...prices, product(2)], 'MacroUnsupportedError (chain operands')
  for (const operand of [n(1), [11, 'key']]) {
    await run([operand, ...prices, product(2)], 'MacroUnsupportedError (product operands')
    await run([...prices, operand, product(2)], 'MacroUnsupportedError (product operands')
  }
  await run([...prices, ...rect(2, 1, 2, 3, 4), product(2)], 'MacroUnsupportedError (product shape')
  await run([...rect(1, 1, 0), ...rect(1, 2, [11, 'x']), product(2)], 'MacroUnsupportedError (expected number')
  // Validate the entire plan before an earlier cell can divide by zero.
  await test([[n(1), n(0), [6], id], [...rect(1, ref(0), 3), ...rect(2, 3, 4), product(2)]],
    'MacroUnsupportedError (product shape')
}
