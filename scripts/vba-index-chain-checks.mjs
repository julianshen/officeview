// Each independent plan goes through the trusted-click worker harness.
export async function indexChainChecks(check) {
  const source = 'Function Id(ByVal n As Double) As Double\nId = n\nEnd Function'
  const test = (chain, expected) => check(source, expected, { chain })
  const id = [2, 'Id', 1], n = v => [0, v], text = v => [11, v], ref = i => [1, i]
  const rect = (width, ...cells) => [...cells.map(v => Array.isArray(v) ? v : typeof v === 'string' ? text(v) : n(v)),
    [8, cells.length / width, width]]
  const index = [13, 2], matrix = [13, 3], x = [14], match = [9]
  const run = (ops, result) => test([[...ops, id]], typeof result === 'number' ? [result] : result)
  const prices = rect(1, 10, 25.5, -3), keys = rect(1, '007', 'AB', 'ab')
  const data = rect(3, 1, 2, 3, 4, 5, 6)
  await run([...prices, n(2), index], 25.5)
  await run([...data, n(2), n(3), matrix], 6)
  await run([...prices, text('Ab'), ...keys, match, index], 25.5)
  await run([...data, n(2), id, text('ab'), ...keys, match, matrix], 5)
  await run([...prices, ...rect(1, 2), n(1), index, index], 25.5)
  await run([text('ab'), ...keys, ...prices, x], 25.5)
  await run([text('7'), ...keys, ...prices, [14, 0]], 0)
  await run([text('007'), ...keys, ...prices, [14, -1]], 10)
  await run([text('missing'), ...keys, ...prices, [14, -2.25]], -2.25)
  await run([text('missing'), ...keys, ...prices, x], 'MacroRuntimeError (lookup not found')
  await run([n(-2), ...rect(3, 0, -2, -2), ...rect(3, 12, 0, 4), [14, 9]], 0)
  await run([n(0), ...rect(1, 0), ...rect(1, -5), x], -5)
  await run([...data, n(2), text('AB'), ...keys, ...rect(1, 3, 1, 2), x, matrix], 4)
  await test([[n(2), id], [ref(0), ...rect(1, 1, ref(0)), ...rect(1, 7, ref(0)), x]], [2, 2])
  await run([...rect(1, ...Array(1024).fill(8)), n(1024), index], 8)
  // Two vectors share the operation budget with the key, two packs, XLOOKUP and Id.
  const paired = count => [n(count), ...rect(1, ...Array.from({ length: count }, (_, i) => i + 1)),
    ...rect(1, ...Array(count).fill(5)), x]
  await run(paired(1021), 5)
  await run(paired(1022), 'MacroLimitError (chain operations')
  const calls = count => [[n(1), id, ...Array.from({ length: count }, () =>
    [...rect(1, 1), n(1), index, [3]]).flat()]]
  await test(calls(31), [32])
  await test(calls(32), 'MacroLimitError (chain calls')
  for (const pos of [0, -1, 1.5, 4, 4294967297])
    await run([...prices, n(pos), index], 'MacroRuntimeError (index bounds')
  await run([...data, n(1), n(0), matrix], 'MacroRuntimeError (index bounds')
  await run([...data, n(1), n(4), matrix], 'MacroRuntimeError (index bounds')
  await test([[...prices, n(1), index]], 'MacroUnsupportedError (chain function')
  await test([[text('ab'), ...keys, ...prices, x]], 'MacroUnsupportedError (chain function')

  // Structural errors must be caught before evaluating even the first cell.
  const refuse = (ops, reason) => test([[n(1), n(0), [6]], [...ops, id]], 'MacroUnsupportedError (' + reason)
  for (const argc of [0, 1, 4, 0xffffffff]) await refuse([[13, argc]], 'index arguments')
  for (const op of [index, matrix, x]) await refuse([op], 'chain operands')
  await refuse([...data, n(1), index], 'index column')
  await refuse([n(1), n(1), index], 'index operands')
  await refuse([...prices, text('1'), index], 'index operands')
  await refuse([...prices, n(1), ...prices, matrix], 'index operands')
  await refuse([...rect(1, 3, 'bad'), n(1), index], 'lookup type')
  await refuse([...keys, ...keys, ...prices, x], 'lookup operands')
  await refuse([n(1), n(1), ...prices, x], 'lookup operands')
  await refuse([text('AB'), ...keys, n(1), x], 'lookup operands')
  await refuse([n(1), ...data, ...data, x], 'lookup vector')
  await refuse([text('AB'), ...keys, ...rect(3, 1, 2, 3), x], 'lookup vector')
  await refuse([text('AB'), ...keys, ...rect(1, 1, 2), x], 'lookup vector')
  await refuse([text('007'), ...keys, ...rect(1, 1, 2, 'bad'), x], 'lookup type')
  await refuse([text('miss'), ...keys, ...keys, [14, 0]], 'lookup type')
  await refuse([text('AB'), ...rect(1, 'AB', 1, 2), ...prices, x], 'lookup type')
  await refuse([n(7), ...keys, ...prices, x], 'lookup type')
  for (const bad of [true, '0', 1e20]) await refuse([text('AB'), ...keys, ...prices, [14, bad]], 'lookup fallback')
}
