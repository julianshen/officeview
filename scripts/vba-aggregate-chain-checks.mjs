// Postfix plans sent only through the isolated worker's trusted-click harness.
export async function aggregateChainChecks(check) {
  const source = 'Function Id(ByVal n As Double) As Double\nId = n\nEnd Function'
  const test = (chain, result) => check(source, result, { chain })
  const n = x => [0, x], ref = i => [1, i], id = [2, 'Id', 1], text = x => [11, x]
  const rect = (cols, ...items) => [...items.map(x => Array.isArray(x) ? x : typeof x === 'string' ? text(x) : n(x)),
    [8, items.length / cols, cols]]
  const sumIf = [12, 0, 3], countIf = [12, 1, 2], sumIfs = [12, 2, 5], countIfs = [12, 3, 4]
  const amounts = rect(1, 10.5, -2, 5, 0)
  const regions = rect(1, 'North', 'north', 'West', 'East')
  const north = [...regions, text('NORTH')], positive = [...amounts, text('>0')]
  const run = (ops, value) => test([[...ops, id]], [value])
  await run([...north, ...amounts, sumIf], 8.5)
  await run([...north, countIf], 2)
  await run([...rect(1, 'sku-31', 'SKU-32'), text('SKU-31'), countIf], 1)
  await run([...amounts, ...north, ...positive, sumIfs], 10.5)
  await run([...north, ...positive, countIfs], 1)
  await run([...regions, text('South'), ...amounts, sumIf], 0)
  await run([...regions, text('<>north'), countIf], 2)
  await run([...positive, [12, 0, 2]], 15.5)
  await run([...amounts, n(-2), [12, 0, 2]], -2)
  await run([...rect(2, 2, 2, 1, 3), text('<=2'), ...rect(2, 10, 20, 30, 40), sumIf], 60)
  await run([...rect(1, 1, 2, 3), ...north, countIf, countIf], 1)
  await run([...rect(1, 1, 2, 3), ...rect(1, 1, 2, 3), text('>=2'), [12, 2, 3]], 5)
  await run([...amounts, n(5), [12, 3, 2]], 1)
  // Numeric formula precedents in both criterion and sum positions.
  await test([[n(2), id], [...rect(1, 2, 4), ref(0), ...rect(1, ref(0), 8), sumIf]], [2, 2])
  // Conditions compare 15 significant digits on both sides. Excel 16.118.1
  // counts 0.1+0.2 as 0.3 and 4.35*100 as 435, but returns raw amounts.
  const third = [n(0.1), n(0.2), [3]], product = [n(4.35), n(100), [5]]
  const a1 = 0.30000000000000004, a2 = 434.99999999999994
  for (const [criterion, count] of [[n(0.3), 1], [n(a1), 1], [text('0.3'), 1], [text('<>0.3'), 0],
    [text('>0.3'), 0], [text('<=0.3'), 1]])
    await test([third, [...rect(1, ref(0)), criterion, countIf, id]], [a1, count])
  for (const [criterion, count] of [[n(435), 1], [text('=435'), 1], [text('<435'), 0], [text('>=435'), 1]])
    await test([product, [...rect(1, ref(0)), criterion, countIf, id]], [a2, count])
  await test([third, [...rect(1, 0.3, 0.4), ref(0), countIf, id]], [a1, 1])
  await test([third, product, [...rect(1, ref(0)), n(0.3), ...rect(1, ref(1)), sumIf, id]], [a1, a2, a2])
  for (const kind of [2, 5, 6, 7])
    await test([third, product, [...rect(1, ref(1)), ...rect(1, ref(0)), n(0.3), [12, kind, 3], id]], [a1, a2, a2])
  for (const kind of [0, 4])
    await test([product, [...rect(1, ref(0)), n(435), [12, kind, 2], id]], [a2, a2])
  // Extrema compare returned values raw, even when both match one criterion.
  for (const [kind, value] of [[6, a2], [7, 435]])
    await run([...rect(1, 435, a2), ...rect(1, 435, a2), n(435), [12, kind, 3]], value)
  await run([...rect(1, 2 - 1e-15, 1.99999999999999), n(2), countIf], 1)
  await run([...rect(1, Number.MAX_VALUE), text('>0'), countIf], 1)
  // An exact lookup of the same cell stays raw.
  await test([third, [n(0.3), ...rect(1, ref(0)), [9], id]], 'MacroRuntimeError (lookup not found')
  // The second aggregate must not inherit the first one's exclusion mask.
  await run([...positive, countIf, ...amounts, text('<=0'), countIf, [3]], 4)
  const pairs = count => Array.from({ length: count }, () => north).flat()
  await run([...amounts, ...pairs(8), [12, 2, 17]], 8.5)
  await run([...pairs(8), [12, 3, 16]], 2)
  await run([...rect(1, ...Array(1024).fill(5)), text('5'), countIf], 1024)
  const many = count => [[n(1), id, ...Array.from({ length: count }, () =>
    [...rect(1, 1), n(1), countIf, [3]]).flat()]]
  await test(many(31), [32])
  await test(many(32), 'MacroLimitError (chain calls')
  await test([[...north, countIf]], 'MacroUnsupportedError (chain function')
  await test([[...rect(1, 1e308, 1e308), text('>0'), [12, 0, 2], id]], 'MacroRuntimeError (overflow')
  // A malformed operation in a later formula is refused before division.
  const refuse = (ops, reason) => test([[n(1), n(0), [6]], [...ops, id]], 'MacroUnsupportedError (' + reason)
  for (const op of [[12, 8, 2], [12, 0, 1], [12, 1, 3], [12, 2, 4], [12, 3, 3], [12, 2, 19], [12, 3, 18],
    [12, 0xffffffff, 2], [12, 2, 0xffffffff]]) await refuse([...north, op], 'aggregate arguments')
  await refuse([countIf], 'chain operands')
  await refuse([n(1), n(1), countIf], 'aggregate operands')
  await refuse([...regions, ...regions, countIf], 'aggregate operands')
  await refuse([...north, n(1), sumIf], 'aggregate operands')
  await refuse([...north, ...rect(2, 1, 2, 3, 4), sumIf], 'aggregate shape')
  await refuse([...north, ...regions, sumIf], 'aggregate type')
  await refuse([...north, [12, 0, 2]], 'aggregate type')
  await refuse([...regions, text('>0'), countIf], 'aggregate type')
  await refuse([...amounts, text('North'), countIf], 'aggregate type')
  await refuse([...rect(1, 'North', 2), text('North'), countIf], 'aggregate type')
  await refuse([...north, ...rect(1, 2, 3, 4, 'x'), n(0), countIfs], 'aggregate type')
  for (const invalid of ['==1', '>', '>=North', '1e999', '1e-999', '1/2', 'Jan-5', '5Jan', 'Jan5',
    '1jan2020', '10am', '10 a', '10 p', '50%', '$5', '1,000', '12:30', ' 10', 'TRUE', '12345678901234567'])
    await refuse([...amounts, text(invalid), countIf], 'aggregate criterion')
}
