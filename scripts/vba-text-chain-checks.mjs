// Synthetic wire payloads, dispatched only from the isolated browser harness.
export async function textChainChecks(check) {
  const source = 'Function Id(ByVal n As Double) As Double\nId = n\nEnd Function\n' +
    'Function CountCells(ByVal items As Range) As Long\nCountCells = items.Count\nEnd Function'
  const test = (chain, expected) => check(source, expected, { chain })
  const n = x => [0, x], ref = i => [1, i], text = x => [11, x]
  const id = [2, 'Id', 1], count = [2, 'CountCells', 1], match = [9], price = [10, 2]
  const range = (height, width) => [8, height, width]
  const table = [text('7'), n(9), text('007'), n(-5.25), text('Ab'), n(70), text('aB'), n(80), range(4, 2)]
  await test([[text('007'), ...table, price, id]], [-5.25])
  await test([[text('AB'), ...table, price, id]], [70])
  for (const shape of [range(1, 3), range(3, 1)])
    await test([[text('Z '), text('z'), text('z '), text('Z '), shape, match, id]], [2])
  // Text handles and prior numeric results survive independent calls.
  await test([[n(12), id], [text('sku'), text('SKU'), ref(0), range(1, 2), price, id],
    [ref(1), text('a'), text('A'), range(1, 1), match, [3]]], [12, 12, 13])
  await test([[text('ab'), ...table, price, text('7'), ...table, price, [4], id]], [61])
  await test([[text('007'), ...table, price, n(1), n(2), range(1, 2), count, [3]]], [-3.25])
  const long = 'A'.repeat(255)
  await test([[text(long), text(long.toLowerCase()), range(1, 1), match, id]], [1])
  const vector = Array.from({ length: 1024 }, (_, i) => text('k' + i))
  await test([[text('K1023'), ...vector, range(1024, 1), match, id]], [1024])
  await test([[n(12), id], [text(' 007'), ...table, price, ref(0), [3]]], 'MacroRuntimeError (lookup not found')

  // Type-check the entire stream before executing even the first division.
  const refuse = (ops, reason) => test([[n(1), n(0), [6]], ops], 'MacroUnsupportedError (' + reason)
  for (const bad of ['', '?', '~', 'A*', 'A\n', 'é', 'Ａ'])
    await refuse([text(bad), ...table, price, id], 'lookup text')
  await refuse([text('7'), text('7'), text('x*'), range(2, 1), match, id], 'lookup text')
  await refuse([n(7), ...table, price, id], 'lookup type')
  await refuse([text('7'), n(7), range(1, 1), match, id], 'lookup type')
  await refuse([text('7'), text('7'), ref(0), range(1, 2), match, id], 'lookup type')
  await refuse([text('7'), text('7'), n(1), n(2), n(3), range(2, 2), price, id], 'lookup type')
  await refuse([text('7'), text('7'), n(1), text('bad'), range(1, 3), price, id], 'lookup type')
  await refuse([text('7'), ...table, [10, 1], id], 'lookup column')
  await refuse([text('7'), text('7'), match, id], 'lookup operands')
  await refuse([text('7'), id], 'lookup argument')
  await refuse([text('7'), count], 'lookup argument')
  await refuse([...table, count], 'lookup argument')
  await refuse([text('7'), [7], id], 'range operand')
  await refuse([n(1), text('7'), [3], id], 'range operand')
  await refuse([text('7')], 'chain result')
  await refuse([text('7'), text('7'), range(1, 1), range(1, 1), match, id], 'range input')
  await test([[text('7'), ...table, price]], 'MacroUnsupportedError (chain function')
  await test([[text('x'.repeat(256)), ...table, price, id]], 'MacroSyntaxError (invalid message')
}
