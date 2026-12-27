// Each calculation uses a fresh worker and the browser's Run once action.
export async function roundingChainChecks(check) {
  const source = 'Function Id(ByVal n As Double) As Double\nId = n\nEnd Function'
  const test = (chain, expected) => check(source, expected, { chain })
  const num = n => [0, n], ref = i => [1, i], id = [2, 'Id', 1]
  const round = [16, 0], up = [16, 1], down = [16, 2]
  const run = (ops, expected) => test([[...ops, id]], typeof expected === 'number' ? [expected] : expected)
  for (const [value, places, nearest, away, toward] of [
    [1.005, 2, 1.01, 1.01, 1],
    [-2.5, 0, -3, -3, -2],
    [0.125, 2, 0.13, 0.13, 0.12],
    [9.999, 2, 10, 10, 9.99],
    [-12.341, 2, -12.34, -12.35, -12.34],
    [1200, -2, 1200, 1200, 1200],
    [-125, -1, -130, -130, -120],
    [0, -15, 0, 0, 0],
    [5e14, -15, 1e15, 1e15, 0],
    [1.25e-14, 15, 1.3e-14, 1.3e-14, 1.2e-14],
    [-1e-300, 15, 0, -1e-15, 0],
    [1e100, -15, 1e100, 1e100, 1e100],
  ]) {
    await run([num(value), num(places), round], nearest)
    await run([num(value), num(places), up], away)
    await run([num(value), num(places), down], toward)
  }
  // Worksheet rounding functions clean the argument at their own boundary.
  for (const sign of [1, -1]) {
    await run([num(sign * 4.35), num(100), [5], num(-1), round], sign * 440)
    await run([num(sign * 0.1), num(sign * 0.2), [3], num(1), up], sign * 0.3)
    await run([num(sign * 4.35), num(100), [5], num(0), down], sign * 435)
    await run([num(sign * (0.3 + 1e-15)), num(1), up], sign * 0.4)
    await run([num(sign * (435 - 1e-12)), num(0), down], sign * 434)
  }
  await run([num(1), num(3), [6], num(15), up], 0.333333333333333)
  await run([num(2), num(3), [6], num(15), down], 0.666666666666667)
  await run([num(Number.MAX_VALUE), num(0), down], 'MacroRuntimeError (overflow')
  await test([[num(0.1), num(0.2), [3]], [ref(0), num(1), up, id]], [0.30000000000000004, 0.3])
  await test([[num(5), num(3), [4]], [num(12.349), id, ref(0), down]], [2, 12.34])
  await run([num(124.99), num(0), round, num(-1), round], 130)
  await run([num(1.23), num(2), id, up, num(2.39), num(1), down, [3]], 3.53)

  for (const places of [1.5, -16, 16, 4294967296, 1e300])
    await run([num(5), num(places), round], 'MacroUnsupportedError (rounding digits')
  await test([[num(16), id], [num(1), ref(0), down]], 'MacroUnsupportedError (rounding digits')
  for (const mode of [3, 4294967295]) await run([num(1), num(2), [16, mode]], 'MacroUnsupportedError (rounding mode')
  await run([num(1), up], 'MacroUnsupportedError (chain operands')
  for (const bad of [[[11, 'value']], [num(1), [8, 1, 1]]]) {
    await run([...bad, num(2), round], 'MacroUnsupportedError (rounding operands')
    await run([num(3), ...bad, down], 'MacroUnsupportedError (rounding operands')
  }
  // A malformed later call must prevent the earlier division and UDF.
  await test([[num(1), num(0), [6], id], [ref(0), num(2), [16, 3]]], 'MacroUnsupportedError (rounding mode')
  await test([[num(1), num(2), round]], 'MacroUnsupportedError (chain function')
  const repeated = count => [num(1.5), ...Array(count).fill([num(0), round]).flat()]
  await run(repeated(31), 2)
  await run(repeated(32), 'MacroLimitError (chain calls')
}
