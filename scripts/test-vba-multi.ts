import assert from 'node:assert/strict'
import { existsSync, readFileSync, writeFileSync } from 'node:fs'
import { codes, columns } from '../tests/helpers/vba-multi-layout'
import { calculatedBook, readCalculated } from './vba-calculated-grid'
import { digest } from './excel-precision-grid'
import { recalculate } from './vba-native-excel'

const dir = 'validation/vba-native/2026-12-29/'
const args = process.argv.slice(2)
function observation(kind: string, pin: string) {
  const path = args[0] === '--' + kind && args[1] ? args.splice(0, 2)[1] : undefined
  const bytes = readFileSync(path ?? dir + 'multi-' + kind + '.json')
  if (!path) assert.equal(digest(bytes), pin)
  const result = JSON.parse(bytes.toString())
  assert.match(result.workerSha256, /^[0-9a-f]{64}$/)
  return result
}
const worker = observation('worker', '06d2a0ed75e4ff1b52409d473dcbd5fd969adb2f7d15fe160103a6058f9e2e81')
const viewer = observation('viewer', '0a7a3a7208a07547afbf31d82611b8b14958dbd0f700b43ac655a02fdf122e6d')
assert.equal(worker.workerSha256, viewer.workerSha256, 'Record both suites using the same worker build')
const input = await calculatedBook(true)
await readCalculated(input, false, true)
const inputSha256 = digest(input)
async function capture() {
  if (!args.length) {
    const bytes = readFileSync(dir + 'multi-excel.json')
    assert.equal(digest(bytes), '6d3cca70292137620d711e5f56c5c857cc5fbbd1d968fe5b4293198925f5ea53')
    return JSON.parse(bytes.toString())
  }
  if (args.length !== 2 || args[0] !== '--excel' || !args[1]) throw Error('Usage: [--worker path] [--viewer path] [--excel new.json]')
  if (existsSync(args[1])) throw Error('Choose an unused capture path')
  const { bytes, version } = await recalculate('multi')
  const data = { excel: version, inputSha256, savedSha256: digest(bytes), columns, codes,
    ...await readCalculated(bytes, true, true) }
  writeFileSync(args[1], JSON.stringify(data, null, 2) + '\n', { flag: 'wx', mode: 0o600 })
  return data
}
const saved = await capture()
assert.equal(saved.inputSha256, inputSha256)
assert.deepEqual(saved.columns, columns)
assert.deepEqual(saved.codes, codes)
assert.deepEqual(saved.visible, [2,4,5])
assert.deepEqual(saved.products, [25,8991,-6,0])
// AVERAGE, COUNT, COUNTA, MAX, MIN and SUM. The six 100-series codes
// exclude the same rows here. Every occurrence of a field contributes.
const expected = [
  [4.7,5,5,25,-6,23.5], [4.7,5,5,25,-6,23.5], [20 / 6,6,6,25,-6,20],
  [4,7,7,25,-6,28], [4.7,5,7,25,-6,23.5], [2.25,4,4,3,1.5,9],
]
assert.deepEqual(saved.results, expected.flatMap(row => [...row, ...row]))
assert.deepEqual(viewer.visible, saved.visible)
assert.deepEqual(viewer.products, saved.visible.map((row: number) => saved.products[row - 2]))
assert.deepEqual(worker.procedure, saved.results)
assert.deepEqual(worker.formulas, saved.results)
assert.deepEqual(viewer.results, saved.results)
console.log(JSON.stringify({ excel: saved.excel, browser: viewer.browser, visible: saved.visible,
  procedure: worker.procedure.length, formulas: worker.formulas.length, viewer: viewer.results.length,
  nativeVba: 'pending' }))
