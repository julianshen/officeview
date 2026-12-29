import assert from 'node:assert/strict'
import { existsSync, readFileSync, writeFileSync } from 'node:fs'
import { calculatedBook, codes, columns, readCalculated } from './vba-calculated-grid'
import { digest } from './excel-precision-grid'
import { recalculate } from './vba-native-excel'

const dir = 'validation/vba-native/2026-12-29/'
const args = process.argv.slice(2)
const input = await calculatedBook(true)
await readCalculated(input, false, true)
const inputSha256 = digest(input)
async function capture() {
  if (!args.length) {
    const bytes = readFileSync(dir + 'multi-excel.json')
    assert.equal(digest(bytes), '6d3cca70292137620d711e5f56c5c857cc5fbbd1d968fe5b4293198925f5ea53')
    return JSON.parse(bytes.toString())
  }
  if (args.length !== 2 || args[0] !== '--excel' || !args[1]) throw Error('Usage: [--excel new.json]')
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
console.log(JSON.stringify({ excel: saved.excel, visible: saved.visible, formulas: saved.results.length, nativeVba: 'pending' }))
