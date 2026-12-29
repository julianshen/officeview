import assert from 'node:assert/strict'
import { existsSync, readFileSync, writeFileSync } from 'node:fs'
import { calculatedBook, formula, readCalculated } from './vba-calculated-grid'
import { digest } from './excel-precision-grid'
import { recalculate } from './vba-native-excel'

const dir = 'validation/vba-native/2026-12-29/'
const args = process.argv.slice(2)
const viewerPath = args[0] === '--viewer' && args[1] ? args.splice(0, 2)[1] : undefined
const recording = readFileSync(viewerPath ?? dir + 'calculated-viewer.json')
if (!viewerPath) assert.equal(digest(recording), '7227b49fde7f4db5c7cde921e7c019d61a678119b5d82227bab75f5ef710fbec')
const viewer = JSON.parse(recording.toString())
assert.match(viewer.workerSha256, /^[0-9a-f]{64}$/)
const input = await calculatedBook()
await readCalculated(input, false)
const inputSha256 = digest(input)
async function capture() {
  if (!args.length) {
    const bytes = readFileSync(dir + 'calculated-excel.json')
    assert.equal(digest(bytes), 'adad67b23811212e88cdf9997cec046a0c87ab9d315e94961bc303c7c0278734')
    return JSON.parse(bytes.toString())
  }
  if (args.length !== 2 || args[0] !== '--excel' || !args[1]) throw Error('Usage: [--viewer path.json] [--excel new.json]')
  if (existsSync(args[1])) throw Error('Choose an unused capture path')
  const { bytes, version } = await recalculate('calculated')
  const data = { excel: version, inputSha256, savedSha256: digest(bytes), formula, ...await readCalculated(bytes, true) }
  writeFileSync(args[1], JSON.stringify(data, null, 2) + '\n', { flag: 'wx', mode: 0o600 })
  return data
}
const saved = await capture()
assert.equal(saved.inputSha256, inputSha256)
assert.equal(saved.formula, formula)
assert.deepEqual(saved.visible, [2, 4, 5])
assert.deepEqual(saved.products, [25, 8991, -6, 0])
assert.deepEqual(saved.results, [19, 3, 38])
assert.deepEqual(viewer.visible, saved.visible)
assert.deepEqual(viewer.products, saved.visible.map((row: number) => saved.products[row - 2]))
assert.deepEqual(viewer.results, saved.results)
console.log(JSON.stringify({ excel: saved.excel, browser: viewer.browser, visible: saved.visible,
  products: viewer.products, results: viewer.results, nativeVba: 'pending' }))
