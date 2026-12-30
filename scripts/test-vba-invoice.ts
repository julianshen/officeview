import assert from 'node:assert/strict'
import { existsSync, readFileSync, writeFileSync } from 'node:fs'
import { dashboard, fields } from '../tests/helpers/vba-invoice-layout'
import { invoiceBook, readInvoice } from './vba-calculated-grid'
import { digest } from './excel-precision-grid'
import { recalculate } from './vba-native-excel'

const dir = 'validation/vba-native/2026-12-30/'
const args = process.argv.slice(2)
const viewerPath = args[0] === '--viewer' && args[1] ? args.splice(0, 2)[1] : undefined
const recording = readFileSync(viewerPath ?? dir + 'invoice-viewer.json')
if (!viewerPath) assert.equal(digest(recording), '4dc3fae97be4040e9083599991e010bb34fa9b92b18d59509c93afadc9dbe19c')
const viewer = JSON.parse(recording.toString())
assert.match(viewer.workerSha256, /^[0-9a-f]{64}$/)
const input = await invoiceBook()
await readInvoice(input, false)
const inputSha256 = digest(input)

async function capture() {
  if (!args.length) {
    const bytes = readFileSync(dir + 'invoice-excel.json')
    assert.equal(digest(bytes), 'd51c5d1d28ae2812a0254b1d6331a90a448c1ea9350a6b37153ef3d5828a926b')
    return JSON.parse(bytes.toString())
  }
  if (args.length !== 2 || args[0] !== '--excel' || !args[1]) throw Error('Usage: [--viewer path.json] [--excel new.json]')
  if (existsSync(args[1])) throw Error('Choose an unused capture path')
  const { bytes, version } = await recalculate('invoice')
  const data = { excel: version, inputSha256, savedSha256: digest(bytes), fields, dashboard,
    ...await readInvoice(bytes, true) }
  writeFileSync(args[1], JSON.stringify(data, null, 2) + '\n', { flag: 'wx', mode: 0o600 })
  return data
}
const saved = await capture()
assert.equal(saved.inputSha256, inputSha256)
assert.deepEqual(saved.fields, fields)
assert.deepEqual(saved.dashboard, dashboard)
assert.deepEqual(saved.visible, [2,4,5,6])
// Gross, discounted Net and Tax for each row. Tax must use the rounded
// Net. On row 6, 0.63 * 0.5 rounds to 0.32, but 0.625 * 0.5 gives 0.31.
assert.deepEqual(saved.lines, [
  37.5, 31.88, 3.19, 8991, 4495.5, 449.55, -12.5, -10.63, -1.06,
  0, 0, 0, 1.25, 0.63, 0.32,
])
assert.deepEqual(saved.results, [26.25,21.88,2.45,24.33,24.33,4])
assert.deepEqual(viewer.visible, saved.visible)
assert.deepEqual(viewer.lines, saved.visible.flatMap((row: number) => {
  const start = (row - 2) * fields.length
  return saved.lines.slice(start, start + fields.length)
}))
assert.deepEqual(viewer.results, saved.results)
console.log(JSON.stringify({ excel: saved.excel, browser: viewer.browser, visible: saved.visible,
  excelLineValues: saved.lines.length, visibleLineValues: viewer.lines.length,
  results: saved.results, nativeVba: 'pending' }))
