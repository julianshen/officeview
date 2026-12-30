import assert from 'node:assert/strict'
import { existsSync, readFileSync, writeFileSync } from 'node:fs'
import { dashboard, fields } from '../tests/helpers/vba-invoice-layout'
import { invoiceBook, readInvoice } from './vba-calculated-grid'
import { digest } from './excel-precision-grid'
import { recalculate } from './vba-native-excel'

const dir = 'validation/vba-native/2026-12-30/'
const args = process.argv.slice(2)
const input = await invoiceBook()
await readInvoice(input, false)
const inputSha256 = digest(input)

async function capture() {
  if (!args.length) {
    const bytes = readFileSync(dir + 'invoice-excel.json')
    assert.equal(digest(bytes), 'd51c5d1d28ae2812a0254b1d6331a90a448c1ea9350a6b37153ef3d5828a926b')
    return JSON.parse(bytes.toString())
  }
  if (args.length !== 2 || args[0] !== '--excel' || !args[1]) throw Error('Usage: [--excel new.json]')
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
console.log(JSON.stringify({ excel: saved.excel, visible: saved.visible, lines: saved.lines.length,
  results: saved.results, nativeVba: 'pending' }))
