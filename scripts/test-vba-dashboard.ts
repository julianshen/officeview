import assert from 'node:assert/strict'
import { existsSync, readFileSync, writeFileSync } from 'node:fs'
import { digest } from './excel-precision-grid'
import { dashboardBook, manifestSha256, readDashboard, spec } from './vba-dashboard-grid'
import { recalculate } from './vba-native-excel'

const dir = 'validation/vba-native/2026-12-29/dashboard-'
function evidence(name: string, pin?: string) {
  const bytes = readFileSync(name)
  if (pin) assert.equal(digest(bytes), pin)
  const data = JSON.parse(bytes.toString())
  assert.equal(data.manifestSha256, manifestSha256)
  return data
}
const args = process.argv.slice(2)
const original = evidence(dir + 'worker.json', 'e87e1394716d3a8a8d390fcc6145581f8a574f574cf32f95ef31cdefd6a1fc44')
assert.equal(original.cases.length, spec.cases.length)
const worker = args[0] === '--worker' && args[1] ? evidence(args.splice(0, 2)[1])
  : evidence(dir + 'calculated.json', '7ca2c058700993ac093e61a4fce37ac130a12df76edf300d1323a95b867e827a')
assert.match(worker.workerSha256, /^[0-9a-f]{64}$/)
assert.equal(worker.cases.length, spec.cases.length)
const input = await dashboardBook()
await readDashboard(input, false)
const inputSha256 = digest(input)
async function capture() {
  if (!args.length) return evidence(dir + 'excel.json', 'fdac42bcc4f93338f2ae2ff8d6f774cd2ff73bcc6be5edb9b5055455e1f49537')
  if (args.length !== 2 || args[0] !== '--excel' || !args[1])
    throw Error('Usage: [--worker observation.json] [--excel new.json]')
  if (existsSync(args[1])) throw Error('Choose an unused capture path')
  const { bytes, version } = await recalculate('dashboard')
  const data = { excel: version, manifestSha256, inputSha256, savedSha256: digest(bytes), cases: await readDashboard(bytes, true) }
  writeFileSync(args[1], JSON.stringify(data, null, 2) + '\n', { flag: 'wx', mode: 0o600 })
  return data
}
const saved = await capture()
assert.equal(saved.inputSha256, inputSha256)
assert.equal(saved.cases.length, spec.cases.length)
const products = spec.rows.slice(1).map(row => Number(row[2]) * Number(row[3]))
for (const [i, { sheet, visible }] of spec.cases.entries()) {
  const native = saved.cases[i]
  assert.equal(native.sheet, sheet)
  assert.deepEqual(native.visible, visible)
  assert.deepEqual(native.products, products)
  assert.equal(native.results.length, 7)
  assert.equal(native.results[6], visible.reduce((sum, r) => sum + products[r - 2], 0))
  assert.deepEqual(original.cases[i], { sheet, visible, results: native.results.slice(0, 6) })
  assert.deepEqual(worker.cases[i], {
    sheet, visible, results: native.results, products: visible.map(row => native.products[row - 2]),
  })
}
console.log(JSON.stringify({ excel: saved.excel, browser: worker.browser, filters: saved.cases.length,
  dashboardResults: saved.cases.length * 7, visibleProducts: spec.cases.reduce((n, c) => n + c.visible.length, 0),
  nativeVba: 'pending' }))
