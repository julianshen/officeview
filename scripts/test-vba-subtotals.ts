import { existsSync, readFileSync, writeFileSync } from 'node:fs'
import assert from 'node:assert/strict'
import { digest } from './excel-precision-grid'
import { manifestSha256, readSubtotals, spec, subtotalBook } from './vba-subtotal-grid'
import { recalculate } from './vba-native-excel'

function evidence(name: string, pin?: string) {
  const bytes = readFileSync(name)
  if (pin && digest(bytes) !== pin) throw Error('unexpected archive ' + name)
  const data = JSON.parse(bytes.toString())
  assert.equal(data.manifestSha256, manifestSha256)
  return data
}
const dir = 'validation/vba-native/2026-12-28/subtotal-'
const args = process.argv.slice(2)
const worker = args[0] === '--worker' && args[1] ? evidence(args.splice(0, 2)[1])
  : evidence(dir + 'chain.json', '13c04a99c457b22e3624bc2a6a05be5b37326f607b53ea7776dd3b9b5f1d8980')
assert.match(worker.workerSha256, /^[0-9a-f]{64}$/)
assert.deepEqual(worker.values, spec.expected)
const inputSha256 = digest(await subtotalBook())
async function capture() {
  if (!args.length) return evidence(dir + 'excel.json', '5ee11cdef9b49f0adfa3b2b2dc2c7b094877b95ebe7b25412b5a1428c3ade033')
  if (args.length !== 2 || args[0] !== '--excel' || !args[1])
    throw Error('Usage: [--worker observation.json] [--excel new.json]')
  if (existsSync(args[1])) throw Error('Choose an unused capture path')
  const { bytes, version } = await recalculate('subtotals')
  const data = { excel: version, manifestSha256, inputSha256, savedSha256: digest(bytes), ...await readSubtotals(bytes, true) }
  writeFileSync(args[1], JSON.stringify(data, null, 2) + '\n', { flag: 'wx', mode: 0o600 })
  return data
}
const sheet = await capture()
assert.equal(sheet.inputSha256, inputSha256)
assert.deepEqual(sheet.values, worker.values)
assert.deepEqual(sheet.doubled, spec.doubled)
assert.deepEqual(worker.formulas, [...sheet.values, ...sheet.doubled])
console.log(JSON.stringify({ excel: sheet.excel, browser: worker.browser, codes: spec.codes, values: sheet.values,
  workerSubtotals: sheet.values.length, formulaResults: worker.formulas.length, nativeVba: 'pending' }))
