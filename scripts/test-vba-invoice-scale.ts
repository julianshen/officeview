import assert from 'node:assert/strict'
import { existsSync, readFileSync, writeFileSync } from 'node:fs'
import { invoiceLayout, invoiceScales, type InvoiceScale } from '../tests/helpers/vba-invoice-layout'
import { invoiceBook, readInvoice } from './vba-calculated-grid'
import { digest } from './excel-precision-grid'
import { recalculate } from './vba-native-excel'

const dir = 'validation/vba-native/2026-12-30/'
const args = process.argv.slice(2)
const capture = args.length === 2 && args[0] === '--excel' && args[1]
if (args.length && !capture) throw Error('Usage: [--excel unused.json]')
if (capture && existsSync(capture)) throw Error('Choose an unused capture path')

// Independent integer cents and integer percentages for these fixed inputs.
function expected(scale: InvoiceScale) {
  const lines: number[] = [], visible: number[] = []
  const totals = [0, 0, 0]
  const percent = (cents: number, rate: number) =>
    Math.sign(cents) * Math.floor((Math.abs(cents) * Math.round(rate * 100) + 50) / 100) || 0
  invoiceLayout(scale).rows.forEach(([status, price, qty, discount, rate], i) => {
    const gross = Math.round(Number(price) * 100) * Number(qty)
    const net = percent(gross, 1 - Number(discount))
    const amounts = [gross, net, percent(net, Number(rate))]
    lines.push(...amounts.map(n => n / 100))
    if (status === 'Paid') return
    visible.push(i + 2)
    amounts.forEach((n, j) => { totals[j] += n })
  })
  const both = (totals[1] + totals[2]) / 100
  return { lines, visible, results: [...totals.map(n => n / 100), both, both, visible.length] }
}

function replay() {
  const bytes = readFileSync(dir + 'scale-excel.json')
  assert.equal(digest(bytes), '053423932d7e8240d247d5470822b28b3fbf55289809dd71f8b498905ef4a16b')
  return JSON.parse(bytes.toString())
}
const records = capture ? [] : replay()
for (const [i, scale] of invoiceScales.entries()) {
  const input = await invoiceBook(scale)
  await readInvoice(input, false, scale)
  const inputSha256 = digest(input)
  if (capture) {
    const { bytes, version } = await recalculate('invoice', scale)
    records.push({ scale, excel: version, inputSha256, savedSha256: digest(bytes), ...await readInvoice(bytes, true, scale) })
  }
  const { scale: size, excel, inputSha256: hash, savedSha256, ...observed } = records[i]
  assert.deepEqual(size, scale)
  assert.equal(hash, inputSha256)
  assert.match(savedSha256, /^[0-9a-f]{64}$/)
  assert.deepEqual(observed, expected(scale))
  console.log({ scale, excel, results: observed.results })
}
assert.equal(records.length, invoiceScales.length)
if (capture) writeFileSync(capture, JSON.stringify(records) + '\n', {flag:'wx',mode:0o600})
