import assert from 'node:assert/strict'
import { existsSync, readFileSync, writeFileSync } from 'node:fs'
import { invoiceLayout, invoiceScales, largeInvoices, type InvoiceScale } from '../tests/helpers/vba-invoice-layout'
import { invoiceBook, readInvoice } from './vba-calculated-grid'
import { digest } from './excel-precision-grid'
import { recalculate } from './vba-native-excel'

const dir = 'validation/vba-native/2026-12-30/'
const args = process.argv.slice(2)
const large = args[0] === '--large'
if (large) args.shift()
const capture = args.length === 2 && args[0] === '--excel' && args[1]
const viewerPath = large && args.length === 2 && args[0] === '--viewer' && args[1]
if (args.length && !capture && !viewerPath) throw Error('Usage: [--large] [--excel unused.json] or --large --viewer observed.json')
if (capture && existsSync(capture)) throw Error('Choose an unused capture path')

// Independent integer cents and integer percentages for these fixed inputs.
function expected(scale: InvoiceScale, filtered: boolean) {
  const lines: number[] = [], visible: number[] = []
  const totals = [0, 0, 0]
  const percent = (cents: number, rate: number) =>
    Math.sign(cents) * Math.floor((Math.abs(cents) * Math.round(rate * 100) + 50) / 100) || 0
  invoiceLayout(scale).rows.forEach(([status, price, qty, discount, rate], i) => {
    const gross = Math.round(Number(price) * 100) * Number(qty)
    const net = percent(gross, 1 - Number(discount))
    const amounts = [gross, net, percent(net, Number(rate))]
    lines.push(...amounts.map(n => n / 100))
    if (filtered && status === 'Paid') return
    visible.push(i + 2)
    amounts.forEach((n, j) => { totals[j] += n })
  })
  const both = (totals[1] + totals[2]) / 100
  return { lines, visible, results: [...totals.map(n => n / 100), both, both, visible.length] }
}

function replay(extended: boolean) {
  if (extended) {
    const bytes = readFileSync(dir + 'large-excel.json')
    assert.equal(digest(bytes), '507d21542a44a07fb5924839a84d859fb508370bfb454f230d2a3d7712aa1e00')
    return JSON.parse(bytes.toString())
  }
  const bytes = readFileSync(dir + 'scale-excel.json')
  assert.equal(digest(bytes), '053423932d7e8240d247d5470822b28b3fbf55289809dd71f8b498905ef4a16b')
  return JSON.parse(bytes.toString())
}
// A V35 replay includes all eight earlier controls, while a capture
// opens only the workbook sizes explicitly selected on the command line.
const comparisons = []
for (const extended of large && !capture ? [false, true] : [large]) {
  const records = capture ? [] : replay(extended)
  let i = 0
  for (const scale of extended ? largeInvoices : invoiceScales) {
    const input = await invoiceBook(scale)
    await readInvoice(input, false, scale)
    const inputSha256 = digest(input)
    for (const filtered of extended ? [false, true] : [true]) {
      const identity = extended ? { scale, filtered } : { scale }
      if (capture) {
        const start = performance.now()
        const { bytes, version } = await recalculate(filtered ? 'invoice' : 'invoice-unfiltered', scale)
        const elapsedMs = Math.round(performance.now() - start)
        records.push({ ...identity, ...(extended ? { elapsedMs } : {}), excel: version, inputSha256, savedSha256: digest(bytes),
          ...await readInvoice(bytes, true, scale, filtered) })
      }
      const { excel, elapsedMs, inputSha256: hash, savedSha256, ...observed } = records[i++]
      if (extended) assert.ok(Number.isSafeInteger(elapsedMs) && elapsedMs > 0)
      assert.equal(hash, inputSha256)
      assert.match(savedSha256, /^[0-9a-f]{64}$/)
      assert.deepEqual(observed, { ...identity, ...expected(scale, filtered) })
      console.log({ ...identity, excel, ...(extended ? { elapsedMs } : {}), results: observed.results })
      if (filtered && (large ? scale[0] <= 500 : scale[1] <= 100)) comparisons.push(observed)
    }
  }
  assert.equal(records.length, i)
  if (capture) writeFileSync(capture, JSON.stringify(records) + '\n', {flag:'wx',mode:0o600})
}

if (!capture) {
  const bytes = readFileSync(viewerPath || dir + (large ? 'visible-invoices.json' : 'scale-viewer.json'))
  if (!viewerPath) assert.equal(digest(bytes), large
    ? 'b8f57f5691ed65dc3256d68f40108f8ff7a6ef149a7171543f503ed43dbaae12'
    : '76635d4b4d6ad49e0d9f67e211cf8c34e781ac5a18ebce4f0e3e21fde5f47984')
  const viewer = JSON.parse(bytes.toString())
  assert.match(viewer.workerSha256, /^[0-9a-f]{64}$/)
  let index = 0, lineValues = 0
  for (const record of comparisons) {
    const { scale, visible, lines, results, elapsedMs } = viewer.cases[index++]
    assert.deepEqual(scale, record.scale)
    assert.deepEqual(visible, record.visible)
    assert.deepEqual(lines, record.visible.flatMap((row: number) =>
      record.lines.slice((row - 2) * 3, (row - 1) * 3)))
    assert.deepEqual(results, record.results)
    assert.ok(Number.isFinite(elapsedMs) && elapsedMs >= 0)
    lineValues += lines.length
  }
  assert.equal(viewer.cases.length, index)
  console.log({ browser: viewer.browser, lineValues, dashboardValues: 6 * index, nativeVba: 'pending' })
}
