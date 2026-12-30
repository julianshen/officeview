import assert from 'node:assert/strict'
import { existsSync, readFileSync, writeFileSync } from 'node:fs'
import { invoiceLayout, invoiceScales, largeInvoices, type InvoiceScale } from '../tests/helpers/vba-invoice-layout'
import { invoiceBook, readInvoice } from './vba-calculated-grid'
import { digest } from './excel-precision-grid'
import { recalculate } from './vba-native-excel'

const dir = 'validation/vba-native/2026-12-30/'
const args = process.argv.slice(2)
const allRows = args[0] === '--all-rows'
const large = allRows || args[0] === '--large'
if (large) args.shift()
const capture = !allRows && args.length === 2 && args[0] === '--excel' && args[1]
const viewerPath = large && args.length === 2 && args[0] === '--viewer' && args[1]
if (args.length && !capture && !viewerPath) throw Error('Usage: [--large] [--excel unused.json] or (--large | --all-rows) [--viewer observed.json]')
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
// A large replay includes all eight earlier controls, while a capture
// opens only the workbook sizes explicitly selected on the command line.
const comparisons: (ReturnType<typeof expected> & { scale: InvoiceScale })[] = []
for (const extended of large && !capture && !allRows ? [false, true] : [large]) {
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
      if (allRows ? !filtered : filtered && (large || scale[1] <= 100)) comparisons.push(observed)
    }
  }
  assert.equal(records.length, i)
  if (capture) writeFileSync(capture, JSON.stringify(records) + '\n', {flag:'wx',mode:0o600})
}

function compareViewer(file: string, hash?: string, maxRows = Infinity) {
  const bytes = readFileSync(file)
  if (hash) assert.equal(digest(bytes), hash)
  const viewer = JSON.parse(bytes.toString())
  assert.match(viewer.workerSha256, /^[0-9a-f]{64}$/)
  const controls = comparisons.filter(record => record.scale[0] <= maxRows)
  assert.equal(viewer.cases.length, controls.length, 'Unexpected number of invoice cases in ' + file)
  let lineValues = 0
  for (const [index, record] of controls.entries()) {
    const { scale, visible, lines, results, elapsedMs } = viewer.cases[index]
    if (allRows) assert.equal(viewer.cases[index].filtered, false)
    assert.deepEqual(scale, record.scale)
    assert.deepEqual(visible, record.visible)
    assert.deepEqual(lines, record.visible.flatMap((row: number) =>
      record.lines.slice((row - 2) * 3, (row - 1) * 3)))
    assert.deepEqual(results, record.results)
    assert.ok(Number.isFinite(elapsedMs) && elapsedMs >= 0)
    lineValues += lines.length
  }
  console.log({ file, browser: viewer.browser, lineValues, dashboardValues: 6 * controls.length, nativeVba: 'pending' })
}

if (allRows) {
  const file = 'validation/vba-native/2026-12-31/all-rows-38.json'
  if (!viewerPath) compareViewer(file, '263723b6f0c144e8728a5cc04df51285f629b4eec7dbc9d63ec896c375e0436f', 250)
  if (!viewerPath) compareViewer('validation/vba-native/2026-12-31/all-rows-39.json', 'a0323a38119581ce1f25d9f34c4187a137b9b90e17af1c89d9a4d1bdc86839d5', 500)
  compareViewer(viewerPath || 'validation/vba-native/2026-12-31/all-rows-40.json', viewerPath ? undefined : 'f0ce01028e8076d421d07f79cd41da83ea6fac286909065d6eb780276fb9da15')
} else if (viewerPath) compareViewer(viewerPath)
else if (!capture && large) {
  // The V35 recording ends at 500 orders. Require all eleven filtered
  // controls for current recordings, including the 1,000-order table.
  compareViewer(dir + 'visible-invoices.json', 'b8f57f5691ed65dc3256d68f40108f8ff7a6ef149a7171543f503ed43dbaae12', 500)
  compareViewer(dir + 'large-viewer.json', '0436ea80cf09d6c38c377e08a3ea65b2c8028a9d543865ab75c9bb4054c58cd9')
} else if (!capture) {
  compareViewer(dir + 'scale-viewer.json', '76635d4b4d6ad49e0d9f67e211cf8c34e781ac5a18ebce4f0e3e21fde5f47984')
}
