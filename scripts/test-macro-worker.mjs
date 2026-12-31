import { tableBatchChecks } from './vba-table-batch-checks.mjs'
import { multiChecks, recordMulti } from './vba-multi-checks.mjs'
import { dashboardChecks, recordDashboard } from './vba-dashboard-checks.mjs'
import { subtotalChainChecks, subtotalChecks, recordSubtotals } from './vba-subtotal-checks.mjs'
import { rangeLocalChecks } from './vba-range-local-checks.mjs'
import { stringChecks } from './vba-string-checks.mjs'
import { errorChecks } from './vba-error-checks.mjs'
import { integerTypeChecks } from './vba-integer-type-checks.mjs'
import { explicitConversionChecks } from './vba-explicit-conversion-checks.mjs'
import { conversionChecks } from './vba-conversion-checks.mjs'
import { currencyCellChecks } from './vba-currency-cell-checks.mjs'
import { edgeChecks, recordEdges } from './vba-edge-checks.mjs'
import { integerChecks } from './vba-integer-checks.mjs'
import { sortFilterChecks } from './vba-sort-filter-checks.mjs'
import { sandboxChecks } from './vba-sandbox-checks.mjs'
import { summaryChainChecks } from './vba-summary-chain-checks.mjs'
import { summarySubChecks } from './vba-summary-sub-checks.mjs'
import { roundingChainChecks } from './vba-rounding-chain-checks.mjs'
import { roundingSubChecks } from './vba-rounding-sub-checks.mjs'
import { productChainChecks } from './vba-product-chain-checks.mjs'
import { productSubChecks } from './vba-product-sub-checks.mjs'
import { indexChainChecks } from './vba-index-chain-checks.mjs'
import { indexSubChecks } from './vba-index-sub-checks.mjs'
import { statisticsChainChecks } from './vba-statistics-chain-checks.mjs'
import { statisticsSubChecks } from './vba-statistics-sub-checks.mjs'
import { aggregateChainChecks } from './vba-aggregate-chain-checks.mjs'
import { aggregateSubChecks } from './vba-aggregate-sub-checks.mjs'
import { textChainChecks } from './vba-text-chain-checks.mjs'
import { textSubChecks } from './vba-text-sub-checks.mjs'
import { lookupChecks } from './vba-lookup-checks.mjs'
import { searchChecks } from './vba-search-checks.mjs'
import { rangeChecks } from './vba-range-checks.mjs'
import { tableRowChecks } from './vba-table-row-checks.mjs'
import { tableChecks } from './vba-table-checks.mjs'
import { navigationChecks } from './vba-navigation-checks.mjs'
import { selectionChecks } from './vba-selection-checks.mjs'
import { thisWorkbookChecks } from './vba-thisworkbook-checks.mjs'
import { namedChecks } from './vba-named-checks.mjs'
import { chainChecks } from './vba-chain-checks.mjs'
import { bulkChecks } from './vba-bulk-checks.mjs'
import { collectionChecks } from './vba-collection-checks.mjs'
import { dateChecks } from './vba-date-checks.mjs'
import { redimChecks } from './vba-redim-checks.mjs'
import { eachChecks } from './vba-each-checks.mjs'
import { arrayChecks } from './vba-array-checks.mjs'
import { byrefChecks } from './vba-byref-checks.mjs'
import { variantChecks } from './vba-variant-checks.mjs'
import { currencyChecks } from './vba-currency-checks.mjs'
import { caseChecks } from './vba-case-checks.mjs'
// Dedicated browser test host. Only synthetic, in-memory fixtures. Each
// invocation requires a new trusted browser click through the production gate.
import assert from 'node:assert/strict'
import { createServer } from 'node:http'
import { readFileSync } from 'node:fs'
import { once } from 'node:events'
import { chromium } from '@playwright/test'
import { build } from 'vite'
import './build-macro-worker.mjs'

const worker = readFileSync('dist/officeview-vba.js')
const bundle = await build({ configFile: false, publicDir: false, build: {
  write: false, lib: { entry: 'src/worker/vba/host.ts', formats: ['es'] },
} })
const host = bundle[0].output[0].code
const html = `<!doctype html><meta charset="UTF-8"><textarea></textarea><button>Run once</button><button hidden id="cancel">Cancel</button><output></output>
<script type="module">
import { dispatchOnce } from '/host.js'
const output = document.querySelector('output')
let run = 0
document.querySelector('button').onclick = async event => {
  const { source, name, pure, args, enabled, cancel, replay, interrupt, workbook, named, tables, tableRows = [], chain, dependent, batch, templates, epoch = 0, active = 0, pick } = JSON.parse(document.querySelector('textarea').value)
  const controller = new AbortController()
  document.getElementById('cancel').onclick = () => controller.abort()
  try {
    const result = dispatchOnce(event, enabled, {run: ++run, document: 7, overlay: 0}, controller.signal, w => {
      w.write(batch ? 4 : dependent ? 3 : chain ? 2 : +pure); w.write(epoch)
      if (!chain) { w.write(0); w.string(name) }
      if ((dependent || batch) && !source) w.write(0)
      else { w.write(1); w.string(source, 1048576) }
      if (chain) {
        if (templates) w.write(0x524f5731)
        w.write(chain.length)
        if (batch) {
          w.write(batch.length)
          for (const index of batch) w.write(index)
        }
        for (const [i, ops] of chain.entries()) {
          if (templates?.[i] != null) {
            w.write(0); w.write(templates[i])
            if (templates[i] !== i) {
              for (const [op, v] of ops) {
                if (op === 0) w.scalar(v)
                if (op === 1) w.write(v)
              }
              continue
            }
          }
          w.write(ops.length)
          for (const [kind, arg, count, module = 0] of ops) {
            w.write(kind)
            if (kind === 0) w.scalar(arg)
            if (kind === 1) w.write(arg)
            if (kind === 10) w.write(arg)
            if (kind === 11) w.string(arg)
            if (kind === 13 || kind === 15 || kind === 16 || kind === 21) w.write(arg)
            if (kind === 14) w.scalar(arg ?? null)
            if (kind === 12 || kind === 17 || kind === 22) { w.write(arg); w.write(count) }
            if (kind === 8) { w.write(arg); w.write(count) }
            if (kind === 2) { w.write(module); w.string(arg); w.write(count) }
          }
        }
        return
      }
      w.write(args.length); for (const value of args) w.scalar(value)
      if (!pure) {
        w.write(workbook.length); w.write(pick ? (active | (1 << 18)) >>> 0 : active)
        if (pick) for (const coordinate of pick) w.write(coordinate)
        for (const [sheet, [name, cells, unsafe]] of workbook.entries()) {
          w.string(name); w.write(cells.length + (unsafe ? 0x80000000 : 0) + (tableRows.includes(sheet) ? 0x40000000 : 0))
          for (const [r, c, state, v] of cells) { w.write(r); w.write(c); w.write(state); w.scalar(v) }
        }
        if (tables) {
          w.write(0x54424c31); w.write(tables.length)
          for (const [sheet, name, r, c, lastRow, lastCol, columns] of tables) {
            w.write(sheet); w.string(name)
            for (const n of [r, c, lastRow, lastCol]) w.write(n)
            for (const column of columns) w.string(column)
          }
        }
        if (named) {
          w.write(named.length)
          for (const [sheet, name, ...bounds] of named) {
            w.write(sheet); w.string(name)
            for (const n of bounds) w.write(n)
          }
        }
      }
    })
    if (replay) {
      const repeated = await dispatchOnce(event, enabled, {run, document: 7, overlay: 0}, controller.signal, () => {})
        .then(() => 'accepted', error => error.message)
      if (repeated !== 'MacroConsentError') throw new Error('replayed event: ' + repeated)
    }
    if (interrupt === 'pagehide') window.dispatchEvent(new Event('pagehide'))
    if (interrupt === 'visibilitychange') document.dispatchEvent(new Event('visibilitychange'))
    if (cancel) controller.abort()
    const r = await result, messages = []
    if (chain) {
      const results = []
      for (let n = r.uint(); n; n--) results.push(r.value())
      r.done()
      output.textContent = JSON.stringify(results)
      return
    }
    while (r.uint() === 1) messages.push(r.text(1024))
    const value = r.value()
    const changes = [], currency = []
    for (let n = r.uint(); n; n--) {
      const prefix = r.uint(), formatted = prefix === 0x40000000
      const first = formatted ? r.uint() : prefix
      const origin = first === 0x80000000 ? r.uint() : undefined
      const sheet = origin === undefined ? first : r.uint()
      const row = r.uint(), col = r.uint(), value = r.value()
      if (origin !== undefined) {
        const source = workbook[sheet][1].find(c => c[0] === origin + 1 && c[1] === col + 1)
        if (!source || source[2] & 16 || typeof value !== 'string' || value !== source[3]) throw Error('invalid text origin')
      }
      changes.push([sheet, row, col, value])
      // A1-style, so a check reads like the cells Excel reformatted.
      if (formatted) currency.push((workbook.length > 1 ? sheet + '!' : '') + String.fromCharCode(65 + col) + (row + 1))
    }
    let filter
    if (r.remaining) {
      if (r.uint() !== 1) throw Error('filter count')
      filter = Array.from({length: 5}, () => r.uint())
      for (let n = r.uint(); n; n--) filter.push(r.uint())
    }
    r.done()
    output.textContent = JSON.stringify({messages, value, ...(changes.length ? {changes} : {}), ...(currency.length ? {currency} : {}), ...(filter ? {filter} : {})})
  } catch (e) { output.textContent = e.message }
}
</script>`
let policy = true, stall = false, transportFixture
const unexpected = []
const server = createServer((req, res) => {
  if (req.url === '/') { res.setHeader('Content-Type', 'text/html'); return res.end(html) }
  res.setHeader('Content-Type', 'text/javascript')
  if (req.url === '/host.js') return res.end(host)
  if (req.url === '/officeview-vba.js') {
    res.setHeader('Cache-Control', 'no-store')
    if (policy) res.setHeader('Content-Security-Policy', "default-src 'none'; connect-src 'none'; script-src 'none'; worker-src 'none'")
    if (stall && req.method === 'GET') return setTimeout(() => res.destroy(), 2100)
    return res.end(transportFixture ?? worker)
  }
  if (req.url !== '/favicon.ico') unexpected.push(req.url)
  res.writeHead(404).end()
})
server.listen(0, '127.0.0.1')
await once(server, 'listening')
let browser
try {
  browser = await chromium.launch({ channel: process.env.OV_CHROME_CHANNEL || undefined })
  const page = await browser.newPage()
  page.setDefaultTimeout(5000)
  page.on('pageerror', e => console.error(e.message))
  const origin = 'http://127.0.0.1:' + server.address().port
  page.on('request', r => { if (!r.url().startsWith(origin + '/')) unexpected.push(r.url()) })
  page.on('dialog', d => { unexpected.push(d.type()); void d.dismiss() })
  await page.goto(origin)
  const storage = () => page.evaluate(() => [localStorage.length, sessionStorage.length, document.cookie])
  const before = await storage()
  page.on('popup', () => unexpected.push('popup'))
  page.on('download', () => unexpected.push('download'))
  const output = page.locator('output')
  let tests = 0
  async function check(source, expected, options = {}) {
    await page.locator('textarea').fill(JSON.stringify({ source, name: 'Main', pure: false, args: [], workbook: [['Data', []]], enabled: true, ...options }))
    await output.evaluate(el => { el.textContent = '' })
    const run = page.getByRole('button', { name: 'Run once', exact: true })
    if (options.synthetic) await run.evaluate(button => button.click())
    else await run.click()
    await page.waitForFunction(() => !!document.querySelector('output').textContent)
    const result = await output.textContent()
    if (typeof expected === 'string') assert.ok(result.startsWith(expected), expected + ' vs ' + result)
    else if (typeof expected === 'function') expected(JSON.parse(result))
    else assert.deepEqual(JSON.parse(result), expected)
    tests++
  }
  const sub = body => 'Sub Main()\n' + body + '\nEnd Sub'
  await sandboxChecks(page, check, sub('MsgBox "ok"'), worker, fixture => { transportFixture = fixture })
  await tableBatchChecks(check)
  const edges = await edgeChecks(check, sub)
  await integerChecks(check, sub)
  await currencyCellChecks(check, sub)
  await errorChecks(check, sub)
  await rangeLocalChecks(check, sub)
  await stringChecks(check, sub)
  await integerTypeChecks(check, sub)
  await conversionChecks(check, sub)
  await explicitConversionChecks(check, sub)
  await summaryChainChecks(check)
  await summarySubChecks(check)
  await roundingChainChecks(check)
  await roundingSubChecks(check)
  await productChainChecks(check)
  await productSubChecks(check)
  await indexChainChecks(check)
  await indexSubChecks(check)
  await aggregateChainChecks(check)
  await aggregateSubChecks(check)
  await statisticsChainChecks(check)
  await statisticsSubChecks(check)
  await textChainChecks(check)
  await textSubChecks(check)
  await lookupChecks(check)
  await searchChecks(check)
  await rangeChecks(check)
  await tableChecks(check)
  await tableRowChecks(check, sub)
  const multi = await multiChecks(check, sub)
  const dashboard = await dashboardChecks(check, sub)
  const subtotals = await subtotalChecks(check, sub)
  const filteredTotals = await subtotalChainChecks(check)
  await selectionChecks(check, sub)
  await thisWorkbookChecks(check, sub)
  await namedChecks(check)
  await navigationChecks(check)
  await chainChecks(check)
  await bulkChecks(check, sub)
  await collectionChecks(check, sub)
  await dateChecks(check, sub)
  await redimChecks(check, sub)
  await eachChecks(check, sub)
  await arrayChecks(check, sub)
  const good = sub('MsgBox "ok"')
  await check(good, 'MacroConsentError', { enabled: false })
  await check(good, 'MacroConsentError', { synthetic: true })
  await check(good, 'MacroCancelledError', { cancel: true })
  policy = false
  await check(good, 'MacroIsolationError')
  policy = true
  stall = true
  await check(good, 'MacroLimitError')
  stall = false
  await check(good, { messages: ['ok'], value: null })
  await check(sub('Dim x As Long\nFor x = 3 To 1 Step -1\nIf x = 2 Then\nMsgBox "two"\nElse\nMsgBox "other"\nEnd If\nNext x'),
    { messages: ['other', 'two', 'other'], value: null })
  await check('Function Main(ByVal x As Double) As Double\nMain = Twice(x) + 1\nEnd Function\nPrivate Function Twice(ByVal n As Double) As Double\nTwice = n * 2\nEnd Function',
    { messages: [], value: 8 }, { pure: true, args: [3.5] })
  await check(sub('MsgBox Mid("abc", 2, 1) & Trim(" test ")'), { messages: ['btest'], value: null })
  await check(sub('Dim i As Long\ni = 0\nDo While i < 3\ni = i + 1\nLoop\nIf i = 3 Then\nMsgBox "ok"\nEnd If'), { messages: ['ok'], value: null })
  await check(sub('If True Then\nMsgBox "yes"\nElseIf True Then\nMsgBox "no"\nEnd If'), { messages: ['yes'], value: null })
  await check(sub('MsgBox "discard"\nDim n As Double\nn = 1 / 0'), 'MacroRuntimeError')
  await check(sub('MsgBox "limit"\n'.repeat(9)), 'MacroLimitError')
  await check(sub('Do While True\nLoop'), 'MacroLimitError')
  await check(sub('Call Main()'), 'MacroLimitError')
  await check(sub('Dim x As String\nx = "x"\nDo While True\nx = x & x\nLoop'), 'MacroLimitError')
  await check(sub('MsgBox "first"\nDim n As Long\nn = 2147483647 + 1'), 'MacroRuntimeError')
  await check(sub('If False Then\nUnknownCall()\nEnd If'), 'MacroUnsupportedError')
  for (const operation of ['Shell','CreateObject','GetObject','Declare','Open','SendKeys','GetSetting','Environ','Clipboard','DDEInitiate','CallByName','Evaluate','Execute','Application.Run','ExecuteExcel4Macro','RefreshAll','FollowHyperlink','SaveAs','PrintOut','SendMail','VBProject']) {
    await check(sub('If False Then\n' + operation + ' "inert"\nEnd If'), 'MacroForbiddenError')
  }
  await check(good, { messages: ['ok'], value: null })
  const workbook = [['Data', [[1,1,0,11],[2,2,1,3]]], ['Totals', []]]
  await check(sub('Dim n As Long\nn = Cells(1,1).Value\nDim i As Long\nFor i = 1 To Range("B2").Value2\nn = n + i\nNext i\nCells(1,2).Value = n'),
    { messages: [], value: null, changes: [[0,0,1,17]] }, { workbook })
  await check(sub('Cells(1,1).Value = 6 / 2\nDim n As Long\nn = Cells(1,1).Value\nCells(1,2).Value = n'),
    { messages: [], value: null, changes: [[0,0,0,3],[0,0,1,3]] })
  await check(sub('Dim n As Long\nn = Cells(1,1).Value\nCells(1,2).Value = n'),
    { messages: [], value: null, changes: [[0, 0, 1, 2]] }, { workbook: [['Data', [[1, 1, 0, 1.5]]]] })
  for (const value of [2147483648, -2147483649]) {
    await check(sub('Dim n As Long\nn = Cells(1,1).Value'), 'MacroRuntimeError (overflow', { workbook: [['Data', [[1,1,0,value]]]] })
  }
  await check(sub('Worksheets("Totals").Cells(2, 1).Value2 = Range("A1").Value + 2\nRange("A1").ClearContents'),
    { messages: [], value: null, changes: [[1,1,0,13],[0,0,0,null]] }, { workbook })
  await check(sub('Range("C1:C2").Value = "yes"\nCells(2, 3).Value = "done"'),
    { messages: [], value: null, changes: [[0,0,2,'yes'],[0,1,2,'done']] })
  await check(sub('Range("A1").Value = Range("A2:D4").Columns.Count'),
    { messages: [], value: null, changes: [[0,0,0,4]] })
  await check(sub('Range("A1:B2").Value = 0'), 'MacroProtectionError', { workbook })
  await check(sub('Cells(1, 16385).Value = 1'), 'MacroProtectionError')
  await check(sub('Range("A1:A1001").ClearContents'), 'MacroLimitError')
  await check(sub('Range("[Other]Sheet!B1").Value = 1'), 'MacroUnsupportedError')
  await check('Function Main() As Double\nMain = Range("A1").Value\nEnd Function', 'MacroUnsupportedError', {pure: true})
  for (const [root, ref] of [['ActiveSheet', 'ActiveSheet.Range("A1")'], ['rAnGe', 'Range("A1")'],
    ['Cells', 'Cells(1, 1)'], ['Worksheets', 'Worksheets("Data").Range("A1")']]) {
    await check(sub('Dim ' + root + ' As Long\n' + ref + '.Value = 7'), 'MacroUnsupportedError', { workbook })
  }
  await check(sub('Call SetCell(1)') + '\nPrivate Sub SetCell(ByVal Cells As Long)\nCells(1, 1).Value = 7\nEnd Sub', 'MacroUnsupportedError')
  await check(sub('ActiveSheet.Range("A1").Value = 7') + '\nPrivate Sub ActiveSheet()\nEnd Sub', 'MacroUnsupportedError')
  for (const result of ['True','False']) {
    const source = sub('If False Then\nMsgBox "first"\nElseIf CheckIt() And True Then\nMsgBox "match"\nElse\nMsgBox "fallback"\nEnd If') +
      '\nPrivate Function CheckIt() As Boolean\nCheckIt = ' + result + '\nEnd Function'
    await check(source, { messages: [result === 'True' ? 'match' : 'fallback'], value: null })
  }
  await check('Function Main() As Double\nMain = Hidden()\nEnd Function\nPrivate Function Hidden() As Double\nIf False Then\nHidden = Range("A1").Value\nEnd If\nEnd Function', 'MacroUnsupportedError', {pure: true})
  await check(sub('Call Other()') + '\nPrivate Sub Other()\nCall Main()\nEnd Sub', 'MacroLimitError')
  await check(sub('If False Then\nCall Other()\nEnd If') + '\nPrivate Sub Other()\nsHeLl "inert"\nEnd Sub', 'MacroForbiddenError')
  await check(sub('Cells(1,1).Value = 1\nMsgBox "discard"\nDo While True\nLoop'), 'MacroLimitError')
  await check(good, { messages: ['ok'], value: null })
  await check(sub('Dim i As Long\nFor i = 1 To 2\nIf True Then\nExit For\nEnd If\nNext i\nCells(1,1).Value = i'),
    { messages: [], value: null, changes: [[0,0,0,1]] })
  await check(sub('Dim i As Long\nDo While True\nFor i = 1 To 2\nExit Do\nNext i\nLoop\nFor i = 1 To 2\nMsgBox "ok"\nNext i'),
    { messages: ['ok','ok'], value: null })
  await check(sub('Range("A" & "1").Value = 3'), 'MacroUnsupportedError')
  await check(sub('Worksheets("Da" & "ta").Range("A1").Value = 3'), 'MacroUnsupportedError')
  for (const name of ['Auto_Open', 'Workbook_Open', 'Document_Open']) {
    await check('Sub ' + name + '()\nEnd Sub', 'MacroForbiddenError', { name })
  }
  await check(sub('MsgBox "<b>text</b>"'), { messages: ['<b>text</b>'], value: null })
  await sortFilterChecks(check, sub)
  // A dependent recalculation has no modules. Its entire plan is checked
  // before evaluation, even if an earlier cell would divide by zero.
  const dependent = { dependent: true, chain: [[[0, 254], [0, 2], [5]], [[1, 0], [0, 1], [19]]] }
  await check('', [508, 509], dependent)
  await check(sub('MsgBox "discard"'), 'MacroSyntaxError (invalid message', dependent)
  await check('', 'MacroUnsupportedError (dependent function', { dependent: true,
    chain: [[[0, 1], [0, 0], [6]], [[1, 0], [2, 'Helper', 1]]] })
  await check('', 'MacroRuntimeError (division by zero', { dependent: true, chain: [[[0, 1], [0, 0], [6]]] })
  // Batch outputs may share prerequisites or feed later outputs. The
  // reply still contains every planned cell, in formula order.
  const independent = [[[0, 2]], [[0, 3]]]
  await check('', [2, 3], { batch: [0, 1], chain: independent })
  await check('', 'MacroUnsupportedError (unused formula', { dependent: true, chain: independent })
  const indexes = Array.from({ length: 128 }, (_, i) => i)
  await check('', indexes, { batch: indexes, chain: indexes.map(i => [[0, i]]) })
  await check('', 'MacroLimitError (chain cells', { batch: [0, 128], chain: Array(129).fill([[0, 1]]) })
  const shared = [...dependent.chain, [[1, 0], [0, 2], [6]]]
  await check('', [508, 509, 254], { batch: [1, 2], chain: shared })
  await check('', [508, 509, 254], { batch: [0, 1, 2], chain: shared })
  await check(sub('MsgBox "discard"'), 'MacroSyntaxError (invalid message', { batch: [1, 2], chain: shared })
  for (const batch of [[], [2], [0, 1, 2, 3]])
    await check('', 'MacroUnsupportedError (batch outputs', { batch, chain: shared })
  for (const batch of [[1, 1, 2], [2, 1], [1, 3]])
    await check('', 'MacroUnsupportedError (batch index', { batch, chain: shared })
  for (const batch of [[0, 2], [0, 1]])
    await check('', 'MacroUnsupportedError (unused formula', { batch, chain: shared })
  const divideByZero = [[0, 1], [0, 0], [6]]
  await check('', 'MacroUnsupportedError (dependent function', { batch: [0, 1],
    chain: [divideByZero, [[1, 0], [2, 'Helper', 1]]] })
  await check('', 'MacroUnsupportedError (chain reference', { batch: [0, 1], chain: [[[1, 1]], [[0, 2]]] })
  await check('', 'MacroRuntimeError (division by zero', { batch: [0, 1], chain: [[[0, 2]], divideByZero] })
  await caseChecks(check, sub)
  await currencyChecks(check, sub)
  await variantChecks(check, sub)
  await byrefChecks(check, sub)
  await check(sub('Dim rates(1 To 3) As Long\nrates(1) = 2'), { messages: [], value: null })
  await check(sub('Abs(1) = 2'), 'MacroUnsupportedError')
  // Transport-only fixtures have empty input and contain no interpreter.
  // Reject a truncated reply, a previous run and a v6 reply with the correct stamp.
  transportFixture = 'self.onmessage = () => postMessage(new ArrayBuffer(8))'
  await check('', 'MacroProtocolError')
  transportFixture = 'self.onmessage = () => { const b = new ArrayBuffer(262144); new Uint32Array(b).set([32,7,1,7,0,0,0,0]); postMessage(b,[b]) }'
  await check('', 'MacroStaleError')
  transportFixture = 'self.onmessage = e => { const b = new ArrayBuffer(262144), run = new Uint32Array(e.data, 12*1024*1024, 3)[2]; new Uint32Array(b).set([32,6,run,7,0,0,0,0]); postMessage(b,[b]) }'
  await check('', 'MacroStaleError')
  transportFixture = undefined
  await page.evaluate(() => { window.Worker = undefined })
  await check('', 'MacroIsolationError')
  await page.reload()
  await check(good, { messages: ['ok'], value: null })
  assert.equal(page.url(), origin + '/')
  assert.deepEqual(await storage(), before)
  assert.deepEqual(unexpected, [])
  recordMulti(multi, worker, browser.version())
  recordDashboard(dashboard, worker, browser.version())
  recordEdges(edges, worker, browser.version())
  recordSubtotals(subtotals, worker, browser.version(), filteredTotals)
  console.log(tests, 'isolated worker checks passed')
} finally {
  await browser?.close()
  server.closeAllConnections()
  server.close()
}
