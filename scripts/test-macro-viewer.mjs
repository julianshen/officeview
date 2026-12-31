// Synthetic workbook. Only the dedicated worker receives a confirmed run.
import { createHash } from 'node:crypto'
import assert from 'node:assert/strict'
import { createServer } from 'node:http'
import { existsSync, readFileSync, writeFileSync } from 'node:fs'
import { once } from 'node:events'
import { chromium } from '@playwright/test'
import { build } from 'vite'
import './build-macro-worker.mjs'

// Optional record of what the viewer displayed after each confirmed run. The
// file must not exist yet and is written only when every check has passed.
const expanded = process.env.OV_VBA_EXPANDED === '1'
const observationsPath = process.env.OV_VBA_OBSERVATIONS
if (observationsPath && existsSync(observationsPath)) throw new Error('OV_VBA_OBSERVATIONS already exists: ' + observationsPath)
const prospective = process.env.OV_VBA_PROSPECTIVE === '1'
if (prospective && (expanded || !observationsPath)) throw Error('Prospective checks require a separate observation file and no expansion')
const observations = []
const allRowsPath = process.env.OV_VBA_ALL_ROWS_VIEWER
if (allRowsPath && existsSync(allRowsPath)) throw Error('Choose a new all-row observation file')
const scalePath = process.env.OV_VBA_SCALE_VIEWER
if (scalePath && existsSync(scalePath)) throw Error('Choose a new scale observation file')
const invoicePath = process.env.OV_VBA_INVOICE_VIEWER
if (invoicePath && existsSync(invoicePath)) throw Error('Choose a new invoice observation file')
const multiPath = process.env.OV_VBA_MULTI_VIEWER
if (multiPath && existsSync(multiPath)) throw Error('Choose a new multi-range observation file')
const calculatedPath = process.env.OV_VBA_CALCULATED_OBSERVATIONS
if (calculatedPath && existsSync(calculatedPath)) throw Error('Choose a new calculated observation file')

const worker = readFileSync('dist/officeview-vba.js')
const [bundle] = await build({
  configFile: false, publicDir: false, logLevel: 'error', define: { 'process.env.NODE_ENV': '"production"' },
  build: { write: false, lib: { entry: 'tests/helpers/vba-viewer.tsx', formats: ['es'], fileName: () => 'app.js' } },
})
const files = new Map(bundle.output.filter(o => o.type === 'chunk').map(o => ['/' + o.fileName, o.code]))
const requests = []
let holdPreflight = false
const server = createServer((req, res) => {
  if (req.url === '/') {
    res.setHeader('Content-Type', 'text/html')
    const observe = `<script>window.__ovVbaObserve = true; window.__ovVbaExpanded = ${expanded}; window.__ovVbaProspective = ${prospective}</script>`
    return res.end('<!doctype html><meta charset="utf-8"><div id="demo"></div>' + observe + '<script type="module" src="/app.js"></script>')
  }
  res.setHeader('Content-Type', 'text/javascript')
  if (req.url === '/officeview-vba.js') {
    requests.push(req.method)
    res.setHeader('Cache-Control', 'no-store')
    res.setHeader('Content-Security-Policy', "default-src 'none'; connect-src 'none'; script-src 'none'; worker-src 'none'")
    if (holdPreflight && req.method === 'HEAD') return server.emit('preflight', res)
    return res.end(worker)
  }
  if (files.has(req.url)) return res.end(files.get(req.url))
  res.writeHead(404).end()
})
server.listen(0, '127.0.0.1')
await once(server, 'listening')
let browser, page
try {
  browser = await chromium.launch({ channel: process.env.OV_CHROME_CHANNEL || undefined })
  page = await browser.newPage({ viewport: { width: 1240, height: 940 } })
  page.setDefaultTimeout(6000)
  page.on('pageerror', e => console.error(e.message))
  const button = name => page.getByRole('button', { name, exact: true })
  const grid = page.getByRole('grid')
  const cell = col => page.locator('[role="row"][aria-rowindex="2"] [role="gridcell"][aria-colindex="' + col + '"]')
  const verify = async (a,b) => {
    await cell(2).waitFor({ state: 'attached' })
    assert.match(await cell(2).textContent(), new RegExp('\\b' + a + '\\b'))
    assert.match(await cell(3).textContent(), new RegExp('\\b' + b + '\\b'))
  }
  await page.goto('http://127.0.0.1:' + server.address().port)
  await grid.waitFor()
  await verify(5,10)
  assert.equal(await button('Choose a macro').count(), 0)
  assert.equal(await button('Review macro for Submit').count(), 0)
  await button('Enable').click()
  await button('Choose a macro').waitFor()
  assert.equal(await page.getByText(/They are not run/).count(), 0)
  await button('Macros').click()
  await page.locator('section[aria-label="VBA source"] pre').waitFor()
  const originalSource = await page.locator('pre').textContent()
  assert.match(originalSource, /Function Tax/)
  const sourceFind = page.getByRole('searchbox', { name: 'Find in modules' })
  await sourceFind.fill('function tax')
  await sourceFind.press('Enter')
  assert.equal(await page.locator('pre mark').textContent(), 'Function Tax')
  assert.equal(await page.locator('pre').textContent(), originalSource)
  assert.deepEqual(requests, [])
  await button('Macros').click()
  await button('Review macro for Submit').click()
  await button('Run once').waitFor()
  assert.deepEqual(requests, [])
  const stale = page.getByText(/Dependent formulas and charts may show stale values/)
  await button('Print').waitFor()
  await button('Run once').click()
  await button('Reset to saved values').waitFor()
  await verify(7,10)
  await stale.waitFor()
  assert.equal(await button('Print').count(), 0)
  await button('Reset to saved values').click()
  await button('Print').waitFor()
  assert.equal(await stale.count(), 0)
  await verify(5,10)
  await grid.press('ArrowRight')
  const menu = page.locator('section[aria-label="Manual Excel macros"] select')
  await menu.selectOption({ label: 'Book.Tax' })
  assert.deepEqual(requests, ['HEAD','GET'])
  await button('Calculate this cell once').click()
  await button('Reset to saved values').waitFor()
  await verify(5,15)
  await button('Reset to saved values').click()
  await verify(5,10)
  await button('Review macro for New order').click()
  assert.deepEqual(requests, ['HEAD','GET','HEAD','GET'])
  await button('Run once').press('Enter')
  await button('Reset to saved values').waitFor()
  await verify(9,10)
  await button('Reset to saved values').click()
  await menu.selectOption({ label: 'Book.Total' })
  await button('Run once').click()
  await button('Reset to saved values').waitFor()
  await verify(7,10)
  await button('Revoke').click()
  await verify(5,10)
  assert.deepEqual(requests, Array(4).fill(['HEAD','GET']).flat())
  const switchTo = name => page.getByRole('combobox', { name: 'Workbook' }).selectOption({ label: name })
  await button('Enable').click()
  await button('Toggle notice').click()
  await page.getByText('Experimental macros require confirmation.').waitFor()
  assert.equal(await button('Macros').count(), 0)
  await button('Toggle copy').click()
  await grid.waitFor()
  assert.equal(await button('Choose a macro').count(), 0)
  assert.equal(await button('Review macro for Submit').count(), 0)
  await button('Toggle copy').click()
  await button('Toggle notice').click()
  await button('Choose a macro').waitFor()
  // The response is deliberately held. An aborted HEAD must close before
  // the server replies, so a late preflight cannot launch a worker.
  for (const action of ['Cancel', 'Revoke', 'Replace']) {
    await button('Review macro for Submit').click()
    holdPreflight = true
    const pending = once(server, 'preflight', { signal: AbortSignal.timeout(6000) })
    await button('Run once').click()
    const [response] = await pending
    const closed = once(response, 'close', { signal: AbortSignal.timeout(3000) })
    if (action === 'Replace') await switchTo('signed')
    else await button(action).click()
    await closed
    holdPreflight = false
    if (action === 'Revoke') await button('Enable').click()
    if (action === 'Replace') await page.getByText(/Signature present, unverified/).waitFor()
    await verify(5,10)
    assert.equal(await button('Run once').count(), 0)
    assert.equal(await button('Reset to saved values').count(), 0)
  }
  assert.deepEqual(requests.slice(8), ['HEAD','HEAD','HEAD'])
  await button('Review macro for Submit').click()
  await button('Run once').waitFor()
  assert.equal(requests.length, 11)
  await button('Run once').click()
  await button('Reset to saved values').waitFor()
  await verify(7,10)
  for (const name of ['locked', 'automatic']) {
    await switchTo(name)
    await button('Choose a macro').waitFor()
    await verify(5,10)
    await button('Choose a macro').click()
    await page.getByText(/Unavailable. Check workbook restrictions/).waitFor()
    assert.equal(await button('Run once').count(), 0)
    assert.equal(await menu.count(), 0)
  }
  await switchTo('normal')
  await button('Choose a macro').waitFor()
  await verify(5,10)
  assert.deepEqual(requests.slice(8), ['HEAD','HEAD','HEAD','HEAD','GET'])
  // Recreating the scroll window with the 640 x 400 fallback would
  // clamp both axes before the smaller pane can be measured.
  await page.setViewportSize({ width: 400, height: 940 })
  const size = await page.addStyleTag({ content: '[data-testid="officeview-sheet-pane"] { height: 260px !important }' })
  await page.waitForFunction(() => {
    const scroller = document.querySelector('[data-testid="officeview-sheet-scroller"]')
    return scroller && scroller.clientWidth < 400 && scroller.clientHeight < 260
  })
  await button('Zoom in').press('Enter')
  const cornerZoom = await button('Reset zoom').textContent()
  assert.notEqual(cornerZoom, '100%')
  await page.getByRole('textbox', { name: 'Go To cell' }).fill('XFD1048576')
  await button('Go To').press('Enter')
  const edge = grid.locator('[role="gridcell"][aria-selected="true"]').filter({ hasText: 'XFD1048576,' })
  await edge.waitFor({ state: 'attached' })
  await button('Choose a macro').click()
  await menu.selectOption({ label: 'Book.Total' })
  const position = () => page.getByTestId('officeview-sheet-scroller').evaluate(el => [el.scrollLeft, el.scrollTop])
  const corner = await position()
  assert.ok(corner.every(n => n > 0))
  await button('Run once').click()
  await button('Reset to saved values').waitFor()
  for (const reset of [false, true]) {
    if (reset) await button('Reset to saved values').click()
    assert.equal(await button('Reset zoom').textContent(), cornerZoom)
    assert.deepEqual(await position(), corner)
    await edge.waitFor({ state: 'attached' })
  }
  await size.evaluate(el => el.remove())
  await page.setViewportSize({ width: 1240, height: 940 })
  const orders = page.getByRole('tab', { name: 'Orders' })
  await orders.press('Enter')
  await verify(6,11)
  await button('Zoom in').press('Enter')
  const zoom = await button('Reset zoom').textContent()
  assert.notEqual(zoom, '100%')
  await grid.press('ArrowRight')
  await menu.selectOption({ label: 'Book.Tax' })
  const offset = () => page.getByTestId('officeview-sheet-scroller').evaluate(el => el.scrollLeft)
  const left = await offset()
  assert.ok(left > 0)
  await button('Calculate this cell once').click()
  await button('Reset to saved values').waitFor()
  for (const expected of [18, 11]) {
    if (expected === 11) await button('Reset to saved values').click()
    assert.equal(await orders.getAttribute('aria-selected'), 'true')
    await cell(3).waitFor({ state: 'attached' })
    assert.equal(await cell(3).textContent(), 'B1, value ' + expected)
    assert.equal(await offset(), left)
    assert.equal(await cell(3).getAttribute('aria-selected'), 'true')
    assert.equal(await button('Reset zoom').textContent(), zoom)
  }
  await switchTo('rollback')
  await button('Choose a macro').waitFor()
  await button('Review macro for Submit').click()
  await button('Run once').click()
  await button('Reset to saved values').waitFor()
  await verify(7,10)
  await button('Review macro for New order').click()
  await button('Run once').click()
  await page.getByText(/MacroRuntimeError .*array subscript/).waitFor()
  assert.equal(await page.getByText(/Macro message: discard/).count(), 0)
  await verify(7,10)
  await grid.press('ArrowRight')
  await menu.selectOption({ label: 'Book.Tax' })
  await button('Calculate this cell once').click()
  await page.getByText(/MacroUnsupportedError .*unbound member/).waitFor()
  await verify(7,10)
  await button('Reset to saved values').click()
  await verify(5,10)
  await switchTo('normal')
  await button('Review macro for Submit').click()
  await button('Run once').click()
  await button('Reset to saved values').waitFor()
  for (const [name, error] of [
    ['TooLarge', /MacroRuntimeError .*overflow/],
    ['Lossy', /MacroUnsupportedError .*numeric precision/],
    ['Absent', /MacroUnsupportedError .*missing argument/],
  ]) {
    await menu.selectOption({ label: 'Book.' + name })
    await button('Run once').click()
    await page.getByText(error).waitFor()
    assert.equal(await page.getByText(/Macro message: discard/).count(), 0)
    await verify(7,10)
  }
  await button('Reset to saved values').click()
  await verify(5,10)
  const workflows = JSON.parse(await page.locator('body').getAttribute('data-workflows'))
  assert.equal(workflows.length, prospective ? 16 : expanded ? 300 : 198)
  // What the fixture page saw WorkbookSnapshot.view build, never the expectations.
  const observedView = () => page.evaluate(() => window.__ovVbaView)
  const seenSnapshots = new Set()
  async function typedSheets(id, before) {
    await page.waitForFunction(seq => window.__ovVbaView?.seq > seq && window.__ovVbaView.changed.length > 0, before)
    const view = await observedView()
    assert.equal(view.shown, id, id + ' observed while ' + view.shown + ' was shown')
    assert.ok(!seenSnapshots.has(view.snapshot), id + ' reuses the workbook snapshot of an earlier case')
    seenSnapshots.add(view.snapshot)
    for (const { sheet, address } of view.changed) {
      const values = view.sheets.find(s => s.name === sheet)?.values
      assert.ok(values && Object.hasOwn(values, address), id + ' changed ' + sheet + '!' + address + ' is not in the built view')
    }
    for (const { name, values } of view.sheets) for (const [address, value] of Object.entries(values)) {
      assert.ok(typeof value !== 'number' || (Number.isFinite(value) && !Object.is(value, -0)), id + ' ' + name + '!' + address + ' has no JSON form: ' + String(value))
    }
    return { changed: view.changed, sheets: view.sheets }
  }
  async function checkCells(id, expected) {
    const cells = await grid.getByRole('gridcell').allTextContents()
    const shown = {}
    for (const [address, value] of Object.entries(expected)) {
      const text = cells.find(s => s.startsWith(address + ', value '))
      const display = typeof value === 'boolean' ? String(value).toUpperCase() : String(value)
      const actual = text?.split(', value ')[1]?.split(', ')[0]
      assert.equal(actual, display, id + ' ' + address + ' ' + text)
      // The cell text is "<address>, value <text>", then "; original <address>"
      // for a moved row. A value that itself holds ", " must not be recorded cut.
      const whole = text.slice((address + ', value ').length).replace(/; original [A-Z]+[0-9]+$/, '')
      if (observationsPath) assert.equal(whole, actual, id + ' ' + address + ' shows more than was compared: ' + text)
      shown[address] = whole
    }
    return shown
  }
  // The reviewed direct call must show the same number the worker gets.
  // Check a literal against a cell reference and a larger formula.
  await switchTo('literal-precision')
  await button('Choose a macro').click()
  await menu.waitFor()
  for (const [address, arg, expected] of [['B2', '4503599627370490', -6], ['C2', '4503599627370496', 0], ['D2', null, -6]]) {
    const first = requests.length
    await page.getByRole('textbox', { name: 'Go To cell' }).fill(address)
    await button('Go To').press('Enter')
    await grid.locator('[role="gridcell"][aria-selected="true"]').filter({ hasText: address + ',' }).waitFor({ state: 'attached' })
    if (arg) {
      await menu.selectOption({ label: 'Book.Gap' })
      await page.getByText('Call: Gap(' + arg + ')', { exact: true }).waitFor()
    } else await button('Review formula chain').click()
    await checkCells('literal before', { B2: -99, C2: -99, D2: -99 })
    assert.equal(requests.length, first)
    await button(arg ? 'Calculate this cell once' : 'Calculate chain once').click()
    await button('Reset to saved values').waitFor()
    assert.deepEqual(requests.slice(first), ['HEAD', 'GET'])
    await checkCells('literal result', { B2: -99, C2: -99, D2: -99, [address]: expected })
    await button('Reset to saved values').click()
    await checkCells('literal reset', { B2: -99, C2: -99, D2: -99 })
  }
  await switchTo('selected-cells')
  await button('Choose a macro').waitFor()
  await grid.press('Control+Home')
  await grid.press('ArrowDown')
  await button('Review macro for Inspect cells').click()
  await button('Run once').waitFor()
  const selectionReview = page.getByLabel('Manual Excel macros')
  assert.match(await selectionReview.innerText(), /Active cell A2 · Selection A2/)
  await grid.press('Shift+ArrowRight')
  assert.equal(await button('Run once').count(), 0)
  await button('Review macro for Inspect cells').click()
  await button('Run once').waitFor()
  assert.match(await selectionReview.innerText(), /Active cell B2 · Selection A2:B2/)
  await button('Run once').click()
  await button('Reset to saved values').waitFor()
  await checkCells('selected cells', { A2: 4, B2: 6, C2: 6, D2: 10 })
  await button('Reset to saved values').click()
  await checkCells('selection reset', { C2: -1, D2: -1 })
  await switchTo('batch')
  await button('Review macro for Set units').click()
  await button('Run once').click()
  const targets = page.getByRole('textbox', { name: 'Dependent formulas on this sheet' })
  await targets.waitFor()
  const beforeBatch = requests.length
  const staged = { A2: 7, B2: -1, C2: -2, D2: -3, E2: -4, F2: -5 }
  await targets.fill('C2,F2')
  await button('Review batch').click()
  const macroBar = page.getByLabel('Manual Excel macros')
  assert.match(await macroBar.innerText(), /no edited input/)
  assert.equal(await button('Recalculate once').count(), 0)
  await targets.fill('C2:E2')
  await button('Review batch').click()
  await checkCells('batch before confirmation', staged)
  assert.equal(requests.length, beforeBatch)
  await button('Recalculate once').click()
  await macroBar.getByRole('status').filter({ hasText: 'division by zero' }).waitFor()
  await checkCells('failed batch', staged)
  assert.deepEqual(requests.slice(beforeBatch), ['HEAD', 'GET'])
  await button('Review batch').click()
  await button('Edit batch').click()
  await targets.fill('C2:D2')
  await button('Review batch').click()
  const disclosure = await macroBar.innerText()
  assert.ok(disclosure.includes('Outputs C2, D2') && disclosure.includes('B2, C2, D2') &&
    disclosure.includes('edited inputs A2. No VBA source is sent.'))
  assert.equal(requests.length, beforeBatch + 2)
  await button('Recalculate once').click()
  await macroBar.getByRole('status').filter({ hasText: 'Run complete.' }).waitFor()
  await checkCells('batch', { ...staged, B2: 70, C2: 75, D2: 65 })
  assert.deepEqual(requests.slice(beforeBatch), ['HEAD', 'GET', 'HEAD', 'GET'])
  await button('Reset to saved values').click()
  await grid.getByRole('gridcell').filter({ hasText: 'A2, value 3' }).waitFor({ state: 'attached' })
  await checkCells('batch reset', { ...staged, A2: 3 })
  assert.equal(await targets.count(), 0)
  await switchTo('labels')
  await button('Review macro for Clean labels').click()
  await checkCells('saved labels', { A2: 'sku_07:Paid', B2: 'pending', C2: -1 })
  await button('Run once').click()
  await button('Reset to saved values').waitFor()
  await checkCells('clean labels', { A2: 'sku_07:Paid', B2: 'SKU-07/paid', C2: 4 })
  await button('Reset to saved values').click()
  await grid.getByRole('gridcell').filter({ hasText: 'B2, value pending' }).waitFor({ state: 'attached' })
  await checkCells('restored labels', { B2: 'pending', C2: -1 })
  await switchTo('table-ops')
  await button('Review macro for Arrange orders').click()
  await page.getByText(/including table rows/).waitFor()
  const savedTable = { A1: 'Amount', B1: 'Posted', A2: 5, B2: 10, A3: 8, B3: 20, A4: 5, B4: 30 }
  await checkCells('saved table', savedTable)
  const tableRequests = requests.length
  await button('Run once').click()
  await button('Clear filter').waitFor()
  const posted = { A1: 'Amount', B1: 'Posted', A2: 5, B2: 11, A3: 5, B3: 31 }
  const filteredSaved = { D1: -1, E1: -2, F1: -3, G1: -4 }
  await checkCells('visible table edits', { ...posted, ...filteredSaved })
  assert.equal(await grid.getByRole('gridcell').filter({ hasText: /[AB]4, value/ }).count(), 0)
  await page.getByRole('textbox', { name: 'Go To cell' }).fill('E1')
  await button('Go To').press('Enter')
  await button('Review filtered formula').click()
  const visibleReview = await macroBar.innerText()
  assert.ok(visibleReview.includes('SUBTOTAL uses SUM over 2 of 3 data rows') &&
    visibleReview.includes('Orders[Posted] (B2:B4)') && visibleReview.includes('No VBA source is sent'))
  await checkCells('review before confirmation', filteredSaved)
  assert.deepEqual(requests.slice(tableRequests), ['HEAD', 'GET'])
  await button('Recalculate once').click()
  const complete = macroBar.getByRole('status').filter({ hasText: 'Run complete.' })
  await complete.waitFor()
  const calculated = { ...filteredSaved, D1: 42, E1: 84 }
  await checkCells('filtered dependency', calculated)
  assert.equal(await menu.count(), 0)
  await targets.fill('F1:G1')
  await button('Review batch').click()
  await button('Recalculate once').click()
  await macroBar.getByRole('status').filter({ hasText: 'division by zero' }).waitFor()
  await checkCells('filtered failure', calculated)
  await targets.fill('E1:F1')
  await button('Review batch').click()
  await button('Recalculate once').click()
  await complete.waitFor()
  await checkCells('filtered batch', { ...calculated, F1: 21 })
  assert.equal(await grid.getByRole('gridcell').filter({ hasText: /[AB]4, value/ }).count(), 0)
  await button('Clear filter').click()
  await menu.waitFor()
  await checkCells('sorted table', { ...posted, ...filteredSaved, A4: 8, B4: 20 })
  await button('Reset to saved values').click()
  await grid.getByRole('gridcell').filter({ hasText: 'A3, value 8' }).waitFor({ state: 'attached' })
  await checkCells('restored table', savedTable)
  assert.deepEqual(requests.slice(tableRequests), Array(4).fill(['HEAD', 'GET']).flat())
  await switchTo('subtotal')
  await button('Review macro for Total orders').click()
  await button('Run once').click()
  await button('Reset to saved values').waitFor()
  await checkCells('visible table subtotal', { ...savedTable, D2: 40 })
  await button('Reset to saved values').click()
  await switchTo('orders')
  await button('Review macro for Check orders').click()
  const savedOrders = { B2: 'open', B3: 'open', C2: 'pending' }
  await checkCells('saved orders', savedOrders)
  const orderRequests = requests.length
  await button('Run once').click()
  await button('Reset to saved values').waitFor()
  await checkCells('order hit and miss', { B2: 'open', B3: 'sent', C2: 'missing' })
  assert.deepEqual(requests.slice(orderRequests), ['HEAD', 'GET'])
  await button('Reset to saved values').click()
  await grid.getByRole('gridcell').filter({ hasText: 'B3, value open' }).waitFor({ state: 'attached' })
  await checkCells('restored orders', savedOrders)
  await switchTo('dashboard')
  await button('Review macro for Filter orders').click()
  await button('Run once').click()
  await button('Clear filter').waitFor()
  await checkCells('orders filtered', { B2: 11, B4: 30, D1: -1 })
  assert.equal(await grid.getByRole('gridcell').filter({ hasText: /B3, value/ }).count(), 0)
  const showSheet = async (name, text) => {
    await page.getByRole('tab', { name, exact: true }).click()
    await grid.getByRole('gridcell').filter({ hasText: text }).waitFor({ state: 'attached' })
  }
  await showSheet('Dashboard', 'A3, value -2')
  const dashboardSaved = { A3: -2, B3: -3, C3: -4, D3: -5, E3: 3 }
  const dashboardRequests = requests.length
  await page.getByRole('textbox', { name: 'Go To cell' }).fill('A3')
  await button('Go To').press('Enter')
  await button('Review filtered formula').click()
  const dashboardReview = await macroBar.innerText()
  assert.ok(dashboardReview.includes("Output 'Dashboard'!A3") &&
    dashboardReview.includes("Orders[Posted] ('Data'!B2:B4)") &&
    dashboardReview.includes("Cross-sheet references: 'Data'!B2, 'Data'!B4") &&
    dashboardReview.includes("Edited inputs: 'Data'!B2") &&
    dashboardReview.includes('2 of 3 data rows on Data') &&
    dashboardReview.includes('No VBA source is sent'), dashboardReview)
  await showSheet('Data', 'B2, value 11')
  assert.equal(await button('Recalculate once').count(), 0)
  await showSheet('Dashboard', 'A3, value -2')
  assert.equal(requests.length, dashboardRequests)
  await targets.fill('A3:D3')
  await button('Review batch').click()
  await button('Recalculate once').click()
  await macroBar.getByRole('status').filter({ hasText: 'division by zero' }).waitFor()
  await checkCells('failed dashboard batch', dashboardSaved)
  await showSheet('Data', 'D1, value -1')
  await showSheet('Dashboard', 'A3, value -2')
  await targets.fill('A3:C3')
  await button('Review batch').click()
  assert.ok((await macroBar.innerText()).includes("'Dashboard'!A3, 'Data'!D1, 'Dashboard'!B3, 'Dashboard'!C3"))
  await button('Recalculate once').click()
  await complete.waitFor()
  await checkCells('dashboard results', { ...dashboardSaved, A3: 41, B3: 82, C3: 44 })
  await showSheet('Data', 'D1, value 41')
  await showSheet('Dashboard', 'B3, value 82')
  await button('Clear filter').click()
  await menu.waitFor()
  await checkCells('dashboard restored', dashboardSaved)
  await showSheet('Data', 'B3, value 999')
  await checkCells('orders restored with procedure edit', { B2: 11, B4: 30, D1: -1 })
  assert.deepEqual(requests.slice(dashboardRequests), ['HEAD', 'GET', 'HEAD', 'GET'])
  await button('Reset to saved values').click()
  await grid.getByRole('gridcell').filter({ hasText: 'B2, value 10' }).waitFor({ state: 'attached' })

  await switchTo('line-totals')
  await button('Review macro for Select lines').click()
  await button('Run once').click()
  await button('Clear filter').waitFor()
  await checkCells('stale line totals', { A2: 2, C2: -11, C4: -13 })
  await showSheet('Dashboard', 'A3, value -21')
  const lineRequests = requests.length
  await targets.fill('A3:C3')
  await button('Review batch').click()
  const lineReview = await macroBar.innerText()
  assert.ok(lineReview.includes("Recalculate visible input formulas in 'Data'!C2, 'Data'!C4") &&
    lineReview.includes("Edited inputs: 'Data'!A2") && lineReview.includes('No VBA source is sent') &&
    !lineReview.includes("'Data'!C3"), lineReview)
  assert.equal(requests.length, lineRequests)
  await button('Recalculate once').click()
  await macroBar.getByRole('status').filter({ hasText: 'division by zero' }).waitFor()
  await checkCells('failed dashboard', { A3: -21, B3: -22, C3: -23 })
  await showSheet('Data', 'C2, value -11')
  await checkCells('failed inputs', { A2: 2, C2: -11, C4: -13 })
  await showSheet('Dashboard', 'A3, value -21')
  await targets.fill('A3:B3')
  await button('Review batch').click()
  await button('Recalculate once').click()
  await complete.waitFor()
  await checkCells('calculated dashboard', { A3: 46, B3: 23, C3: -23 })
  await showSheet('Data', 'C2, value 6')
  await checkCells('calculated inputs', { A2: 2, C2: 6, C4: 40 })
  await button('Clear filter').click()
  await menu.waitFor()
  await checkCells('cleared inputs', { A2: 2, C2: -11, C3: -12, C4: -13 })
  await showSheet('Dashboard', 'A3, value -21')
  await checkCells('cleared dashboard', { A3: -21, B3: -22, C3: -23 })
  assert.deepEqual(requests.slice(lineRequests), ['HEAD', 'GET', 'HEAD', 'GET'])
  await button('Reset to saved values').click()
  await showSheet('Data', 'A2, value 1')

  await switchTo('calculated-orders')
  await button('Review macro for Unpaid orders').click()
  await button('Run once').click()
  await button('Clear filter').waitFor()
  const staleOrders = { B2: 12.5, D2: -11, D4: -13, D5: -14 }
  const savedRevenue = { A1: -21, B1: -22, C1: -23, D1: -24 }
  await checkCells('edited price, stale products', staleOrders)
  await showSheet('Dashboard', 'A1, value -21')
  const productRequests = requests.length
  await targets.fill('A1:D1')
  await button('Review batch').click()
  const productReview = await macroBar.innerText()
  assert.ok(productReview.includes('Orders[Total] = [@Price] * [@Quantity]') &&
    productReview.includes("Edited inputs: 'Data'!B2") && productReview.includes('3 of 4 data rows on Data') &&
    productReview.includes('No VBA source is sent') && !productReview.includes("'Data'!D3"), productReview)
  assert.equal(requests.length, productRequests)
  await button('Recalculate once').click()
  await macroBar.getByRole('status').filter({ hasText: 'division by zero' }).waitFor()
  await checkCells('failed revenue batch', savedRevenue)
  await showSheet('Data', 'D2, value -11')
  await checkCells('unpublished products', staleOrders)
  await showSheet('Dashboard', 'A1, value -21')
  await targets.fill('A1:C1')
  await button('Review batch').click()
  const beforeProducts = calculatedPath ? (await observedView()).seq : 0
  await button('Recalculate once').click()
  await complete.waitFor()
  await checkCells('unpaid revenue', { A1: 19, B1: 3, C1: 38, D1: -24 })
  let productEvidence
  if (calculatedPath) {
    const { sheets, changed } = await typedSheets('calculated-orders', beforeProducts)
    const { hidden } = await observedView()
    assert.deepEqual(hidden, [3])
    const visible = [2,3,4,5].filter(row => !hidden.includes(row))
    const [data, dashboard] = sheets.map(s => s.values)
    assert.deepEqual(changed.map(c => c.sheet + '!' + c.address).sort(),
      ['Dashboard!A1','Dashboard!B1','Dashboard!C1','Data!B2','Data!D2','Data!D4','Data!D5'])
    assert.equal(data.D3, -12)
    productEvidence = { visible, products: visible.map(row => data['D' + row]), results: [dashboard.A1, dashboard.B1, dashboard.C1] }
  }
  await showSheet('Data', 'D2, value 25')
  await checkCells('visible products', { B2: 12.5, D2: 25, D4: -6, D5: 0 })
  await button('Clear filter').click()
  await menu.waitFor()
  await checkCells('restored order totals', { ...staleOrders, D3: -12 })
  await showSheet('Dashboard', 'A1, value -21')
  await checkCells('restored revenue', savedRevenue)
  assert.deepEqual(requests.slice(productRequests), ['HEAD', 'GET', 'HEAD', 'GET'])
  await button('Reset to saved values').click()
  await showSheet('Data', 'B2, value 10')

  await switchTo('multi-orders')
  await button('Review macro for Unpaid orders').click()
  await button('Run once').click()
  await button('Clear filter').waitFor()
  await checkCells('before combined total', staleOrders)
  await showSheet('Dashboard', 'A1, value -21')
  const multiRequests = requests.length
  await targets.fill('A1:G1')
  await button('Review batch').click()
  const multiReview = await macroBar.innerText()
  assert.ok(multiReview.includes("Orders[Shipping] ('Data'!E2:E5)") &&
    multiReview.includes("SUBTOTAL ranges in order: 'Data'!E2:E5, 'Data'!E2:E5") &&
    multiReview.includes("SUBTOTAL ranges in order: 'Data'!D2:E5, 'Data'!E2:E5") &&
    multiReview.includes('including overlaps') && multiReview.includes('No VBA source is sent'), multiReview)
  assert.equal(requests.length, multiRequests)
  await button('Recalculate once').click()
  await macroBar.getByRole('status').filter({ hasText: 'division by zero' }).waitFor()
  await checkCells('failed combined total', { A1: -21, F1: -21, G1: -24 })
  await showSheet('Data', 'D2, value -11')
  await checkCells('failed combined products', staleOrders)
  await showSheet('Dashboard', 'A1, value -21')
  let beforeMulti
  for (const batch of ['A1:F4', 'A5:F8', 'A9:F12']) {
    await targets.fill(batch)
    await button('Review batch').click()
    if (multiPath) beforeMulti = (await observedView()).seq
    await button('Recalculate once').click()
    await complete.waitFor()
  }
  await checkCells('repeated shipping', { A6: 23.5, B6: 23.5, C6: 20, D6: 28, E6: 23.5, F6: 9 })
  let multiEvidence
  if (multiPath) {
    const { sheets, changed } = await typedSheets('multi-orders', beforeMulti)
    const { hidden } = await observedView()
    assert.deepEqual(hidden, [3])
    const [data, dashboard] = sheets.map(s => s.values)
    const visible = [2,3,4,5].filter(row => !hidden.includes(row))
    assert.equal(data.D3, -12)
    assert.equal(changed.length, 76)
    const results = [...'ABCDEF'].flatMap(col => Array.from({length:12}, (_, i) => dashboard[col + (i+1)]))
    multiEvidence = { visible, products: visible.map(row => data['D' + row]), results }
  }
  assert.deepEqual(requests.slice(multiRequests), Array(4).fill(['HEAD','GET']).flat())
  await button('Clear filter').click()
  await menu.waitFor()
  await checkCells('combined totals cleared', { A1: -21, F6: -21 })
  await showSheet('Data', 'B2, value 12.5')
  await checkCells('combined inputs cleared', { ...staleOrders, D3: -12 })
  await button('Reset to saved values').click()
  await checkCells('combined price reset', { B2: 10 })

  await switchTo('invoice-orders')
  await button('Review macro for Invoice').click()
  await button('Run once').click()
  await button('Clear filter').waitFor()
  const staleInvoice = { B2: 12.5, F2: -10, G2: -20, H2: -30, H6: -34 }
  await checkCells('stale invoice', staleInvoice)
  await showSheet('Dashboard', 'A1, value -41')
  const invoiceRequests = requests.length
  await targets.fill('A1:G1')
  await button('Review batch').click()
  const invoiceReview = await macroBar.innerText()
  assert.ok(invoiceReview.includes('Orders[Gross] = [@Price] * [@Quantity]') &&
    invoiceReview.includes('Orders[Net] = ROUND([@Gross] * (1 - [@Discount]), 2)') &&
    invoiceReview.includes('Orders[Tax] = ROUND([@Net] * [@TaxRate], 2)') &&
    invoiceReview.includes("Edited inputs: 'Data'!B2") && invoiceReview.includes('4 of 5 data rows on Data') &&
    invoiceReview.includes('No VBA source is sent') && !invoiceReview.includes("'Data'!H3"), invoiceReview)
  assert.equal(requests.length, invoiceRequests)
  await button('Recalculate once').click()
  await macroBar.getByRole('status').filter({ hasText: 'division by zero' }).waitFor()
  const staleDashboard = { A1: -41, B1: -42, C1: -43, D1: -44, E1: -45, F1: -46, G1: -47 }
  await checkCells('failed invoice dashboard', staleDashboard)
  await showSheet('Data', 'F2, value -10')
  await checkCells('failed invoice lines', staleInvoice)
  await showSheet('Dashboard', 'A1, value -41')
  await targets.fill('A1:F1')
  await button('Review batch').click()
  const beforeInvoice = invoicePath ? (await observedView()).seq : 0
  await button('Recalculate once').click()
  await complete.waitFor()
  await checkCells('filtered invoice dashboard', { A1: 26.25, B1: 21.88, C1: 2.45, D1: 24.33, E1: 24.33, F1: 4, G1: -47 })
  let invoiceEvidence
  if (invoicePath) {
    const { sheets, changed } = await typedSheets('invoice-orders', beforeInvoice)
    const { hidden } = await observedView()
    assert.deepEqual(hidden, [3])
    const visible = [2,3,4,5,6].filter(row => !hidden.includes(row))
    const lines = visible.flatMap(row => [...'FGH'].map(col => col + row))
    const outputs = [...'ABCDEF'].map(col => col + '1')
    const [data, dashboard] = sheets.map(sheet => sheet.values)
    assert.deepEqual([data.F3, data.G3, data.H3], [-11,-21,-31])
    assert.deepEqual(changed.map(c => c.sheet + '!' + c.address).sort(),
      ['Data!B2', ...lines.map(ref => 'Data!' + ref), ...outputs.map(ref => 'Dashboard!' + ref)].sort())
    invoiceEvidence = { visible, lines: lines.map(ref => data[ref]), results: outputs.map(ref => dashboard[ref]) }
  }
  await showSheet('Data', 'F2, value 37.5')
  await checkCells('visible invoice lines', { G2: 31.88, H2: 3.19, G4: -10.63, H4: -1.06, H5: 0, G6: 0.63, H6: 0.32 })
  await button('Clear filter').click()
  await menu.waitFor()
  await checkCells('invoice filter cleared', { ...staleInvoice, F3: -11, G3: -21, H3: -31 })
  await showSheet('Dashboard', 'A1, value -41')
  await checkCells('invoice dashboard restored', staleDashboard)
  assert.deepEqual(requests.slice(invoiceRequests), ['HEAD', 'GET', 'HEAD', 'GET'])
  await button('Reset to saved values').click()
  await showSheet('Data', 'B2, value 10')

  const scales = JSON.parse(readFileSync('validation/vba-native/2026-12-30/scale-excel.json', 'utf8'))
  const large = JSON.parse(readFileSync('validation/vba-native/2026-12-30/large-excel.json', 'utf8'))
  // Also filter an all-Unpaid copy. Prices, quantities and rates are the
  // same as in the all-rows control. Keep this out of native evidence.
  const allVisible = large.find(record => !record.filtered && record.scale[0] === 1000)
  scales.push(...large.filter(record => record.filtered),
    { ...allVisible, scale: [1000,1000], filtered: true }, { scale: [1001,250] })
  scales.push(...large.filter(record => !record.filtered), {scale:[1001,250], filtered:false})
  const scaleEvidence = [], allRowsEvidence = []
  for (const { scale, results, visible, lines, filtered = true } of scales) {
    const [size] = scale, count = filtered ? scale[1] : size
    const id = filtered ? 'invoice-' + scale.join('-') : 'invoice-all-' + size
    const action = button(filtered ? 'Review batch' : 'Review all rows')
    await switchTo(id)
    await button('Review macro for Invoice').click()
    await button('Run once').click()
    if (filtered && size > 1000) {
      // The over-limit filter must discard the earlier price edit too.
      await macroBar.getByRole('status').filter({ hasText: 'MacroLimitError (range elements, module 1,' }).waitFor()
      assert.equal(await button('Clear filter').count(), 0)
      assert.equal(await button('Reset to saved values').count(), 0)
      await checkCells(id, { ...staleInvoice, B2: 10 })
      console.log('Verified filter limit', id)
      continue
    }
    if (filtered) await button('Clear filter').waitFor()
    else {
      await complete.waitFor()
      assert.equal(await button('Clear filter').count(), 0)
      await checkCells(id, staleInvoice)
    }
    await showSheet('Dashboard', 'A1, value -41')
    const first = requests.length
    if (count > 1000) {
      await targets.fill('A1:F1')
      await action.click()
      await macroBar.getByRole('status').filter({ hasText: 'MacroLimitError (table cells)' }).waitFor()
      assert.equal(await button('Recalculate once').count(), 0)
      await checkCells(id, staleDashboard)
      assert.equal(requests.length, first)
      assert.deepEqual((await observedView()).changed, [{sheet:'Data', address:'B2'}])
      console.log('Verified review limit', id)
      continue
    }
    if (!filtered || size === 100 || size === 500 || size === 1000) {
      // No earlier cell can publish, even when the final output fails.
      await targets.fill('A1:G1')
      await action.click()
      assert.equal(requests.length, first)
      await button('Recalculate once').click()
      await macroBar.getByRole('status').filter({ hasText: 'division by zero' }).waitFor()
      await checkCells(id, staleDashboard)
      await showSheet('Data', 'F2, value -10')
      await checkCells(id, staleInvoice)
      await showSheet('Dashboard', 'A1, value -41')
      await targets.fill('A1:F1')
      await action.click()
      holdPreflight = true
      const pending = once(server, 'preflight', { signal: AbortSignal.timeout(6000) })
      await button('Recalculate once').click()
      const [response] = await pending
      const closed = once(response, 'close', { signal: AbortSignal.timeout(3000) })
      await button('Cancel').click()
      await closed
      holdPreflight = false
      assert.deepEqual(requests.slice(first), ['HEAD','GET','HEAD'])
      await checkCells(id, staleDashboard)
      assert.deepEqual((await observedView()).changed, [{sheet:'Data', address:'B2'}])
    }
    const prior = requests.length
    await targets.fill('A1:F1')
    await action.click()
    assert.equal(requests.length, prior)
    const review = await macroBar.innerText()
    const scope = filtered ? count + ' of ' + size + ' data rows on Data'
      : 'all ' + size + ' data rows of Orders on Data. No filter is applied.'
    assert.ok(review.includes(scope) && review.includes("Edited inputs: 'Data'!B2") &&
      review.includes(3 * count + ' visible calculated cells') && review.includes('No VBA source is sent'), review)
    assert.ok(review.includes('6144 additional references'), review)
    if (size === 1000) assert.ok(review.includes((2 * count).toLocaleString('en-US') + " visible cells out of 2,000 in 'Data'!G2:H1001"), review)
    const before = (await observedView()).seq
    const start = performance.now()
    await button('Recalculate once').click()
    await complete.waitFor()
    const elapsedMs = Math.round(performance.now() - start)
    assert.deepEqual(requests.slice(prior), ['HEAD', 'GET'])
    const outputs = [...'ABCDEF'].map(c => c + '1')
    await checkCells(id, Object.fromEntries(outputs.map((ref, i) => [ref, results[i]])))
    const { sheets, changed } = await typedSheets(id, before)
    const { hidden } = await observedView()
    const [data, report] = sheets.map(s => s.values)
    const cells = []
    const values = []
    const observed = []
    for (let row = 2; row <= size + 1; row++) {
      const refs = [...'FGH'].map(c => c + row)
      const amounts = refs.map(ref => data[ref])
      if (hidden.includes(row)) {
        assert.deepEqual(amounts, [-10,-20,-30].map(v => v - (row - 2)))
      } else {
        observed.push(row)
        cells.push(...refs)
        values.push(...amounts)
        assert.deepEqual(amounts, lines.slice(3 * (row - 2), 3 * (row - 1)))
      }
    }
    assert.deepEqual(observed, visible)
    assert.deepEqual(changed.map(c => c.sheet + '!' + c.address).sort(),
      ['Data!B2', ...cells.map(ref => 'Data!' + ref), ...outputs.map(ref => 'Dashboard!' + ref)].sort())
    const actual = outputs.map(ref => report[ref])
    assert.deepEqual(actual, results)
    const evidence = {scale, visible: observed, lines: values, results: actual, elapsedMs}
    if (!filtered) {
      assert.deepEqual(hidden, [])
      allRowsEvidence.push({ ...evidence, filtered: false })
      assert.equal(await button('Clear filter').count(), 0)
      await button('Reset to saved values').click()
      await checkCells(id, staleDashboard)
      await showSheet('Data', 'B2, value 10')
      await checkCells(id, { ...staleInvoice, B2: 10 })
      assert.deepEqual((await observedView()).changed, [])
      console.log('Verified', id, elapsedMs, 'ms')
      continue
    }
    if (size !== 1000 || count !== 1000) scaleEvidence.push(evidence)
    await button('Clear filter').click()
    await menu.waitFor()
    await checkCells(id, staleDashboard)
    await showSheet('Data', 'F2, value -10')
    await checkCells(id, staleInvoice)
    assert.deepEqual((await observedView()).changed, [{sheet:'Data', address:'B2'}])
    await button('Reset to saved values').click()
    await checkCells(id, { B2: 10 })
    console.log('Verified', id, elapsedMs, 'ms')
  }

  await switchTo('order-counts')
  await button('Review macro for Count orders').click()
  await button('Run once').click()
  await button('Clear filter').waitFor()
  await showSheet('Dashboard', 'A1, value 3')
  const countRequests = requests.length
  await targets.fill('B1:C1')
  await button('Review batch').click()
  const countReview = await macroBar.innerText()
  assert.ok(countReview.includes('SUBTOTAL uses COUNTA, COUNT over 4 of 5 data rows') &&
    countReview.includes('COUNTA also counts saved text and Booleans') &&
    !countReview.includes('SKU-7') && !countReview.includes("'Data'!B3"), countReview)
  await checkCells('before count confirmation', { A1: 3, B1: -2, C1: -3 })
  assert.equal(requests.length, countRequests)
  await button('Recalculate once').click()
  await complete.waitFor()
  await checkCells('visible nonblank and numeric counts', { A1: 3, B1: 3, C1: 1 })
  await button('Clear filter').click()
  await menu.waitFor()
  await checkCells('count after clearing', { A1: 3, B1: -2, C1: -3 })
  await button('Reset to saved values').click()
  await grid.getByRole('gridcell').filter({ hasText: 'A1, value -1' }).waitFor({ state: 'attached' })

  await switchTo('criteria')
  await button('Review macro for Filter unpaid orders').click()
  await checkCells('unfiltered amounts', { A2: 99, A3: 100, A4: 150, A5: 499, A6: 500 })
  await button('Run once').click()
  await page.getByText(/3 rows hidden/).waitFor()
  await checkCells('unpaid amounts in range', { A3: 100, A5: 499 })
  assert.equal(await grid.getByRole('gridcell').filter({ hasText: /A[246], value/ }).count(), 0)
  await button('Clear filter').click()
  await grid.getByRole('gridcell').filter({ hasText: 'A6, value 500' }).waitFor({ state: 'attached' })
  await checkCells('restored amounts', { A2: 99, B4: 'Yes', A6: 500 })
  await switchTo('arrange')
  await button('Review macro for Sort rows').click()
  await button('Run once').click()
  await button('Reset to saved values').waitFor()
  await checkCells('sorted', { A1: 'Amount', A2: 7, B2: 'B', C2: 'East', A3: 4, B3: 'A', C3: 'East', A4: 9, B4: 'C', C4: 'West' })
  await menu.selectOption({ label: 'Book.ByCode' })
  await button('Run once').click()
  await grid.getByRole('gridcell').filter({ hasText: 'A2, value 4' }).waitFor({ state: 'attached' })
  await checkCells('second sort by saved text', { A2: 4, B2: 'A', A3: 7, B3: 'B', A4: 9, B4: 'C' })
  await button('Reset to saved values').click()
  await grid.getByRole('gridcell').filter({ hasText: 'A2, value 9' }).waitFor({ state: 'attached' })
  await menu.selectOption({ label: 'Book.OnlySeven' })
  await button('Run once').click()
  await page.getByText(/2 rows hidden/).waitFor()
  await grid.getByRole('gridcell').filter({ hasText: 'A4, value 7' }).waitFor({ state: 'attached' })
  assert.equal(await menu.count(), 0)
  assert.equal(await button('Print').count(), 0)
  assert.equal(await button('Review macro for Sort rows').count(), 0)
  assert.equal(await grid.getByRole('gridcell').filter({ hasText: /A[23], value/ }).count(), 0)
  await button('Reset to saved values').click()
  await cell(2).waitFor({ state: 'attached' })
  await checkCells('unfiltered', { A2: 9, A3: 4, A4: 7 })
  await menu.selectOption({ label: 'Book.AdjustVisible' })
  await button('Run once').click()
  await button('Clear filter').waitFor()
  await grid.getByRole('gridcell').filter({ hasText: 'A4, value 8' }).waitFor({ state: 'attached' })
  assert.equal(await grid.getByRole('gridcell').filter({ hasText: /A[23], value/ }).count(), 0)
  const beforeClear = requests.length
  await button('Clear filter').click()
  await menu.waitFor()
  await cell(2).waitFor({ state: 'attached' })
  await checkCells('filter cleared', { A2: 9, A3: 4, A4: 8 })
  assert.equal(requests.length, beforeClear)
  assert.equal(await button('Print').count(), 0)
  await button('Reset to saved values').click()
  await grid.getByRole('gridcell').filter({ hasText: 'A4, value 7' }).waitFor({ state: 'attached' })
  await checkCells('edits reset', { A2: 9, A3: 4, A4: 7 })
  for (const { id, inputSha256, entry, target, input, expected, lines, chain } of workflows) {
    await switchTo(id)
    await button('Choose a macro').waitFor()
    await cell(2).waitFor({ state: 'attached' })
    await checkCells(id, input)
    let count = requests.length
    if (target.button) {
      await button('Review macro for ' + target.button).click()
    } else {
      await page.getByRole('textbox', { name: 'Go To cell' }).fill(target.cell)
      await button('Go To').press('Enter')
      await grid.locator('[role="gridcell"][aria-selected="true"]').filter({ hasText: target.cell + ',' }).waitFor({ state: 'attached' })
      await button('Choose a macro').click()
      if (chain) {
        await button('Review formula chain').click()
        const review = await page.getByLabel('Manual Excel macros').innerText()
        assert.ok(review.includes('Output ' + (lines ? "'Data'!" : '') + target.cell))
        if (lines) {
          assert.ok(review.includes("'Order Lines'!A2, 'Order Lines'!A3, 'Data'!C2, 'Data'!D2"))
          assert.ok(review.includes("Read-only inputs: 'Order Lines'!A2:A3"))
          assert.ok(review.includes("Cross-sheet references: 'Data'!A2:A3, 'Order Lines'!B2:B3"))
        } else if (id.startsWith('F25-')) {
          assert.ok(review.includes('Range calculations use AVERAGE, MIN, MAX, COUNT.'))
          assert.ok(review.includes('Numeric zero counts.'))
          assert.ok(review.includes('Read-only inputs: A2:A5'))
          assert.ok(review.includes('B2, C2, D2, E2, F2'))
        } else if (id.startsWith('F24-')) {
          assert.ok(review.includes('ROUND in C2 rounds to the nearest value, with ties away from zero.'))
          assert.ok(review.includes('ROUNDUP in D2 rounds away from zero.'))
          assert.ok(review.includes('ROUNDDOWN in E2 rounds toward zero.'))
          assert.ok(review.includes('C2, D2, E2, F2'))
        } else if (id.startsWith('F23-')) {
          assert.ok(review.includes('SUMPRODUCT in C2 multiplies corresponding values'))
          assert.ok(review.includes('Division by zero cancels the calculation'))
          assert.ok(review.includes('Read-only inputs: A2:A5, B2:B5'))
          assert.ok(review.includes('C2, D2, E2'))
        } else if (id.startsWith('F22-')) {
          assert.ok(review.includes('MATCH uses the first exact match. A missing key cancels'))
          assert.ok(review.includes('INDEX selects one numeric cell by position'))
          assert.ok(review.includes('XLOOKUP in F2 uses the first exact match. A missing key returns 0.'))
          assert.ok(review.includes('Text keys: D2'))
          assert.ok(review.includes('Read-only inputs: B2:B5, C2:C5, C2:C4, A2:A4'))
          assert.ok(review.includes('E2, F2, G2'))
        } else if (id.startsWith('F20-') || id.startsWith('F21-')) {
          if (id.startsWith('F21-')) {
            assert.ok(review.includes('AVERAGEIF, AVERAGEIFS, MINIFS, MAXIFS'))
            assert.ok(review.includes('An average with no matches cancels the calculation'))
            assert.ok(!review.includes('No matches return zero'))
          } else {
            assert.ok(review.includes('SUMIF, COUNTIF, SUMIFS, COUNTIFS'))
            assert.ok(review.includes('No matches return zero'))
          }
          assert.ok(review.includes('Criteria like "007" compare as numbers'))
          assert.ok(review.includes('Text inputs: D2'))
          assert.ok(review.includes('Read-only inputs: A2:A5, B2:B5, C2:C5'))
          assert.ok(review.includes('E2, F2, G2, H2, I2'))
        } else if (id.startsWith('F18-') || id.startsWith('F19-')) {
          assert.equal(review.includes('Text keys: C2'), id.startsWith('F19-'))
          assert.equal(review.includes('ignore ASCII case'), id.startsWith('F19-'))
          assert.ok(review.includes('MATCH and VLOOKUP'))
          assert.ok(review.includes('Read-only inputs: A2:A5, A2:B5'))
          assert.ok(review.includes('D2, E2, F2'))
        } else if (id.startsWith('F15-') || id.startsWith('F17-')) {
          if (id.startsWith('F17-')) assert.ok(review.includes('Orders[Amount] (A2:A4)'))
          assert.match(review, /Read-only inputs: A2:A4/)
          assert.match(review, /1,024 cells per range/)
          assert.match(review, /Updates these formula cells together in this view: C2\./)
        } else if (prospective) {
          assert.ok(review.includes('Updates these formula cells together in this view: D2.'))
          assert.ok(review.includes('Read-only inputs: ' + (id.startsWith('F52-') ? 'A2:C2' : 'A2:B2')))
        } else if (expanded && /^F(?:2[6-9]|[34][0-9]|50)-/.test(id)) {
          assert.ok(review.includes('Updates these formula cells together in this view: D2.'))
          if (/^F(?:4[6-9]|50)-/.test(id)) assert.match(review, /Read-only inputs: A2:[BC]2/)
        } else assert.match(review, id.startsWith('F13-') ? /C2, D2, E2/ : /B2, C2, D2/)
        assert.match(review, /100,000 steps/)
      } else await menu.selectOption({ label: 'Book.' + entry })
    }
    const confirm = button(target.button ? 'Run once' : chain ? 'Calculate chain once' : 'Calculate this cell once')
    await confirm.waitFor()
    assert.ok((await page.getByLabel('Manual Excel macros').innerText()).includes('Book.' + entry))
    assert.equal(requests.length, count)
    if (id === 'B1-code-a' || id === 'F1-9' || id === 'B4-bulk-tie-down' || id === 'F4-tie-even-down' ||
        id === 'B5-plain' || id === 'F5-zero' || id === 'B6-partial' || id === 'F6-ordinary' ||
        id === 'B7-ordinary' || id === 'F7-10' || id === 'B8-cents' || id === 'F8-seven' ||
        id === 'B9-cents' || id === 'F9-four' || id === 'B10-leap-jan31' || id === 'F10-leap-span' ||
        id === 'B11-system-1904' || id === 'F11-system-1904' || id === 'B12-cents' || id === 'F12-boundary' || id === 'B13-ordinary' || id === 'F13-ordinary' ||
        id === 'B14-ordinary' || id === 'B15-ordinary' || id === 'F14-ordinary' || id === 'F15-ordinary' || id === 'F16-ordinary' ||
        id === 'B16-ordinary' || id === 'F17-ordinary' || id === 'B17-ordinary' || id === 'F18-ordinary' ||
        id === 'B18-ordinary' || id === 'F19-ordinary' || id === 'B19-ordinary' || id === 'F20-ordinary' ||
        id === 'B20-ordinary' || id === 'F21-ordinary' || id === 'B21-ordinary' || id === 'F22-no-discount' ||
        id === 'B22-ordinary' || id === 'F23-ordinary' || id === 'B23-ordinary' || id === 'F24-ordinary' ||
        id === 'B24-ordinary' || id === 'F25-ordinary') {
      holdPreflight = true
      const pending = once(server, 'preflight', { signal: AbortSignal.timeout(6000) })
      await confirm.click()
      const [response] = await pending
      const closed = once(response, 'close', { signal: AbortSignal.timeout(3000) })
      await button('Cancel').click()
      await closed
      holdPreflight = false
      assert.deepEqual(requests.slice(count), ['HEAD'])
      await checkCells(id, input)
      assert.equal(await confirm.count(), 0)
      if (target.button) await button('Review macro for ' + target.button).click()
      else if (chain) await button('Review formula chain').click()
      else await menu.selectOption({ label: 'Book.' + entry })
      count++
    }
    const viewsBefore = observationsPath ? (await observedView())?.seq ?? 0 : 0
    await confirm.click()
    try {
      await button('Reset to saved values').waitFor()
    } catch (error) {
      const status = await page.getByLabel('Manual Excel macros').getByRole('status').textContent()
      throw new Error(id + ' failed to apply: ' + status, { cause: error })
    }
    assert.deepEqual(requests.slice(count), ['HEAD', 'GET'])
    const observation = { id, inputSha256, data: await checkCells(id, expected) }
    if (observationsPath) Object.assign(observation, await typedSheets(id, viewsBefore))
    if (id === 'B8-ordinary') {
      await page.getByRole('textbox', { name: 'Go To cell' }).fill('D2')
      await button('Go To').press('Enter')
      await button('Review dependent formula').click()
      const review = await page.getByLabel('Manual Excel macros').innerText()
      assert.ok(review.includes('Output D2') && review.includes('edited inputs C2. No VBA source is sent.'))
      await checkCells(id, { D2: -99 })
      assert.deepEqual(requests.slice(count), ['HEAD', 'GET'])
      await button('Recalculate once').click()
      await page.getByRole('status').filter({ hasText: 'Run complete.' }).waitFor()
      await checkCells(id, { C2: 254, D2: 508 })
      assert.deepEqual(requests.slice(count), ['HEAD', 'GET', 'HEAD', 'GET'])
    }
    if (id === 'F17-ordinary') {
      // Recalculating C2, beside the table, must leave it available.
      await button('Review formula chain').click()
      const again = button('Calculate chain once')
      await again.waitFor()
      assert.deepEqual(requests.slice(count), ['HEAD', 'GET'])
      await again.click()
      await page.getByRole('status').filter({ hasText: 'Run complete.' }).waitFor()
      assert.deepEqual(requests.slice(count), ['HEAD', 'GET', 'HEAD', 'GET'])
      await checkCells(id, expected)
    }
    if (lines) {
      await page.getByRole('tab', { name: lines.name, exact: true }).click()
      await grid.getByRole('gridcell').filter({ hasText: 'B2, value 2' }).waitFor({ state: 'attached' })
      observation.lines = await checkCells(id, lines.expected)
    }
    await button('Reset to saved values').click()
    if (lines) {
      await grid.getByRole('gridcell').filter({ hasText: 'A2, value -2' }).waitFor({ state: 'attached' })
      await checkCells(id, lines.input)
      await page.getByRole('tab', { name: 'Data', exact: true }).click()
      await grid.getByRole('gridcell').filter({ hasText: 'C2, value -1' }).waitFor({ state: 'attached' })
    }
    await checkCells(id, input)
    observations.push(observation)
    console.log('Verified', id)
  }
  await button('Compare bytes').click()
  assert.equal(await page.locator('body').getAttribute('data-unchanged'), 'true')
  assert.equal(observations.length, workflows.length)
  if (allRowsPath) writeFileSync(allRowsPath, JSON.stringify({
    browser: browser.version(), workerSha256: createHash('sha256').update(worker).digest('hex'), cases: allRowsEvidence,
  }) + '\n', { flag: 'wx' })
  if (scalePath) writeFileSync(scalePath, JSON.stringify({
    browser: browser.version(), workerSha256: createHash('sha256').update(worker).digest('hex'), cases: scaleEvidence,
  }) + '\n', { flag: 'wx' })
  if (invoicePath) writeFileSync(invoicePath, JSON.stringify({
    browser: browser.version(), workerSha256: createHash('sha256').update(worker).digest('hex'), ...invoiceEvidence,
  }, null, 2) + '\n', { flag: 'wx' })
  if (multiPath) writeFileSync(multiPath, JSON.stringify({
    browser: browser.version(), workerSha256: createHash('sha256').update(worker).digest('hex'), ...multiEvidence,
  }, null, 2) + '\n', { flag: 'wx' })
  if (calculatedPath) writeFileSync(calculatedPath, JSON.stringify({
    browser: browser.version(), workerSha256: createHash('sha256').update(worker).digest('hex'), ...productEvidence,
  }, null, 2) + '\n', { flag: 'wx' })
  if (observationsPath) writeFileSync(observationsPath, JSON.stringify({
    schema: 1, browser: browser.version(), workerSha256: createHash('sha256').update(worker).digest('hex'), cases: observations,
  }) + '\n', { flag: 'wx' })
  console.log('Passed button, UDF, shape, Sub, reset, preflight cancellation, source change, opt-out, copy restrictions, signed, locked, automatic and original bytes')
} catch (error) {
  console.error('macro status', await page?.getByLabel('Manual Excel macros').getByRole('status').allTextContents())
  console.error('selection', await page?.locator('[role="gridcell"][aria-selected="true"]').allTextContents())
  console.error((await page?.locator('body').innerText())?.slice(0, 700), requests)
  throw error
} finally {
  await browser?.close()
  server.closeAllConnections()
  server.close()
}
