// Synthetic workbook. Only the dedicated worker receives a confirmed run.
import assert from 'node:assert/strict'
import { createServer } from 'node:http'
import { readFileSync } from 'node:fs'
import { once } from 'node:events'
import { chromium } from '@playwright/test'
import { build } from 'vite'
import './build-macro-worker.mjs'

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
    return res.end('<!doctype html><meta charset="utf-8"><div id="demo"></div><script type="module" src="/app.js"></script>')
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
  assert.match(await page.locator('pre').textContent(), /Function Tax/)
  await button('Macros').click()
  await button('Review macro for Submit').click()
  await button('Run once').waitFor()
  assert.deepEqual(requests, [])
  await button('Run once').click()
  await button('Reset to saved values').waitFor()
  await verify(7,10)
  await button('Reset to saved values').click()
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
  await button('Compare bytes').click()
  assert.equal(await page.locator('body').getAttribute('data-unchanged'), 'true')
  console.log('Passed button, UDF, shape, Sub, reset, preflight cancellation, source change, opt-out, copy restrictions, signed, locked, automatic and original bytes')
} catch (error) {
  console.error((await page?.locator('body').innerText())?.slice(0, 700), requests)
  throw error
} finally {
  await browser?.close()
  server.closeAllConnections()
  server.close()
}
