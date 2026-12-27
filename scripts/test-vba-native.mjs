// Emit observations only. Comparison runs outside the browser and never sends
// native results or user files to the sandbox.
import assert from 'node:assert/strict'
import { createHash } from 'node:crypto'
import { createServer } from 'node:http'
import { readFileSync } from 'node:fs'
import { once } from 'node:events'
import { chromium } from '@playwright/test'
import { build } from 'vite'
import './build-macro-worker.mjs'

const worker = readFileSync('dist/officeview-vba.js')
const [bundle] = await build({
  configFile: false, publicDir: false, logLevel: 'error', define: { 'process.env.NODE_ENV': '"production"' },
  build: { write: false, lib: { entry: 'tests/helpers/vba-native-host.ts', formats: ['es'], fileName: () => 'app.js' } },
})
const files = new Map(bundle.output.filter(o => o.type === 'chunk').map(o => ['/' + o.fileName, o.code]))
const server = createServer((req, res) => {
  if (req.url === '/') {
    res.setHeader('Content-Type', 'text/html')
    return res.end('<!doctype html><output data-native></output><script type="module" src="/app.js"></script>')
  }
  res.setHeader('Content-Type', 'text/javascript')
  if (req.url === '/officeview-vba.js') {
    res.setHeader('Cache-Control', 'no-store')
    res.setHeader('Content-Security-Policy', "default-src 'none'; connect-src 'none'; script-src 'none'; worker-src 'none'")
    return res.end(worker)
  }
  if (files.has(req.url)) return res.end(files.get(req.url))
  res.writeHead(404).end()
})
server.listen(0, '127.0.0.1')
await once(server, 'listening')
let browser
try {
  const origin = 'http://127.0.0.1:' + server.address().port
  browser = await chromium.launch({ channel: process.env.OV_CHROME_CHANNEL || undefined })
  const page = await browser.newPage()
  page.setDefaultTimeout(10000)
  page.on('pageerror', err => console.error(err.message))
  await page.route('**/*', route => new URL(route.request().url()).origin === origin ? route.continue() : route.abort())
  await page.goto(origin)
  await page.waitForFunction(() => document.body.dataset.ready || document.body.dataset.failure)
  assert.equal(await page.locator('body').getAttribute('data-failure'), null)
  const values = []
  for (const button of await page.getByRole('button').all()) {
    const id = await button.textContent()
    await page.locator('output').evaluate(el => { el.textContent = '' })
    await button.click()
    await page.waitForFunction(() => !!document.querySelector('output').textContent)
    const observation = JSON.parse(await page.locator('output').textContent())
    assert.equal(observation.id, id)
    assert.ok(Number.isFinite(observation.value), id + ' ' + observation.error)
    values.push([id, observation.value])
  }
  const sha = bytes => createHash('sha256').update(bytes).digest('hex')
  const probes = sha(Buffer.concat(['scripts/vba-native-probes.ts', 'scripts/vba-native-cases.json', 'tests/helpers/vba-native-host.ts']
    .map(file => readFileSync(file))))
  console.log('V1 ' + JSON.stringify({ chromium: browser.version(), worker: sha(worker), probes, values }))
} finally {
  await browser?.close()
  server.closeAllConnections()
  server.close()
}
