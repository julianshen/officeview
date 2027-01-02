/**
 * Find with an on-screen keyboard: a match at the end of the document, or on a short single page, comes up above the
 * keys. No browser here has an on-screen keyboard, so the keyboard is a stand-in `visualViewport` that leaves the top
 * 420 px of an 844 px phone screen; it is not device evidence.
 */
import { expect, test, type Page } from '@playwright/test'
import { buildDocx } from '../../src/testdata/ooxml-builders'

test.use({ viewport: { width: 390, height: 844 }, hasTouch: true })
const KEYS_TOP = 420

const fixtures = new Map<string, Promise<Uint8Array>>()
function fixture(name: string): Promise<Uint8Array> {
  if (!fixtures.has(name)) {
    const lines = name === 'Long.docx' ? 140 : 44
    fixtures.set(name, buildDocx(Array.from({ length: lines }, (_, i) => ({ runs: [{ text: i === lines - 1 ? 'The zebra is on the last line.' : `Line ${i + 1} of the keyboard test document.` }] }))))
  }
  return fixtures.get(name)!
}

async function open(page: Page, name: string): Promise<void> {
  await page.addInitScript((top) => {
    const keys = Object.assign(new EventTarget(), { offsetTop: 0, offsetLeft: 0, pageTop: 0, pageLeft: 0, width: 390, height: 844, scale: 1 })
    Object.defineProperty(window, 'visualViewport', { configurable: true, value: keys })
    ;(window as unknown as { __keyboard(up: boolean): void }).__keyboard = (up) => { keys.height = up ? top : 844; keys.dispatchEvent(new Event('resize')) }
  }, KEYS_TOP)
  await page.route((url) => url.pathname.startsWith('/__fixtures/'), async (route) => {
    const requested = decodeURIComponent(new URL(route.request().url()).pathname.slice('/__fixtures/'.length))
    await route.fulfill({ body: Buffer.from(await fixture(requested)), contentType: 'application/octet-stream' })
  })
  await page.goto(`/src/debug/viewer-e2e.html?${new URLSearchParams({ src: `/__fixtures/${name}`, name: '1' })}`)
  await page.locator('[data-officeview-root] canvas').first().waitFor({ timeout: 60_000 })
  await page.getByRole('toolbar', { name: 'Document toolbar' }).waitFor()
}

/** The active match's box on screen, from the viewer's own search highlight. */
async function findZebra(page: Page) {
  await page.locator('[data-officeview-root]').focus()
  await page.keyboard.press('Control+f')
  const input = page.locator('[data-ov-theme-root] input').first()
  await expect(input).toBeFocused()
  await page.evaluate(() => (window as unknown as { __keyboard(up: boolean): void }).__keyboard(true))
  await input.fill('zebra')
  await page.keyboard.press('Enter')
}

/** The highlight's box on screen: the document is black on white, so the only coloured pixels are the match. */
const matchBox = (page: Page) => page.evaluate(() => {
  let top = Infinity, bottom = -Infinity
  for (const canvas of document.querySelectorAll<HTMLCanvasElement>('[data-officeview-root] canvas')) {
    const r = canvas.getBoundingClientRect()
    if (!canvas.width || r.bottom < 0 || r.top > innerHeight) continue
    const data = canvas.getContext('2d')!.getImageData(0, 0, canvas.width, canvas.height).data, scale = r.height / canvas.height
    for (let y = 0; y < canvas.height; y++) {
      for (let x = 0; x < canvas.width; x += 2) {
        const k = (y * canvas.width + x) * 4
        if (Math.max(data[k]!, data[k + 1]!, data[k + 2]!) - Math.min(data[k]!, data[k + 1]!, data[k + 2]!) > 60) { top = Math.min(top, r.top + y * scale); bottom = Math.max(bottom, r.top + (y + 1) * scale); break }
      }
    }
  }
  return bottom > top ? { top: Math.round(top), bottom: Math.round(bottom) } : null
})

for (const name of ['Long.docx', 'Short.docx']) {
  test(`${name}: a match on the last line comes up above the keyboard, and the room goes when the keyboard does`, async ({ page }) => {
    await open(page, name)
    await findZebra(page)
    const room = page.locator('[data-officeview-ui="keyboard-room"]')
    await expect(room).toHaveCount(1)
    const pane = (await page.locator('[data-officeview-root]').boundingBox())!
    // At least what the keyboard covers (more when the document is shorter than its pane).
    await expect.poll(async () => Math.round((await room.boundingBox())!.height)).toBeGreaterThanOrEqual(Math.round(pane.y + pane.height - KEYS_TOP))
    // The match is on screen, and all of it is above the keys.
    await expect.poll(() => matchBox(page), { timeout: 15_000 }).not.toBeNull()
    const match = (await matchBox(page))!
    expect(match.top).toBeGreaterThanOrEqual(pane.y)
    expect(match.bottom).toBeLessThanOrEqual(KEYS_TOP)
    await page.evaluate(() => (window as unknown as { __keyboard(up: boolean): void }).__keyboard(false))
    await expect(room).toHaveCount(0)
  })
}

test('a viewer that grows with its pages (a host that sets no height) gets no room, and does not grow', async ({ page }) => {
  await open(page, 'Long.docx')
  await page.addStyleTag({ content: 'html, body, #root { height: auto !important; display: block !important; }' })
  const pane = page.locator('[data-officeview-root]')
  // The pane is as tall as its pages now: nothing scrolls inside it.
  await expect.poll(() => pane.evaluate((el) => el.scrollHeight - el.clientHeight)).toBeLessThanOrEqual(1)
  const before = await pane.evaluate((el) => el.clientHeight)
  await findZebra(page)
  await page.waitForTimeout(600)
  await expect(page.locator('[data-officeview-ui="keyboard-room"]')).toHaveCount(0)
  expect(await pane.evaluate((el) => el.clientHeight)).toBe(before)
})
