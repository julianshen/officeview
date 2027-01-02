/**
 * Touch in the streamed view, in a real browser against server/test/app.ts: selecting by a hold (the handles, the
 * loupe, the menu) and zooming with two fingers. Chromium with touch emulation and real touch input through the
 * DevTools protocol; it is not a phone, and nothing here is device evidence.
 */
import { expect, test, type CDPSession, type Page } from '@playwright/test'
import { finger } from './touch'

test.use({ hasTouch: true, viewport: { width: 600, height: 700 } })

const P = Number(process.env.OV_STREAM_PORT ?? 4181)
const open = (page: Page, q: string) => page.goto(`/src/debug/stream-viewer.html?port=${P}&${q}`)
const viewer = (page: Page) => page.locator('[role="document"]')
const painted = (page: Page) => page.locator('canvas[data-painted="1"]')
const handles = (page: Page) => page.locator('[data-officeview-ui="selection-handle"]')
const menu = (page: Page) => page.locator('[data-officeview-ui="selection-menu"]')
const wrap = (page: Page) => page.locator('[data-unit-wrap="0"]')

test.beforeEach(async ({ context, baseURL }) => {
  await context.grantPermissions(['clipboard-read', 'clipboard-write'], { origin: baseURL })
})

/**
 * The middle of the first search hit for `query` (the search is closed again). `reveal` steps to the hit first, which
 * scrolls it into view (a query with one hit): on a zoomed page it may be off to a side.
 */
async function wordAt(page: Page, query: string, reveal = false): Promise<{ x: number; y: number }> {
  await viewer(page).focus()
  await page.keyboard.press('Control+f')
  await page.getByLabel('Search document').fill(query)
  const hit = page.locator('[data-hit]').first()
  await expect(hit).toBeVisible()
  if (reveal) {
    await page.keyboard.press('Enter')
    await expect(hit).toBeInViewport({ ratio: 0.9 })
  }
  const b = (await hit.boundingBox())!
  await page.keyboard.press('Escape')
  await expect(page.locator('[data-hit]')).toHaveCount(0)
  return { x: b.x + b.width / 2, y: b.y + b.height / 2 }
}

test('press and hold selects the word under the finger; the menu copies and selects all; a tap clears', async ({ page }) => {
  await open(page, 'doc=pypptx-test.pptx&copy=full')
  await expect(painted(page)).toHaveCount(1)
  // A host page with content above the viewer: nothing the viewer is placed against starts at the page's top.
  await page.addStyleTag({ content: 'body { padding-top: 170px !important; }' })
  const at = await wordAt(page, 'Presentation')
  const f = await finger(page)
  await f.hold(at.x, at.y)
  await expect(page.locator('[data-officeview-ui="selection-loupe"]')).toBeVisible()
  // The loupe sits just above the finger, wherever the host put the viewer on its page.
  const lens = (await page.locator('[data-officeview-ui="selection-loupe"]').boundingBox())!
  expect(lens.y + lens.height).toBeLessThanOrEqual(at.y)
  expect(lens.y + lens.height).toBeGreaterThan(at.y - 60)
  expect(lens.x).toBeLessThanOrEqual(at.x); expect(lens.x + lens.width).toBeGreaterThanOrEqual(at.x)
  await expect(page.locator('[data-sel]').first()).toBeVisible()
  await f.up()
  await expect(handles(page)).toHaveCount(2)
  await expect(page.locator('[data-officeview-ui="selection-loupe"]')).toHaveCount(0)
  await expect(menu(page).getByRole('button')).toHaveText(['Copy', 'Select all'])
  // The menu and the handles are inside the view.
  const view = (await viewer(page).boundingBox())!, m = (await menu(page).boundingBox())!
  expect(m.x).toBeGreaterThanOrEqual(view.x); expect(m.x + m.width).toBeLessThanOrEqual(view.x + view.width + 0.5)

  await page.evaluate(() => navigator.clipboard.writeText('before'))
  await page.locator('[data-officeview-ui="selection-copy"]').tap()
  await expect(page.locator('[data-officeview-ui="selection-copy"]')).toHaveText('Copied')
  const part = await page.evaluate(() => navigator.clipboard.readText())
  // The whole word, not a few letters of it (the page is shown well under its own size on a phone).
  expect(part).toBe('Presentation')

  await page.locator('[data-officeview-ui="selection-select-all"]').tap()
  await expect(page.locator('[data-sel]')).not.toHaveCount(1)
  await page.waitForTimeout(1700)
  await page.locator('[data-officeview-ui="selection-copy"]').tap()
  await expect.poll(() => page.evaluate(() => navigator.clipboard.readText())).toContain('Subtitle Text')

  // A tap on the page away from the menu puts the selection away.
  const w = (await wrap(page).boundingBox())!
  await f.down(w.x + 8, w.y + w.height - 8)
  await f.up()
  await expect(handles(page)).toHaveCount(0)
  await expect(page.locator('[data-sel]')).toHaveCount(0)
})

test('dragging after the hold, and dragging a handle, grow the selection', async ({ page }) => {
  await open(page, 'doc=pypptx-test.pptx&copy=full')
  await expect(painted(page)).toHaveCount(1)
  const at = await wordAt(page, 'Presentation')
  const end = await wordAt(page, 'Text')
  const f = await finger(page)
  await f.hold(at.x, at.y)
  const first = (await page.locator('[data-sel]').first().boundingBox())!
  await f.move(end.x + 30, end.y)
  await f.up()
  await expect(handles(page)).toHaveCount(2)
  await expect.poll(async () => (await page.locator('[data-sel]').first().boundingBox())!.width).toBeGreaterThan(first.width + 20)
  const wide = (await page.locator('[data-sel]').first().boundingBox())!

  // The end handle back towards the start: the selection narrows and its start stays.
  const knob = (await page.locator('[data-officeview-ui="selection-handle"][data-side="end"]').boundingBox())!
  await f.down(knob.x + knob.width / 2, knob.y + knob.height / 2)
  await f.move(at.x + 20, knob.y + knob.height / 2)
  await f.up()
  await expect.poll(async () => (await page.locator('[data-sel]').first().boundingBox())!.width).toBeLessThan(wide.width - 20)
  expect(Math.abs((await page.locator('[data-sel]').first().boundingBox())!.x - wide.x)).toBeLessThan(2)
})

test('without copy a hold selects nothing', async ({ page }) => {
  await open(page, 'doc=pypptx-test.pptx&copy=off')
  await expect(painted(page)).toHaveCount(1)
  const w = (await wrap(page).boundingBox())!
  const f = await finger(page)
  await f.hold(w.x + w.width / 2, w.y + w.height / 3)
  await f.up()
  await expect(handles(page)).toHaveCount(0)
  await expect(page.locator('[data-sel]')).toHaveCount(0)
})

async function pinch(cdp: CDPSession, page: Page, cx: number, cy: number, from: number, to: number) {
  const pts = (half: number) => [{ x: cx - half, y: cy, id: 1 }, { x: cx + half, y: cy, id: 2 }]
  await cdp.send('Input.dispatchTouchEvent', { type: 'touchStart', touchPoints: pts(from) })
  for (let i = 1; i <= 10; i++) {
    await cdp.send('Input.dispatchTouchEvent', { type: 'touchMove', touchPoints: pts(from + (to - from) * i / 10) })
    await page.waitForTimeout(16)
  }
  await cdp.send('Input.dispatchTouchEvent', { type: 'touchEnd', touchPoints: [] })
}

test('two fingers zoom the page under them, the picture is drawn again sharper, and the page itself is not zoomed', async ({ page }) => {
  await open(page, 'doc=pypptx-test.pptx&copy=full')
  await expect(painted(page)).toHaveCount(1)
  const canvas = page.locator('canvas[data-unit="0"]')
  const before = (await wrap(page).boundingBox())!, pixels = await canvas.evaluate((c: HTMLCanvasElement) => c.width)
  const cdp = await page.context().newCDPSession(page)
  const cx = before.x + before.width * 0.75, cy = before.y + before.height * 0.5
  await pinch(cdp, page, cx, cy, 40, 120)
  await expect.poll(async () => (await wrap(page).boundingBox())!.width).toBeGreaterThan(before.width * 2.5)
  const after = (await wrap(page).boundingBox())!
  // The point that was under the fingers (three quarters across, half way down) is still there.
  expect(Math.abs(after.x + after.width * 0.75 - cx)).toBeLessThan(6)
  expect(Math.abs(after.y + after.height * 0.5 - cy)).toBeLessThan(6)
  // The view scrolls sideways now, and the browser's own zoom did not move.
  expect(await viewer(page).evaluate((el) => el.scrollWidth > el.clientWidth + 50)).toBe(true)
  expect(await page.evaluate(() => window.visualViewport?.scale)).toBe(1)
  await expect.poll(() => canvas.evaluate((c: HTMLCanvasElement) => c.width)).toBeGreaterThan(pixels)

  // Selection follows the zoom: a hold still lands on the text under the finger.
  const at = await wordAt(page, 'Subtitle', true)
  const f = await finger(page)
  await f.hold(at.x, at.y)
  await f.up()
  await expect(handles(page)).toHaveCount(2)
  const sel = (await page.locator('[data-sel]').first().boundingBox())!
  expect(at.x).toBeGreaterThan(sel.x - 2); expect(at.x).toBeLessThan(sel.x + sel.width + 2)
  expect(at.y).toBeGreaterThan(sel.y - 2); expect(at.y).toBeLessThan(sel.y + sel.height + 2)
  // The handles stand on the ends of the selection in the scrolled, zoomed page, and the menu is in view.
  const startKnob = (await page.locator('[data-officeview-ui="selection-handle"][data-side="start"]').boundingBox())!
  const endKnob = (await page.locator('[data-officeview-ui="selection-handle"][data-side="end"]').boundingBox())!
  expect(Math.abs(startKnob.x + startKnob.width / 2 - sel.x)).toBeLessThan(3)
  expect(Math.abs(endKnob.x + endKnob.width / 2 - (sel.x + sel.width))).toBeLessThan(3)
  expect(Math.abs(endKnob.y + endKnob.height / 2 - (sel.y + sel.height))).toBeLessThan(12)
  const pane = (await viewer(page).boundingBox())!, bar = (await menu(page).boundingBox())!
  expect(bar.x).toBeGreaterThanOrEqual(pane.x); expect(bar.x + bar.width).toBeLessThanOrEqual(pane.x + pane.width + 0.5)
  expect(bar.y + bar.height <= sel.y + 1 || bar.y >= sel.y + sel.height - 1).toBe(true)

  // Pinching back returns to the opening size.
  const v = (await viewer(page).boundingBox())!
  await pinch(cdp, page, v.x + v.width / 2, v.y + v.height / 2, 150, 10)
  await expect.poll(async () => Math.round((await wrap(page).boundingBox())!.width)).toBe(Math.round(before.width))
  expect(await viewer(page).evaluate((el) => el.scrollWidth <= el.clientWidth)).toBe(true)
})
