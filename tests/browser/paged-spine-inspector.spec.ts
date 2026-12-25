/**
 * Precision Paper stage 3: the spine (page thumbnails) and the Find inspector in a real browser with the real
 * stylesheet. Page: src/debug/viewer-e2e.html (the shipped <OfficeFile>); documents are built here and routed in.
 *
 * The page pixels are not this spec's subject (appearance-matrix.spec.ts hashes them); it checks where the new
 * chrome sits, that it never moves or resizes a page beyond the spine's own column, and its keyboard contract.
 */
import { expect, test, type Page } from '@playwright/test'
import { buildDocx, buildPptx } from '../../src/testdata/ooxml-builders'

const doc = buildDocx(Array.from({ length: 150 }, (_, i) => ({ runs: [{ text: `Line ${i + 1}: revenue grew while support tickets fell.` }] })))

async function open(page: Page, query: Record<string, string> = {}): Promise<void> {
  await page.route((url) => url.pathname.startsWith('/__fixtures/'), async (route) => route.fulfill({ body: Buffer.from(await doc), contentType: 'application/octet-stream' }))
  await page.goto(`/src/debug/viewer-e2e.html?${new URLSearchParams({ src: '/__fixtures/Report.docx', name: '1', theme: 'light', ...query })}`)
  await page.locator('[data-officeview-root] canvas').first().waitFor({ timeout: 60_000 })
  await expect(page.getByTestId('officeview-dock')).toBeVisible()
}

const box = async (page: Page, selector: string) => (await page.locator(selector).first().boundingBox())!
const REGION = '[role="region"][aria-label="Document viewer"]'
const SPINE = '[data-officeview-ui="spine"]'

test('1400 px: the spine is docked in its own 220 px column, lists every page, follows the page in view and goes to a clicked page', async ({ page }) => {
  await page.setViewportSize({ width: 1400, height: 800 })
  await open(page)
  const spine = page.getByRole('navigation', { name: 'Pages' })
  await expect(spine).toBeVisible()
  const [s, r, bar, band] = [await box(page, SPINE), await box(page, REGION), await box(page, '[data-testid="officeview-toolbar"]'), await box(page, '[data-testid="officeview-status-slot"]')]
  expect([s.x, s.width]).toEqual([0, 220])
  expect([r.x, r.width]).toEqual([220, 1400 - 220])
  // between the identity bar and the desk band, never under the dock
  expect(s.y).toBe(bar.y + bar.height)
  expect(s.y + s.height).toBe(band.y)
  const pages = await page.locator(`${REGION} canvas`).count()
  expect(pages).toBeGreaterThan(2)
  await expect(spine.getByRole('button')).toHaveCount(pages)
  await expect(spine.locator('[aria-current="page"]')).toHaveAccessibleName('Page 1')
  // a thumbnail is painted: not a blank canvas
  await expect.poll(() => spine.locator('canvas').first().evaluate((c: HTMLCanvasElement) => {
    const d = c.getContext('2d')!.getImageData(0, 0, c.width, c.height).data
    for (let i = 0; i < d.length; i += 4) if (d[i] < 200 && d[i + 3] > 0) return true
    return false
  })).toBe(true)
  await spine.getByRole('button', { name: 'Page 3' }).click()
  await expect(page.getByTestId('officeview-status-position')).toHaveText('Page 3 of ' + pages)
  await expect(spine.locator('[aria-current="page"]')).toHaveAccessibleName('Page 3')
  // the dock toggle closes it and the pages take the column back
  const toggle = page.getByRole('button', { name: 'Pages', exact: true })
  await expect(toggle).toHaveAttribute('aria-pressed', 'true')
  await toggle.click()
  await expect(spine).toHaveCount(0)
  expect((await box(page, REGION)).width).toBe(1400)
  await expect(toggle).toHaveAttribute('aria-pressed', 'false')
})

test('1000 px: no spine until asked; it opens over the pages without moving them, and Escape closes it and returns focus to its toggle', async ({ page }) => {
  await page.setViewportSize({ width: 1000, height: 700 })
  await open(page)
  await expect(page.locator(SPINE)).toHaveCount(0)
  const before = [await box(page, REGION), await box(page, `${REGION} canvas`)]
  const toggle = page.getByRole('button', { name: 'Pages', exact: true })
  await toggle.click()
  const spine = page.getByRole('navigation', { name: 'Pages' })
  await expect(spine).toBeVisible()
  expect([await box(page, REGION), await box(page, `${REGION} canvas`)]).toEqual(before)
  const s = await box(page, SPINE)
  expect([s.x, s.width]).toEqual([0, 220])
  expect(s.y + s.height).toBeLessThanOrEqual((await box(page, '[data-testid="officeview-status-slot"]')).y)
  await spine.getByRole('button', { name: 'Page 1' }).focus()
  await page.keyboard.press('ArrowDown')
  await expect(spine.getByRole('button', { name: 'Page 2' })).toBeFocused()
  await page.keyboard.press('Escape')
  await expect(spine).toHaveCount(0)
  await expect(toggle).toBeFocused()
})

test('375 px: the compact dock has no spine toggle', async ({ page }) => {
  await page.setViewportSize({ width: 375, height: 667 })
  await open(page)
  await expect(page.locator('[data-ov-control="spine"]')).toHaveCount(0)
  await expect(page.locator(SPINE)).toHaveCount(0)
})

for (const width of [1400, 900]) {
  test(`${width} px: the Find inspector is a 344 px card at the top right, clear of the paper's centre, and Escape closes it, keeps Find and returns to its field`, async ({ page }) => {
    await page.setViewportSize({ width, height: 800 })
    await open(page)
    const pageBefore = await box(page, `${REGION} canvas`)
    const field = page.getByRole('searchbox', { name: 'Search document' })
    await field.fill('revenue')
    const card = page.getByRole('region', { name: 'Find results' })
    await expect(card).toBeVisible()
    await expect(card.getByTestId('officeview-find-count')).toHaveText('150 matches')
    const c = (await card.boundingBox())!
    const bar = await box(page, '[data-testid="officeview-toolbar"]')
    const band = await box(page, '[data-testid="officeview-status-slot"]')
    expect(c.width).toBe(344)
    expect(Math.round(width - (c.x + c.width))).toBe(12)
    expect(c.y).toBe(bar.y + bar.height + 12)
    expect(c.y + c.height).toBeLessThanOrEqual(band.y)
    // the page did not move, and its centre column is not under the card
    expect(await box(page, `${REGION} canvas`)).toEqual(pageBefore)
    expect(c.x).toBeGreaterThan(pageBefore.x + pageBefore.width / 2)
    // the 5 px accent rule
    expect(await card.evaluate((el) => { const s = getComputedStyle(el); return [s.backgroundImage.includes('gradient'), s.backgroundSize, s.backgroundRepeat] })).toEqual([true, '100% 5px', 'no-repeat'])
    // rows carry the line's text (copy is allowed here); picking one makes it the active match
    const rows = card.getByRole('listitem')
    await expect(rows.first()).toContainText('revenue grew')
    await rows.nth(2).getByRole('button').click()
    await expect(rows.nth(2).getByRole('button')).toHaveAttribute('aria-current', 'true')
    await card.getByRole('button', { name: 'Next' }).click()
    await expect(rows.nth(3).getByRole('button')).toHaveAttribute('aria-current', 'true')
    // Escape closes the card only: Find keeps its query, its matches and its place (issue #238)
    await page.keyboard.press('Escape')
    await expect(card).toHaveCount(0)
    await expect(field).toBeFocused()
    await expect(field).toHaveValue('revenue')
    // Ctrl/Cmd+F brings the card back for the same query, and so does a new query after the close button
    await page.keyboard.press('ControlOrMeta+f')
    await expect(card).toBeVisible()
    await card.getByRole('button', { name: 'Close Find results' }).click()
    await expect(card).toHaveCount(0)
    await expect(field).toHaveValue('revenue')
    await field.fill('support')
    await expect(card).toBeVisible()
    await expect(card.getByTestId('officeview-find-count')).toHaveText('150 matches')
  })
}

test('copy off: the inspector names matches by page and puts no document text in the DOM', async ({ page }) => {
  await page.setViewportSize({ width: 1400, height: 800 })
  await open(page, { copy: '0' })
  await page.getByRole('searchbox', { name: 'Search document' }).fill('revenue')
  const card = page.getByRole('region', { name: 'Find results' })
  await expect(card.getByRole('listitem').first()).toHaveText('p.1Page 1, match 1')
  expect(await page.locator('[data-ov-theme-root]').first().evaluate((el) => /grew|tickets/.test(el.textContent ?? ''))).toBe(false)
})

test('1400 px: the zoom pill has a slider over the existing zoom range that sets the zoom the buttons step through; under 1280 px it has none', async ({ page }) => {
  await page.setViewportSize({ width: 1400, height: 800 })
  await open(page)
  const slider = page.getByRole('slider', { name: 'Zoom' })
  await expect(slider).toBeVisible()
  expect(await slider.evaluate((el: HTMLInputElement) => [el.min, el.max, el.step, el.value, el.getAttribute('aria-valuetext'), el.list?.options.length])).toEqual(['100', '600', '10', '100', '100%', 6])
  // inside the pill, clear of the dock
  const [pill, dock, s] = [await box(page, '[data-testid="officeview-zoom-controls"]'), await box(page, '[data-testid="officeview-dock"]'), (await slider.boundingBox())!]
  expect(s.x).toBeGreaterThanOrEqual(pill.x)
  expect(s.x + s.width).toBeLessThanOrEqual(pill.x + pill.width)
  expect(pill.x).toBeGreaterThan(dock.x + dock.width)
  await slider.focus()
  await page.keyboard.press('ArrowRight')
  await page.keyboard.press('ArrowRight')
  await expect(page.getByRole('button', { name: 'Reset zoom' })).toHaveText('120%')
  await expect(slider).toHaveValue('120')
  await page.getByRole('button', { name: 'Zoom in' }).click()
  await expect(slider).not.toHaveValue('120')
  await page.getByRole('button', { name: 'Reset zoom' }).click()
  await expect(slider).toHaveValue('100')
  await page.setViewportSize({ width: 1100, height: 800 })
  await expect(slider).toHaveCount(0)
  await expect(page.getByRole('button', { name: 'Reset zoom' })).toBeVisible()
})

test('the title of a control shows as an ink tooltip on hover and keyboard focus, and its title attribute comes back', async ({ page }) => {
  await page.setViewportSize({ width: 1400, height: 800 })
  await open(page)
  const fit = page.getByRole('button', { name: 'Fit to width' })
  const tip = page.locator('[data-officeview-ui=tooltip]')
  await fit.hover()
  await expect(tip).toHaveText('Fit to width')
  expect(await tip.evaluate((el) => { const s = getComputedStyle(el); return [s.position, s.pointerEvents, el.getAttribute('aria-hidden')] })).toEqual(['fixed', 'none', 'true'])
  // ink on the surface colour, inside the viewport
  const colours = await tip.evaluate((el) => { const s = getComputedStyle(el), root = getComputedStyle(el.closest('[data-ov-theme-root]')!); return [s.backgroundColor !== 'rgba(0, 0, 0, 0)', s.backgroundColor !== s.color, root.getPropertyValue('--ov-color-text').trim() !== ''] })
  expect(colours).toEqual([true, true, true])
  const t = (await tip.boundingBox())!
  expect(t.x).toBeGreaterThanOrEqual(0)
  expect(t.x + t.width).toBeLessThanOrEqual(1400)
  expect(t.y + t.height).toBeLessThanOrEqual(800)
  await expect(fit).not.toHaveAttribute('title', /./)
  await page.mouse.move(700, 300)
  await expect(tip).toHaveCount(0)
  await expect(fit).toHaveAttribute('title', 'Fit to width')
  await fit.focus()
  await page.keyboard.press('Shift+Tab')
  await page.keyboard.press('Tab')
  await expect(fit).toBeFocused()
  await expect(tip).toHaveText('Fit to width')
  await page.keyboard.press('Escape')
  await expect(tip).toHaveCount(0)
})

test('a deck between 600 and 820 px: the dock and the zoom pill never overlap, and Present is clickable', async ({ page }) => {
  await page.route((url) => url.pathname === '/__fixtures/Deck.pptx', async (route) => route.fulfill({ body: Buffer.from(await buildPptx([1, 2, 3].map((n) => ({ off: ['914400', '914400'], ext: ['7315200', '1828800'], paragraphs: [{ runs: [{ text: `Slide ${n}` }] }] })) as never)), contentType: 'application/octet-stream' }))
  for (const width of [601, 640, 700, 760, 819]) {
    await page.setViewportSize({ width, height: 700 })
    await page.goto(`/src/debug/viewer-e2e.html?${new URLSearchParams({ src: '/__fixtures/Deck.pptx', name: '1', theme: 'light' })}`)
    await page.locator('[data-officeview-root] canvas').first().waitFor({ timeout: 60_000 })
    const [dock, zoom] = [await box(page, '[data-testid="officeview-dock"]'), await box(page, '[data-testid="officeview-zoom-controls"]')]
    expect(dock.x, `dock inside the pane at ${width}`).toBeGreaterThanOrEqual(0)
    expect(dock.x + dock.width, `dock clear of the zoom pill at ${width}`).toBeLessThanOrEqual(zoom.x)
    // nothing covers the dock's last control
    await page.locator('[data-testid="officeview-dock"] button').last().click({ trial: true, timeout: 5_000 })
  }
})

test('issue #238: a host width of 100% or a margin on the viewer keeps the pages beside the docked spine and inside the pane', async ({ page }) => {
  await page.setViewportSize({ width: 1400, height: 800 })
  await open(page, { width: '100%' })
  await expect(page.getByRole('navigation', { name: 'Pages' })).toBeVisible()
  let [s, r, bar, band] = [await box(page, SPINE), await box(page, REGION), await box(page, '[data-testid="officeview-toolbar"]'), await box(page, '[data-testid="officeview-status-slot"]')]
  expect([s.x, s.width]).toEqual([0, 220])
  expect([r.x, r.x + r.width]).toEqual([220, 1400])
  // the chrome's own rows still span the pane
  expect([bar.x, bar.width, band.x, band.width]).toEqual([0, 1400, 0, 1400])
  expect(await page.evaluate(() => document.documentElement.scrollWidth)).toBe(1400)
  await open(page, { margin: '0 24px' })
  ;[s, r] = [await box(page, SPINE), await box(page, REGION)]
  expect([s.x, s.width]).toEqual([0, 220])
  expect([r.x, r.x + r.width]).toEqual([220 + 24, 1400 - 24])
})

test('issue #238: a host that sets only --ov-color-accent gets a primary hover in its own colour', async ({ page }) => {
  await page.setViewportSize({ width: 1400, height: 800 })
  await open(page)
  await page.addStyleTag({ content: '[data-ov-theme-root]{--ov-color-accent:#0b5fa5}' })
  await page.getByRole('searchbox', { name: 'Search document' }).fill('revenue')
  const next = page.getByRole('region', { name: 'Find results' }).getByRole('button', { name: 'Next' })
  const channels = () => next.evaluate((el) => {
    const c = document.createElement('canvas').getContext('2d')!
    c.fillStyle = getComputedStyle(el).backgroundColor
    c.fillRect(0, 0, 1, 1)
    return [...c.getImageData(0, 0, 1, 1).data.slice(0, 3)]
  })
  // polled: the button's colour is a 150 ms transition
  await expect.poll(channels).toEqual([0x0b, 0x5f, 0xa5])
  await next.hover()
  // 20% darker than the host's blue, not the default accent's dark red
  await expect.poll(channels).toEqual([9, 76, 132])
  // a host's own hover token wins
  await page.addStyleTag({ content: '[data-ov-theme-root]{--ov-color-accent-hover:#123456}' })
  await expect.poll(channels).toEqual([0x12, 0x34, 0x56])
})

test('issue #238: a long unbroken file name wraps inside its tooltip', async ({ page }) => {
  await page.setViewportSize({ width: 1400, height: 800 })
  await page.route((url) => url.pathname.startsWith('/__fixtures/'), async (route) => route.fulfill({ body: Buffer.from(await doc), contentType: 'application/octet-stream' }))
  const name = 'Quarterly_Financial_Report_2026_consolidated_final_v2_signed.docx'
  await page.goto(`/src/debug/viewer-e2e.html?${new URLSearchParams({ src: `/__fixtures/${name}`, name: '1', theme: 'light' })}`)
  await page.locator('[data-officeview-root] canvas').first().waitFor({ timeout: 60_000 })
  await page.getByTestId('officeview-title').hover()
  const tip = page.locator('[data-officeview-ui=tooltip]')
  await expect(tip).toHaveText(name)
  const m = await tip.evaluate((el) => ({ width: el.getBoundingClientRect().width, scroll: el.scrollWidth, client: el.clientWidth, height: el.getBoundingClientRect().height, fontSize: parseFloat(getComputedStyle(el).fontSize) }))
  expect(m.width).toBeLessThanOrEqual(240)
  expect(m.scroll).toBeLessThanOrEqual(m.client)
  // more than one line of text
  expect(m.height).toBeGreaterThan(m.fontSize * 2.4)
})
