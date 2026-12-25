/**
 * Precision Paper stage 5: the Appearance popover in a real browser. Switching the mode or the accent restyles the
 * chrome only: no page canvas changes a pixel, nothing moves or resizes, and the document is not loaded again. The
 * choice is kept in localStorage (`officeview:appearance`) and a host prop wins over it.
 */
import { expect, test, type Page } from '@playwright/test'
import { buildDocx, buildXlsx } from '../../src/testdata/ooxml-builders'

const fixtures: Record<string, () => Promise<Uint8Array>> = {
  'Report.docx': () => buildDocx(Array.from({ length: 90 }, (_, i) => ({ runs: [{ text: `Line ${i + 1}: revenue grew while support tickets fell.` }] }))),
  'Book.xlsx': () => buildXlsx([{ name: 'Forecast', rows: Array.from({ length: 20 }, (_, r) => ({ r: r + 1, cells: ['A', 'B', 'C'].map((c, i) => ({ ref: `${c}${r + 1}`, v: (r + 1) * (i + 2) })) })) }]),
}
let fetches = 0
async function open(page: Page, name: string, query: Record<string, string> = {}): Promise<void> {
  await page.route((url) => url.pathname.startsWith('/__fixtures/'), async (route) => { fetches++; await route.fulfill({ body: Buffer.from(await fixtures[name]()), contentType: 'application/octet-stream' }) })
  await page.goto(`/src/debug/viewer-e2e.html?${new URLSearchParams({ src: `/__fixtures/${name}`, name: '1', ...query })}`)
  await page.locator('[data-officeview-root] canvas').first().waitFor({ timeout: 60_000 })
}

const ROOT = '[data-ov-theme-root]'
/** Every page canvas's pixels and box, and the boxes of the chrome around them. */
const snapshot = (page: Page) => page.evaluate(() => {
  const box = (el: Element) => { const r = el.getBoundingClientRect(); return [r.x, r.y, r.width, r.height].map((n) => Math.round(n * 100) / 100).join(',') }
  const pages = [...document.querySelectorAll<HTMLCanvasElement>('[role="region"][aria-label="Document viewer"] canvas')]
  return {
    pixels: pages.map((c) => c.toDataURL()),
    boxes: [...pages, ...document.querySelectorAll('[data-testid=officeview-toolbar], [data-testid=officeview-dock], [data-testid=officeview-status-slot], [data-testid=officeview-zoom-controls], [data-officeview-ui=spine]')].map(box),
  }
})
const chrome = (page: Page) => page.evaluate(() => {
  const root = document.querySelector<HTMLElement>('[data-ov-theme-root]')!
  const s = getComputedStyle(root)
  return { theme: root.dataset.ovTheme, accent: root.dataset.ovAccent, accentColour: s.getPropertyValue('--ov-color-accent').trim(), bar: getComputedStyle(document.querySelector('[data-testid=officeview-toolbar]')!).backgroundColor }
})

test('switching mode and accent restyles the chrome only: page pixels, every box and the loaded document stay as they were', async ({ page }) => {
  await page.setViewportSize({ width: 1400, height: 800 })
  fetches = 0
  await open(page, 'Report.docx')
  await expect(page.getByRole('navigation', { name: 'Pages' }).locator('canvas').first()).toBeVisible()
  await page.evaluate(() => { (window as unknown as { __mark: number }).__mark = 1 })
  const before = await snapshot(page)
  expect(before.pixels.length).toBeGreaterThan(1)
  const first = await chrome(page)
  expect([first.theme, first.accent]).toEqual(['system', 'red'])

  const button = page.getByRole('button', { name: 'Appearance' })
  await button.click()
  const card = page.getByRole('dialog', { name: 'Appearance' })
  await expect(card).toBeVisible()
  // the card hangs under its button inside the viewer, 344 px wide
  const [c, b] = [(await card.boundingBox())!, (await button.boundingBox())!]
  expect(c.width).toBe(344)
  expect(Math.round(c.x + c.width)).toBe(Math.round(b.x + b.width))
  expect(c.y).toBeGreaterThan(b.y + b.height)

  const seen = new Set<string>()
  for (const mode of ['Dark', 'Light']) {
    await card.getByRole('radio', { name: mode }).click()
    for (const accent of ['Precision Blue', 'Wafer Silver', 'Forest Jade', 'Copper Amber', 'Iris Violet', 'Circuit Teal', 'Precision Red']) {
      await card.getByRole('radio', { name: accent }).click()
      await expect(card.getByRole('radio', { name: accent })).toHaveAttribute('aria-checked', 'true')
      const now = await chrome(page)
      expect(now.theme).toBe(mode.toLowerCase())
      seen.add(`${now.theme} ${now.accentColour}`)
      expect(await snapshot(page), `${mode} ${accent}`).toEqual(before)
    }
  }
  // seven accents in each mode really were applied
  expect(seen.size).toBe(14)
  expect((await chrome(page)).bar).not.toBe('rgba(0, 0, 0, 0)')
  // the document was fetched once and the page was never reloaded
  expect(fetches).toBe(1)
  expect(await page.evaluate(() => (window as unknown as { __mark?: number }).__mark)).toBe(1)

  await page.keyboard.press('Escape')
  await expect(card).toHaveCount(0)
  await expect(button).toBeFocused()
})

test('the choice is kept in localStorage and is what the next load shows first; a custom colour too light for white text is darkened and says so', async ({ page }) => {
  await page.setViewportSize({ width: 1400, height: 800 })
  await open(page, 'Report.docx')
  await page.getByRole('button', { name: 'Appearance' }).click()
  const card = page.getByRole('dialog', { name: 'Appearance' })
  await card.getByRole('radio', { name: 'Dark' }).click()
  await card.getByRole('radio', { name: 'Custom' }).click()
  await card.getByLabel('Custom accent colour').fill('#ffd400')
  await expect(card.getByTestId('officeview-accent-adjusted')).toContainText('Darkened to #')
  expect(await page.evaluate(() => JSON.parse(localStorage.getItem('officeview:appearance')!))).toEqual({ mode: 'dark', accent: 'custom', customAccent: '#ffd400' })
  const applied = await page.locator(ROOT).first().evaluate((el: HTMLElement) => el.style.getPropertyValue('--ov-accent'))
  expect(applied).not.toBe('#ffd400')
  // white on the applied accent reaches 4.5:1
  const ratio = await page.evaluate((hex) => {
    const lum = [1, 3, 5].map((i) => parseInt(hex.slice(i, i + 2), 16) / 255).map((v) => (v <= 0.03928 ? v / 12.92 : ((v + 0.055) / 1.055) ** 2.4)).reduce((n, v, i) => n + v * [0.2126, 0.7152, 0.0722][i], 0)
    return 1.05 / (lum + 0.05)
  }, applied)
  expect(ratio).toBeGreaterThanOrEqual(4.5)

  await page.reload()
  await page.locator('[data-officeview-root] canvas').first().waitFor({ timeout: 60_000 })
  const root = page.locator(ROOT).first()
  await expect(root).toHaveAttribute('data-ov-theme', 'dark')
  await expect(root).toHaveAttribute('data-ov-accent', 'custom')
  expect(await root.evaluate((el: HTMLElement) => el.style.getPropertyValue('--ov-accent'))).toBe(applied)
})

test('a host prop wins over the stored choice and its part is not offered; with both set there is no button', async ({ page }) => {
  await page.setViewportSize({ width: 1400, height: 800 })
  await page.addInitScript(() => localStorage.setItem('officeview:appearance', JSON.stringify({ mode: 'dark', accent: 'teal' })))
  await open(page, 'Report.docx', { theme: 'light' })
  const root = page.locator(ROOT).first()
  await expect(root).toHaveAttribute('data-ov-theme', 'light')
  await expect(root).toHaveAttribute('data-ov-accent', 'teal')
  await page.getByRole('button', { name: 'Appearance' }).click()
  const card = page.getByRole('dialog', { name: 'Appearance' })
  await expect(card.getByRole('radiogroup')).toHaveCount(1)
  await expect(card.getByRole('radio', { name: 'Dark' })).toHaveCount(0)
  await expect(card.getByRole('radio', { name: 'Circuit Teal' })).toHaveAttribute('aria-checked', 'true')

  await open(page, 'Report.docx', { theme: 'light', accent: 'blue' })
  await expect(page.locator(ROOT).first()).toHaveAttribute('data-ov-accent', 'blue')
  await expect(page.getByTestId('officeview-dock')).toBeVisible()
  await expect(page.getByRole('button', { name: 'Appearance' })).toHaveCount(0)
})

test('375 px: the Appearance button is a 44 px target and its card stays inside the viewport', async ({ page }) => {
  await page.setViewportSize({ width: 375, height: 667 })
  await open(page, 'Report.docx')
  const button = page.getByRole('button', { name: 'Appearance' })
  const b = (await button.boundingBox())!
  expect([b.width, b.height]).toEqual([44, 44])
  await button.click()
  const c = (await page.getByRole('dialog', { name: 'Appearance' }).boundingBox())!
  expect(c.x).toBeGreaterThanOrEqual(0)
  expect(c.x + c.width).toBeLessThanOrEqual(375)
  expect(await page.evaluate(() => document.documentElement.scrollWidth)).toBe(375)
  for (const radio of await page.getByRole('radio').all()) expect((await radio.boundingBox())!.height, await radio.textContent() ?? '').toBeGreaterThanOrEqual(32)
})

test('the spreadsheet viewer has the same button: the grid keeps its place and the choice applies at once', async ({ page }) => {
  await page.setViewportSize({ width: 1280, height: 720 })
  await open(page, 'Book.xlsx')
  const grid = page.getByRole('grid').first()
  await expect(grid).toBeVisible()
  const before = await grid.boundingBox()
  await page.getByRole('button', { name: 'Appearance' }).click()
  const card = page.getByRole('dialog', { name: 'Appearance' })
  await card.getByRole('radio', { name: 'Iris Violet' }).click()
  await card.getByRole('radio', { name: 'Dark' }).click()
  const root = page.locator(ROOT).first()
  await expect(root).toHaveAttribute('data-ov-accent', 'violet')
  await expect(root).toHaveAttribute('data-ov-theme', 'dark')
  expect(await grid.boundingBox()).toEqual(before)
  await page.keyboard.press('Escape')
  await expect(card).toHaveCount(0)
})
