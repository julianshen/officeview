/**
 * Viewer restyle Stage 4, Task 5 (S4-R7, S4-R8): the Presenter View popup on the kit, forced dark, in Chromium (the
 * `slideshow` Playwright project) through src/debug/slideshow-start.tsx (`presenter=1`). jsdom twin: the "Presenter
 * View on the kit" block in tests/slideshow-presenter-view.test.tsx.
 */
import { expect, test, type Page } from '@playwright/test'
import { fileURLToPath } from 'node:url'
import { checkIdentity, gitIdentity } from '../../scripts/harness/identity'

const ROOT = fileURLToPath(new URL('../..', import.meta.url))
const BASE = `http://127.0.0.1:${process.env.IV_HARNESS_PORT ?? 4173}`
const PAGE = '/src/debug/slideshow-start.html'

const errors: string[] = []

test.beforeAll(async () => {
  const text = await (await fetch(`${BASE}/__harness-id`)).text()
  let body: unknown = text
  try { body = JSON.parse(text) } catch { /* checkIdentity rejects raw text */ }
  expect(checkIdentity(body, { commit: gitIdentity(ROOT).commit, root: ROOT }), 'harness server identity').toBeNull()
})

// The opener's popup inherits the context's colour scheme: a light OS must still get the dark presenter.
test.use({ colorScheme: 'light' })

test.beforeEach(({ page }) => {
  errors.length = 0
  page.on('pageerror', (e) => errors.push(e.message))
})
test.afterEach(() => {
  expect(errors).toEqual([])
})

const log = (page: Page) => page.evaluate(() => [...window.__slideshowStart!.log])

async function startWithPopup(page: Page): Promise<Page> {
  await page.emulateMedia({ colorScheme: 'light' })
  await page.goto(`${PAGE}?presenter=1&deck=nav`)
  await page.waitForFunction(() => window.__slideshowStart?.ready === true)
  await expect(page.locator('[data-officeview-show]').first()).toBeAttached()
  const popupEvent = page.waitForEvent('popup')
  await page.click('#present-a')
  const popup = await popupEvent
  await popup.emulateMedia({ colorScheme: 'light' })
  await expect.poll(() => log(page)).toContain('a:started')
  await expect(popup.locator('[data-officeview-presenter-view]')).toBeVisible()
  return popup
}

test('a light OS: the presenter popup is dark, Next is primary, Previous is outlined, Black screen presses to the accent, focus draws a ring', async ({ page }) => {
  const popup = await startWithPopup(page)
  expect(await popup.evaluate(() => matchMedia('(prefers-color-scheme: light)').matches)).toBe(true)
  const view = popup.locator('[data-officeview-presenter-view]')
  await expect(view).toHaveCSS('background-color', 'rgb(9, 9, 11)')
  await expect(view).toHaveCSS('color', 'rgb(250, 250, 250)')

  const next = popup.locator('button[aria-label="Next slide"]')
  const previous = popup.locator('button[aria-label="Previous slide"]')
  await expect(next).toHaveCSS('background-color', 'rgb(250, 250, 250)')
  await expect(previous).toHaveCSS('border-top-width', '1px')
  await expect(previous).toHaveCSS('border-top-style', 'solid')
  await expect(previous).toHaveCSS('border-top-color', 'rgb(39, 39, 42)')

  const black = popup.locator('button[aria-label="Black screen"]')
  await black.click()
  await expect(black).toHaveAttribute('aria-pressed', 'true')
  await expect(black).toHaveCSS('background-color', 'rgb(250, 250, 250)')
  await expect(black).toHaveCSS('color', 'rgb(24, 24, 27)')
  await black.click()
  await expect(black).toHaveAttribute('aria-pressed', 'false')

  // Keyboard focus: Previous, then Tab to Next.
  await previous.focus()
  await popup.keyboard.press('Tab')
  await expect(next).toBeFocused()
  await expect(next).toHaveCSS('outline-style', 'solid')
  await expect(next).toHaveCSS('outline-width', '2px')

  await page.evaluate(() => window.__slideshowStart!.sessions.a!.exit())
  await expect.poll(() => popup.isClosed()).toBe(true)
})
