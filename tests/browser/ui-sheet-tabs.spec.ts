/**
 * Restyle stage 2, Task 2: the worksheet tabs under the grid in a real browser.
 * S2-R4 manual activation (arrows, Home and End move focus; Enter or Space
 * switches the sheet) and Review Focus 1 (forty sheets stay on one row, the
 * strip scrolls, the active tab is scrolled fully into view).
 */
import { expect, test, type Page } from '@playwright/test'
import { ensureFixtures, openViewer } from './viewer-e2e'

const tablist = (page: Page) => page.getByRole('tablist', { name: 'Worksheets' })
const tab = (page: Page, name: string) => tablist(page).getByRole('tab', { name, exact: true })
const focusedTab = (page: Page) => page.evaluate(() => document.activeElement?.getAttribute('role') === 'tab' ? document.activeElement.textContent : null)

test.describe('worksheet tabs (restyle stage 2)', () => {
  test.beforeAll(async () => { await ensureFixtures() })

  test('arrows, Home and End move focus without switching; Enter and Space switch (S2-R4)', async ({ page }) => {
    await page.setViewportSize({ width: 1280, height: 800 })
    await openViewer(page, 'f7-three-sheets.xlsx')
    const grid = page.getByRole('grid')
    await expect(grid).toHaveAttribute('aria-label', 'Worksheet A', { timeout: 30_000 })
    await expect(tab(page, 'A')).toHaveAttribute('aria-selected', 'true')

    await tab(page, 'A').focus()
    await page.keyboard.press('ArrowRight')
    expect(await focusedTab(page)).toBe('B')
    // Focus moved, the sheet did not: the active tab and the grid are unchanged.
    await page.waitForTimeout(300)
    await expect(tab(page, 'A')).toHaveAttribute('aria-selected', 'true')
    await expect(tab(page, 'B')).toHaveAttribute('aria-selected', 'false')
    await expect(grid).toHaveAttribute('aria-label', 'Worksheet A')

    await page.keyboard.press('Enter')
    await expect(tab(page, 'B')).toHaveAttribute('aria-selected', 'true')
    await expect(grid).toHaveAttribute('aria-label', 'Worksheet B', { timeout: 30_000 })
    expect(await focusedTab(page)).toBe('B')

    await tab(page, 'B').focus()
    await page.keyboard.press('ArrowRight')
    expect(await focusedTab(page)).toBe('C')
    await page.keyboard.press('Space')
    await expect(tab(page, 'C')).toHaveAttribute('aria-selected', 'true')
    await expect(grid).toHaveAttribute('aria-label', 'Worksheet C', { timeout: 30_000 })

    await tab(page, 'C').focus()
    await page.keyboard.press('Home')
    expect(await focusedTab(page)).toBe('A')
    await page.keyboard.press('End')
    expect(await focusedTab(page)).toBe('C')
    await expect(tab(page, 'C')).toHaveAttribute('aria-selected', 'true')
  })

  test('the scroll buttons follow the tabs\' content width, not only the strip\'s box (review fix round 1)', async ({ page }) => {
    await page.setViewportSize({ width: 1280, height: 800 })
    await openViewer(page, 'f7-three-sheets.xlsx')
    const list = tablist(page), right = page.getByRole('button', { name: 'Scroll tabs right' })
    await expect(page.getByRole('grid')).toHaveAttribute('aria-label', 'Worksheet A', { timeout: 30_000 })
    await expect(right).toHaveCount(0)
    const stripBefore = (await list.boundingBox())!
    // Widen one tab until the content just crosses the strip's width; the strip's own box does not change.
    await tab(page, 'B').evaluate((el, list) => {
      // Free room after the last tab (scrollWidth never reports less than clientWidth, so measure the content).
      const last = list!.lastElementChild as HTMLElement
      const spare = list!.clientWidth - (last.offsetLeft + last.offsetWidth + parseFloat(getComputedStyle(list!).paddingRight))
      el.style.minWidth = `${el.getBoundingClientRect().width + spare + 8}px`
      el.style.maxWidth = 'none'
    }, await list.elementHandle())
    await expect(right).toBeVisible()
    await expect(page.getByRole('button', { name: 'Scroll tabs left' })).toBeVisible()
    expect((await list.boundingBox())!.height).toBeCloseTo(stripBefore.height, 0)
    // Back under the threshold, the buttons go away again.
    await tab(page, 'B').evaluate(el => { el.style.minWidth = ''; el.style.maxWidth = '' })
    await expect(right).toHaveCount(0)
  })

  test('forty sheets keep the strip on one row; it scrolls and the activated last tab is fully visible (Review Focus 1)', async ({ page }) => {
    await page.setViewportSize({ width: 1000, height: 700 })
    await openViewer(page, 'f7-forty-sheets.xlsx')
    const list = tablist(page)
    await expect(list.getByRole('tab')).toHaveCount(40)
    await expect(page.getByRole('grid')).toHaveAttribute('aria-label', 'Worksheet S1', { timeout: 30_000 })

    // One row: every tab shares one top, and the strip is one tab row high (tab height plus its padding).
    const boxes = await list.getByRole('tab').evaluateAll(els => els.map(el => el.getBoundingClientRect().toJSON() as DOMRect))
    expect(new Set(boxes.map(box => Math.round(box.top))).size).toBe(1)
    const strip = (await list.boundingBox())!
    const padding = await list.evaluate(el => parseFloat(getComputedStyle(el).paddingTop) + parseFloat(getComputedStyle(el).paddingBottom))
    expect(Math.abs(strip.height - (boxes[0]!.height + padding))).toBeLessThanOrEqual(1)

    // The strip overflows and scrolls; its scroll buttons are shown, one at each end of the strip.
    expect(await list.evaluate(el => el.scrollWidth > el.clientWidth)).toBe(true)
    await expect(page.getByRole('button', { name: 'Scroll tabs right' })).toBeVisible()
    const left = (await page.getByRole('button', { name: 'Scroll tabs left' }).boundingBox())!
    const right = (await page.getByRole('button', { name: 'Scroll tabs right' }).boundingBox())!
    const shown = (await list.boundingBox())!
    expect(left.x + left.width, 'Scroll tabs left ends before the strip').toBeLessThanOrEqual(shown.x + 0.5)
    expect(right.x, 'Scroll tabs right starts after the strip').toBeGreaterThanOrEqual(shown.x + shown.width - 0.5)
    await page.getByRole('button', { name: 'Scroll tabs right' }).click()
    expect(await list.evaluate(el => el.scrollLeft)).toBeGreaterThan(0)

    // Activating the last tab scrolls it fully into the strip's visible box.
    await tab(page, 'S1').focus()
    await page.keyboard.press('End')
    await page.keyboard.press('Enter')
    await expect(tab(page, 'S40')).toHaveAttribute('aria-selected', 'true')
    await expect(page.getByRole('grid')).toHaveAttribute('aria-label', 'Worksheet S40', { timeout: 30_000 })
    const visible = (await list.boundingBox())!, last = (await tab(page, 'S40').boundingBox())!
    expect(last.x).toBeGreaterThanOrEqual(visible.x - 0.5)
    expect(last.x + last.width).toBeLessThanOrEqual(visible.x + visible.width + 0.5)
    // The strip never widens the host page.
    expect(await page.evaluate(() => document.documentElement.scrollWidth <= innerWidth)).toBe(true)
  })
})
