/**
 * Task 8 fix round 2 (visual review, agy + codex): on a 375x667 touch screen
 * the sheet toolbar's action buttons (Copy selection, Print, Reset sizes) are
 * full 44px targets, visible box and hit area alike, and the toolbar takes
 * fewer rows. The canvas-mirrored geometry is unchanged: an 88px touch header
 * (label row + 44px actions row) and the 24px status bar.
 */
import { expect, test } from '@playwright/test'
import { ensureFixtures, openViewer } from './viewer-e2e'

const TARGET = 44

test.describe('375x667 touch sheet toolbar', () => {
  test.use({ viewport: { width: 375, height: 667 }, hasTouch: true, isMobile: true, deviceScaleFactor: 2 })
  test.beforeAll(async () => { await ensureFixtures() })

  test('sheet action buttons are 44px touch targets; mirrored header geometry unchanged (browser)', async ({ page }) => {
    await openViewer(page, 'f2-1k.xlsx')
    test.skip(!(await page.evaluate(() => matchMedia('(pointer: coarse)').matches)), 'this engine does not emulate a coarse pointer')
    const actions = page.locator('[data-officeview-ui=sheet-actions]')
    // Reset sizes is an item in the More sheet actions menu: open it to measure that target.
    await page.getByRole('button', { name: 'More sheet actions' }).click()
    const targets = [
      ...['Copy selection', 'Print'].map(name => ({ name, el: actions.getByRole('button', { name, exact: true }) })),
      { name: 'Reset sizes', el: page.getByRole('menuitem', { name: 'Reset sizes', exact: true }) },
    ]
    for (const { name, el } of targets) {
      const box = (await el.boundingBox())!
      expect(box.height, `${name} height`).toBeGreaterThanOrEqual(TARGET - 0.5)
      expect(box.width, `${name} width`).toBeGreaterThanOrEqual(TARGET - 0.5)
      // The hit area is the visible box: the control itself is hit at its centre.
      expect(await page.evaluate(([x, y]) => { const hit = document.elementFromPoint(x, y)?.closest('button'); return hit?.getAttribute('aria-label') ?? hit?.querySelector('[id]')?.textContent ?? hit?.textContent ?? '' }, [box.x + box.width / 2, box.y + box.height / 2]), `${name} hit`).toBe(name)
    }
    await page.keyboard.press('Escape')
    // Mirrored geometry: an 88px touch header.
    const header = await page.locator('[data-officeview-ui=grid-headers]').boundingBox()
    expect(header!.height).toBeCloseTo(2 * TARGET, 0)
    // The toolbar leaves the grid in the upper half of the screen.
    const pane = await page.getByTestId('officeview-sheet-pane').boundingBox()
    expect(pane!.y, 'sheet pane top').toBeLessThan(667 / 2)
  })
})
