/**
 * Selecting a range by touch in the interactive sheet viewer: a tap selects a cell, and the selection's two corner
 * handles drag it into a range, at phone and tablet sizes with touch emulation.
 *
 * Chromium gets real touch input (tests/browser/touch.ts). Playwright's WebKit build runs the same steps with
 * dispatched pointer events; it is not Safari, and nothing here is device evidence.
 */
import { expect, test, type Page } from '@playwright/test'
import { activeCell, ensureFixtures, openViewer, status } from './viewer-e2e'
import { finger } from './touch'

const handle = (page: Page, corner: 'first' | 'last') => page.locator(`[data-officeview-ui="range-handle"][data-corner="${corner}"]`)
const handles = (page: Page) => page.locator('[data-officeview-ui="range-handle"]')
const centre = async (page: Page, corner: 'first' | 'last') => { const b = (await handle(page, corner).boundingBox())!; return { x: b.x + b.width / 2, y: b.y + b.height / 2 } }
/** The cells' box: where the range handles live. */
const cells = async (page: Page) => (await page.locator('[data-officeview-range-handles]').boundingBox())!
const address = async (page: Page) => (await activeCell(page))?.label.split(',')[0]

for (const viewport of [{ width: 390, height: 844 }, { width: 834, height: 1194 }]) {
  test.describe(`${viewport.width}x${viewport.height} touch viewport`, () => {
    test.use({ viewport, hasTouch: true, isMobile: true, deviceScaleFactor: 2 })
    test.beforeAll(async () => { await ensureFixtures() })

    test('a tap selects a cell with two 44px corner handles; dragging the last one selects a range', async ({ page }) => {
      await openViewer(page, 'f1-small.xlsx')
      test.skip(!(await page.evaluate(() => matchMedia('(pointer: coarse)').matches)), 'this engine does not emulate a coarse pointer')
      const grid = (await page.getByRole('grid').boundingBox())!
      const f = await finger(page)
      // First a cell, so the handles' layer is there to measure.
      await f.down(grid.x + grid.width / 2, grid.y + grid.height / 2); await f.up()
      await expect(handles(page)).toHaveCount(2)
      const box = await cells(page)
      // B3: second column, third row of the default 64x20 grid.
      await f.down(box.x + 64 + 30, box.y + 40 + 10); await f.up()
      await expect.poll(() => address(page)).toBe('B3')
      for (const corner of ['first', 'last'] as const) {
        const b = (await handle(page, corner).boundingBox())!
        expect(b.width, corner).toBeGreaterThanOrEqual(44)
        expect(b.height, corner).toBeGreaterThanOrEqual(44)
      }
      const first = await centre(page, 'first'), last = await centre(page, 'last')
      expect(Math.abs(first.x - (box.x + 64))).toBeLessThan(1.5)
      expect(Math.abs(first.y - (box.y + 40))).toBeLessThan(1.5)
      expect(Math.abs(last.x - (box.x + 128))).toBeLessThan(1.5)
      expect(Math.abs(last.y - (box.y + 60))).toBeLessThan(1.5)

      // Two columns right and four rows down: B3:D7.
      await f.down(last.x, last.y)
      await f.move(last.x + 128, last.y + 80, 10)
      await f.up()
      await expect(status(page)).toContainText('selected B3:D7')
      const moved = await centre(page, 'last'), kept = await centre(page, 'first')
      expect(Math.abs(moved.x - (last.x + 128))).toBeLessThan(1.5)
      expect(Math.abs(moved.y - (last.y + 80))).toBeLessThan(1.5)
      expect(Math.abs(kept.x - first.x)).toBeLessThan(1.5)
      expect(Math.abs(kept.y - first.y)).toBeLessThan(1.5)

      // The first handle moves the other corner, from the last one (the status names the fixed corner first): D7:A2.
      await f.down(kept.x, kept.y)
      await f.move(kept.x - 50, kept.y - 15, 6)
      await f.up()
      await expect(status(page)).toContainText('selected D7:A2')
    })

    test('a tap on a handle is a tap on the cell under it', async ({ page }) => {
      await openViewer(page, 'f1-small.xlsx')
      test.skip(!(await page.evaluate(() => matchMedia('(pointer: coarse)').matches)), 'this engine does not emulate a coarse pointer')
      const grid = (await page.getByRole('grid').boundingBox())!
      const f = await finger(page)
      await f.down(grid.x + grid.width / 2, grid.y + grid.height / 2); await f.up()
      const box = await cells(page)
      await f.down(box.x + 64 + 30, box.y + 40 + 10); await f.up()
      await expect.poll(() => address(page)).toBe('B3')
      // Inside the last handle's target, over C4.
      const last = await centre(page, 'last')
      await f.down(last.x + 12, last.y + 8); await f.up()
      await expect.poll(() => address(page)).toBe('C4')
    })

    test('a handle held at the bottom edge scrolls the sheet and the range follows', async ({ page }) => {
      await openViewer(page, 'f1-small.xlsx')
      test.skip(!(await page.evaluate(() => matchMedia('(pointer: coarse)').matches)), 'this engine does not emulate a coarse pointer')
      const grid = (await page.getByRole('grid').boundingBox())!
      const f = await finger(page)
      await f.down(grid.x + grid.width / 2, grid.y + grid.height / 2); await f.up()
      const box = await cells(page)
      await f.down(box.x + 64 + 30, box.y + 40 + 10); await f.up()
      await expect.poll(() => address(page)).toBe('B3')
      const last = await centre(page, 'last')
      const rowsInView = Math.floor(box.height / 20)
      await f.down(last.x, last.y)
      await f.move(last.x, box.y + box.height - 4, 10)
      // Past the last row that was in view: only a scrolled sheet gets there.
      await expect.poll(async () => Number(/^B(\d+)$/.exec((await address(page)) ?? '')?.[1] ?? 0), { timeout: 15_000 }).toBeGreaterThan(rowsInView + 10)
      await f.up()
      const settled = await address(page)
      await page.waitForTimeout(250)
      expect(await address(page)).toBe(settled)
      await expect(status(page)).toContainText(`selected B3:${settled}`)
    })

    test('a swipe over the cells still scrolls the sheet and leaves the selection alone', async ({ page }) => {
      await openViewer(page, 'f1-small.xlsx')
      const f = await finger(page)
      test.skip(!f.native, 'native scrolling needs real touch input (Chromium)')
      const grid = (await page.getByRole('grid').boundingBox())!
      await f.down(grid.x + grid.width / 2, grid.y + grid.height / 2); await f.up()
      const before = await address(page)
      const rowHeader = page.getByRole('rowheader').first()
      const firstRow = await rowHeader.textContent()
      await f.down(grid.x + grid.width / 2, grid.y + grid.height * 0.8)
      await f.move(grid.x + grid.width / 2, grid.y + grid.height * 0.3, 10)
      await f.up()
      await expect.poll(() => page.getByRole('rowheader').first().textContent()).not.toBe(firstRow)
      expect(await address(page)).toBe(before)
    })
  })
}

test.describe('desktop 1280x800, mouse', () => {
  test.use({ viewport: { width: 1280, height: 800 } })
  test.beforeAll(async () => { await ensureFixtures() })
  test('a fine pointer gets no range handles', async ({ page }) => {
    await openViewer(page, 'f1-small.xlsx')
    const grid = (await page.getByRole('grid').boundingBox())!
    await page.mouse.click(grid.x + 200, grid.y + 200)
    await expect.poll(() => activeCell(page)).not.toBeNull()
    await expect(handles(page)).toHaveCount(0)
  })
})
