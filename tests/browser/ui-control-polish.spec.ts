/**
 * Task 8 fix round 1: sheet dialog and toolbar control polish, asserted with
 * the real stylesheet (Chromium + WebKit).
 *  - native selects draw a dropdown chevron and reserve room for it;
 *  - a disabled primary button (OK) carries no accent fill;
 *  - neighbouring dialog buttons do not touch;
 *  - the focused dialog input shows the focus ring (--ov-color-ring) in the dark theme.
 */
import { expect, test, type Locator, type Page } from '@playwright/test'
import { ensureFixtures, goTo, openViewer } from './viewer-e2e'

const css = (el: Locator, prop: string) => el.evaluate((node, p) => getComputedStyle(node).getPropertyValue(p), prop)
/** A theme token resolved on the theme root, as a computed rgb() colour. */
const token = (page: Page, name: string) => page.locator('[data-ov-theme-root]').first().evaluate((root, n) => {
  const probe = document.createElement('span')
  probe.style.color = `var(${n})`
  root.append(probe)
  const value = getComputedStyle(probe).color
  probe.remove()
  return value
}, name)
const accent = (page: Page) => token(page, '--ov-color-accent')

test.describe('sheet control polish (browser)', () => {
  test.beforeAll(async () => { await ensureFixtures() })

  test('selects draw a chevron with room for it (browser)', async ({ page }) => {
    await page.setViewportSize({ width: 1280, height: 800 })
    await openViewer(page, 'f2-1k.xlsx')
    await page.getByRole('button', { name: /^Filter column A/ }).click()
    const dialog = page.getByRole('dialog', { name: 'Column filter' })
    for (const select of [page.getByRole('combobox', { name: 'Worksheet' }), page.getByRole('combobox', { name: 'Address space' }), dialog.getByRole('combobox', { name: 'Filter method' })]) {
      expect(await css(select, 'background-image')).toContain('linear-gradient')
      expect(parseFloat(await css(select, 'padding-right'))).toBeGreaterThanOrEqual(20)
      expect(await css(select, 'background-repeat')).toContain('no-repeat')
    }
  })

  test('disabled OK has no accent fill and dialog buttons keep a gap (browser)', async ({ page }) => {
    await page.setViewportSize({ width: 1280, height: 800 })
    await openViewer(page, 'f2-1k.xlsx')
    await page.getByRole('button', { name: /^Filter column A/ }).click()
    const dialog = page.getByRole('dialog', { name: 'Column filter' })
    const ok = dialog.getByRole('button', { name: 'OK' })
    const cancel = dialog.getByRole('button', { name: 'Cancel' })
    await expect(ok).toBeVisible()
    const enabledBg = await ok.evaluate((el) => (el as HTMLButtonElement).disabled ? null : getComputedStyle(el).backgroundColor)
    // Force the disabled state the dialog shows while busy or invalid.
    await ok.evaluate((el) => { (el as HTMLButtonElement).disabled = true })
    const disabledBg = await css(ok, 'background-color')
    expect(disabledBg).not.toBe(await accent(page))
    if (enabledBg) expect(disabledBg).not.toBe(enabledBg)
    // The footer reads Cancel then OK, with OK rightmost.
    const [c, o] = [await cancel.boundingBox(), await ok.boundingBox()]
    expect(o!.x - (c!.x + c!.width), 'Cancel to OK gap').toBeGreaterThanOrEqual(4)
    // Sort actions are stacked menu rows: Sort descending sits below Sort ascending without overlapping it.
    const asc = await dialog.getByRole('button', { name: 'Sort ascending' }).boundingBox()
    const desc = await dialog.getByRole('button', { name: 'Sort descending' }).boundingBox()
    expect(desc!.y, 'sort rows do not overlap').toBeGreaterThanOrEqual(asc!.y + asc!.height)
  })

  test('the focused dialog input shows the focus ring in the dark theme (browser)', async ({ page }) => {
    await page.emulateMedia({ colorScheme: 'dark' })
    // A narrow pane turns the filter dropdown into the bottom sheet.
    await page.setViewportSize({ width: 600, height: 800 })
    await openViewer(page, 'f2-1k.xlsx')
    await page.locator('[data-ov-theme-root]').first().evaluate((root) => root.setAttribute('data-ov-theme', 'dark'))
    await page.getByRole('button', { name: /^Filter column A/ }).click()
    expect(await page.locator('[data-officeview-ui="filter-dropdown"]').evaluate((el) => getComputedStyle(el).position)).toBe('fixed')
    const search = page.getByRole('textbox', { name: 'Search all values' })
    await search.focus()
    await expect.poll(() => css(search, 'outline-style')).toBe('solid')
    // Focus outlines use the ring token (dark #a1a1aa), not the accent.
    const ring = await token(page, '--ov-color-ring')
    expect(ring).toBe('rgb(161, 161, 170)')
    expect(await css(search, 'outline-color')).toBe(ring)
  })
})

test.describe('desktop column header actions (browser)', () => {
  test.beforeAll(async () => { await ensureFixtures() })

  test('idle header actions stay quiet until hover or focus; an active filter stays visible (browser)', async ({ page }) => {
    await page.setViewportSize({ width: 1280, height: 800 })
    await openViewer(page, 'f2-1k.xlsx')
    const sortB = page.getByRole('button', { name: 'Cycle sort column B' })
    const opacity = (name: string | RegExp) => page.getByRole('button', { name }).evaluate((el) => getComputedStyle(el).opacity)
    await page.mouse.move(5, 790)
    await expect.poll(() => opacity('Cycle sort column B')).toBe('0')
    expect(await opacity(/^Filter column B/)).toBe('0')
    expect(await opacity('More sort options for B')).toBe('0')
    await page.getByRole('columnheader', { name: /^Column B/ }).hover()
    await expect.poll(() => opacity('Cycle sort column B')).toBe('1')
    // Keyboard (F2 control mode, then Tab to the sort action) reveals it.
    await page.mouse.move(5, 790)
    await goTo(page, 'B2')
    await page.getByRole('grid').focus()
    await page.keyboard.press('F2')
    await page.keyboard.press('Tab')
    await expect(sortB).toBeFocused()
    await expect.poll(() => opacity('Cycle sort column B')).toBe('1')
    await page.keyboard.press('Escape')
    // An applied filter keeps its funnel visible without hover.
    await page.getByRole('button', { name: /^Filter column D/ }).click()
    const dialog = page.getByRole('dialog', { name: 'Column filter' })
    await dialog.getByRole('button', { name: 'Deselect All', exact: true }).click()
    await dialog.getByRole('checkbox', { name: 'alpha', exact: true }).check()
    await dialog.getByRole('button', { name: 'OK' }).click()
    await expect(dialog).toBeHidden()
    await page.mouse.move(5, 790)
    await page.locator('body').evaluate(() => (document.activeElement as HTMLElement | null)?.blur())
    await expect.poll(() => opacity(/^Filter column D/)).toBe('1')
  })
})
