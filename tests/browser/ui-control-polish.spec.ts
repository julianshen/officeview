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
/** The background once the control's colour transitions have run. */
const settledFill = (el: Locator) => el.evaluate(async (node) => {
  await Promise.allSettled(node.getAnimations().map((animation) => animation.finished))
  return getComputedStyle(node).backgroundColor
})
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
    for (const select of [dialog.getByRole('combobox', { name: 'Filter method' })]) {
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
    await expect(ok).toBeEnabled()
    expect(await settledFill(ok), 'an enabled OK is filled with the accent').toBe(await accent(page))
    // Force the disabled state the dialog shows while busy or invalid.
    await ok.evaluate((el) => { (el as HTMLButtonElement).disabled = true })
    expect(await settledFill(ok), 'a disabled OK is not').toBe(await token(page, '--ov-color-hover'))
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
    // Focus outlines use the ring token: the accent's signal tier in dark (#d75353).
    const ring = await token(page, '--ov-color-ring')
    expect(ring).toBe('rgb(215, 83, 83)')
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

// Restyle stage 5 (S5-R7, recon §3): the header cell clips its overflow, so header buttons and the grid draw the kit
// ring 2 px inside their box. The recon measured sales-ledger.xlsx on the site; column B of f2-1k.xlsx has the same
// shape (three 16 px actions beside the letter) and is a viewer fixture.
test.describe('inset focus rings (browser)', () => {
  test.beforeAll(async () => { await ensureFixtures() })

  const ringBox = (el: Locator) => el.evaluate((node) => {
    const cs = getComputedStyle(node), grow = parseFloat(cs.outlineWidth) + parseFloat(cs.outlineOffset), b = node.getBoundingClientRect()
    return { left: b.left - grow, top: b.top - grow, right: b.right + grow, bottom: b.bottom + grow }
  })

  test('the header "…" ring is drawn inside its header cell on the ring token, light and dark (browser)', async ({ page }) => {
    await page.setViewportSize({ width: 1280, height: 800 })
    await openViewer(page, 'f2-1k.xlsx')
    const more = page.getByRole('button', { name: 'More sort options for B' })
    await page.getByRole('columnheader', { name: /^Column B/ }).hover()
    await more.click()
    await expect(page.getByRole('dialog', { name: 'Sort worksheet' })).toBeVisible()
    await page.keyboard.press('Escape')
    await expect(more).toBeFocused()
    expect(await more.evaluate((el) => el.matches(':focus-visible'))).toBe(true)
    await expect(more).toHaveCSS('outline-style', 'solid')
    await expect(more).toHaveCSS('outline-width', '2px')
    await expect(more).toHaveCSS('outline-offset', '-2px')
    const ring = await ringBox(more)
    const cell = await page.getByRole('columnheader', { name: /^Column B/ }).evaluate((el) => el.getBoundingClientRect().toJSON() as DOMRect)
    expect(ring.left).toBeGreaterThanOrEqual(cell.left - 0.5)
    expect(ring.top).toBeGreaterThanOrEqual(cell.top - 0.5)
    expect(ring.right).toBeLessThanOrEqual(cell.right + 0.5)
    expect(ring.bottom).toBeLessThanOrEqual(cell.bottom + 0.5)
    expect(await token(page, '--ov-color-ring')).toBe('rgb(179, 42, 42)')
    await expect(more).toHaveCSS('outline-color', 'rgb(179, 42, 42)')
    await page.locator('[data-ov-theme-root]').first().evaluate((root) => root.setAttribute('data-ov-theme', 'dark'))
    await expect(more).toBeFocused()
    expect(await token(page, '--ov-color-ring')).toBe('rgb(215, 83, 83)')
    await expect(more).toHaveCSS('outline-color', 'rgb(215, 83, 83)')
    await page.screenshot({ path: test.info().outputPath('header-more-ring.png'), clip: { x: cell.left - 20, y: cell.top - 10, width: cell.width + 40, height: cell.height + 20 } })
  })

  // Ruling S5-C1: the ring must paint. Pixels 1 px inside each edge of the grid, under the header row (z 2), the
  // row headers and the cells, read the ring colour from a screenshot.
  test('the keyboard-focused grid paints a 2 px ring on the ring token above its own layers (browser)', async ({ page }) => {
    await page.setViewportSize({ width: 1280, height: 800 })
    await openViewer(page, 'f2-1k.xlsx')
    const grid = page.getByRole('grid')
    for (let i = 0; i < 40 && !(await grid.evaluate((el) => el === document.activeElement)); i++) await page.keyboard.press('Tab')
    await expect(grid).toBeFocused()
    expect(await grid.evaluate((el) => el.matches(':focus-visible'))).toBe(true)
    const ring = await token(page, '--ov-color-ring')
    expect(ring).toBe('rgb(179, 42, 42)')
    const box = (await grid.boundingBox())!
    const png = await page.screenshot({ path: test.info().outputPath('grid-ring.png') })
    const points = [
      { edge: 'top (header row)', x: box.x + box.width / 2, y: box.y + 1 },
      { edge: 'left (row headers)', x: box.x + 1, y: box.y + box.height / 2 },
      { edge: 'right (cells)', x: box.x + box.width - 1.5, y: box.y + box.height / 2 },
      { edge: 'bottom (cells)', x: box.x + box.width / 2, y: box.y + box.height - 1.5 },
    ]
    const pixels = await page.evaluate(async ({ b64, points }) => {
      const img = new Image()
      img.src = `data:image/png;base64,${b64}`
      await img.decode()
      const canvas = document.createElement('canvas')
      canvas.width = img.width
      canvas.height = img.height
      const ctx = canvas.getContext('2d')!
      ctx.drawImage(img, 0, 0)
      return points.map((p) => { const d = ctx.getImageData(Math.floor(p.x), Math.floor(p.y), 1, 1).data; return { edge: p.edge, rgb: `rgb(${d[0]}, ${d[1]}, ${d[2]})` } })
    }, { b64: png.toString('base64'), points })
    expect(pixels).toEqual(points.map((p) => ({ edge: p.edge, rgb: ring })))
    const after = await grid.evaluate((el) => { const cs = getComputedStyle(el, '::after'); return { content: cs.content, width: cs.borderTopWidth, style: cs.borderTopStyle, color: cs.borderTopColor, events: cs.pointerEvents } })
    expect(after).toEqual({ content: '""', width: '2px', style: 'solid', color: ring, events: 'none' })
    // The ring takes no hit: a click 1 px inside the top edge still lands on the header row.
    expect(await page.evaluate(({ x, y }) => document.elementFromPoint(x, y)?.closest('[data-officeview-ui=grid-headers]') != null, { x: points[0].x, y: points[0].y })).toBe(true)
  })
})
