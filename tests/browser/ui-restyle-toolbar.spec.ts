/**
 * Viewer restyle, stage 2 (Task 3): the sheet toolbar as one row, measured with
 * the real stylesheet.
 *  - desktop (fine pointer, 1280 px): one row whose height is the control
 *    height + 12 px; typing in the name box and clicking Go To navigates (the
 *    button keeps focus in the box, so the edit is not reverted first);
 *  - phone (touch, 390 px): nothing scrolls horizontally, every target is at
 *    least 44 px, and the open More sheet actions menu stays in the viewport;
 *  - dark: the name box border is the 3:1 input colour.
 */
import { expect, test, type Page } from '@playwright/test'
import { ensureFixtures, openViewer } from './viewer-e2e'

const TARGET = 44
const toolbar = (page: Page) => page.locator('[data-officeview-ui=sheet-toolbar]')
const nameBox = (page: Page) => page.getByRole('textbox', { name: 'Go To cell' })

test.beforeAll(async () => { await ensureFixtures() })

test.describe('one-row toolbar, desktop', () => {
  test.use({ viewport: { width: 1280, height: 800 } })
  test('one row, control height + 12 px; Go To by click navigates', async ({ page }) => {
    await openViewer(page, 'f2-1k.xlsx')
    const facts = await toolbar(page).evaluate(el => {
      const control = parseFloat(getComputedStyle(el).getPropertyValue('--ov-control-height'))
      const box = el.getBoundingClientRect()
      const tops = [...el.children].filter(c => c.getBoundingClientRect().width > 0).map(c => { const b = c.getBoundingClientRect(); return b.top + b.height / 2 })
      return { control, height: box.height, centres: tops, scroll: el.scrollWidth - el.clientWidth }
    })
    expect(facts.control).toBe(30)
    expect(Math.abs(facts.height - (facts.control + 12))).toBeLessThanOrEqual(1)
    // One row: every child is centred on the same line.
    for (const c of facts.centres) expect(Math.abs(c - facts.centres[0])).toBeLessThanOrEqual(1)
    expect(facts.scroll).toBeLessThanOrEqual(0)
    await nameBox(page).fill('C5')
    await page.getByRole('button', { name: 'Go To' }).click()
    await expect(nameBox(page)).toHaveValue('C5')
    await expect(page.getByRole('grid')).toHaveAttribute('aria-activedescendant', /.+/)
  })
})

test.describe('one-row toolbar, phone', () => {
  test.use({ viewport: { width: 390, height: 844 }, hasTouch: true, isMobile: true })
  test('no horizontal scroll, 44 px targets, the menu stays in the viewport', async ({ page }) => {
    await openViewer(page, 'f2-1k.xlsx')
    test.skip(!(await page.evaluate(() => matchMedia('(pointer: coarse)').matches)), 'this engine does not emulate a coarse pointer')
    const facts = await page.evaluate(() => {
      const bar = document.querySelector('[data-officeview-ui=sheet-toolbar]') as HTMLElement
      const targets = [...bar.querySelectorAll<HTMLElement>('button, input')].filter(el => el.getBoundingClientRect().width > 0)
        .map(el => ({ name: el.getAttribute('aria-label') ?? el.textContent ?? '', w: el.getBoundingClientRect().width, h: el.getBoundingClientRect().height, right: el.getBoundingClientRect().right }))
      const widths = [...bar.children].map(c => `${c.getAttribute('data-officeview-ui') ?? c.tagName.toLowerCase()}:${c.getBoundingClientRect().width.toFixed(1)}`)
      return { bar: bar.scrollWidth - bar.clientWidth, doc: document.documentElement.scrollWidth - document.documentElement.clientWidth, targets, widths, viewport: innerWidth }
    })
    test.info().annotations.push({ type: 'toolbar children (390 px touch)', description: facts.widths.join(' ') })
    expect(facts.bar, `toolbar scrolls horizontally: ${facts.widths.join(' ')}`).toBeLessThanOrEqual(0)
    expect(facts.doc, 'page scrolls horizontally').toBeLessThanOrEqual(0)
    for (const t of facts.targets) {
      expect(t.h, `${t.name} height`).toBeGreaterThanOrEqual(TARGET - 0.5)
      expect(t.w, `${t.name} width`).toBeGreaterThanOrEqual(TARGET - 0.5)
      expect(t.right, `${t.name} inside the viewport`).toBeLessThanOrEqual(facts.viewport + 0.5)
    }
    await page.getByRole('button', { name: 'More sheet actions' }).click()
    const menu = page.getByRole('menu', { name: 'More sheet actions' })
    await expect(menu).toBeVisible()
    const box = (await menu.boundingBox())!
    expect(box.x).toBeGreaterThanOrEqual(0)
    expect(box.x + box.width).toBeLessThanOrEqual(390 + 0.5)
    expect(box.y + box.height).toBeLessThanOrEqual(844 + 0.5)
    for (const item of await menu.locator('[role^=menuitem]').all()) {
      const b = (await item.boundingBox())!
      expect(b.height, 'menu item height').toBeGreaterThanOrEqual(TARGET - 0.5)
    }
  })
})

test.describe('one-row toolbar, dark', () => {
  test.use({ viewport: { width: 1280, height: 800 } })
  test('the name box border is the 3:1 input colour', async ({ page }) => {
    await page.emulateMedia({ colorScheme: 'dark' })
    await openViewer(page, 'f2-1k.xlsx')
    expect(await nameBox(page).evaluate(el => getComputedStyle(el).borderTopColor)).toBe('rgb(113, 113, 122)')
  })
})

test.describe('toolbar, 240 px viewer', () => {
  test.use({ viewport: { width: 240, height: 700 } })
  test('no horizontal overflow and every control reachable, with a search status shown', async ({ page }) => {
    await openViewer(page, 'f2-1k.xlsx')
    await page.getByRole('searchbox', { name: 'Search document' }).fill('a')
    await expect(page.getByTestId('officeview-search-status')).toContainText('of')
    const facts = await page.evaluate(() => {
      const bar = document.querySelector('[data-officeview-ui=sheet-toolbar]') as HTMLElement
      const controls = [...bar.querySelectorAll<HTMLElement>('button, input')].map(el => {
        const b = el.getBoundingClientRect()
        const hit = document.elementFromPoint(b.left + b.width / 2, b.top + b.height / 2)
        return { name: el.getAttribute('aria-label') ?? el.textContent ?? '', left: b.left, right: b.right, width: b.width, hit: Boolean(hit && (hit === el || el.contains(hit))) }
      })
      const children = [...bar.querySelectorAll<HTMLElement>('*')].filter(el => !el.closest('svg')).map(el => ({ ui: el.getAttribute('data-officeview-ui') ?? el.tagName, over: el.scrollWidth - el.clientWidth, overflow: getComputedStyle(el).overflowX }))
      return { bar: bar.scrollWidth - bar.clientWidth, doc: document.documentElement.scrollWidth - document.documentElement.clientWidth, controls, spill: children.filter(c => c.over > 0 && c.overflow === 'visible') }
    })
    expect(facts.bar, 'toolbar overflows sideways').toBeLessThanOrEqual(0)
    expect(facts.doc, 'page scrolls sideways').toBeLessThanOrEqual(0)
    expect(facts.spill, 'a toolbar part spills past its box').toEqual([])
    // Find's input keeps its 120 px floor; the row wraps and the status truncates instead.
    expect((await page.getByRole('searchbox', { name: 'Search document' }).boundingBox())!.width, 'Find input floor').toBeGreaterThanOrEqual(120 - 0.5)
    for (const c of facts.controls) {
      expect(c.left, `${c.name} left`).toBeGreaterThanOrEqual(-0.5)
      expect(c.right, `${c.name} right`).toBeLessThanOrEqual(240.5)
      expect(c.width, `${c.name} width`).toBeGreaterThan(0)
      expect(c.hit, `${c.name} reachable at its centre`).toBe(true)
    }
  })
})
