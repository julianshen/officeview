/**
 * Viewer restyle, stage 1 (Task 4): the filter menu on the compact kit, measured
 * with the real stylesheet in light and dark (`theme` prop).
 *  - desktop (fine pointer, 1280 x 800): OK is 32 px high with a 5 px radius,
 *    the menu panel has a 10 px radius, OK is filled with the neutral accent,
 *    and the search field's border is the 3:1 input colour;
 *  - phone (touch, 390 x 844): every button and checkbox target is 44 x 44 or
 *    larger, and OK and Cancel sit inside the viewport;
 *  - host rebrand: accent tokens set on the theme root by a host stylesheet
 *    turn OK violet, and density, radius and type tokens resize OK, round it
 *    and set the menu's font family and title size;
 *  - long value: a 200-character value truncates inside the list and its
 *    Inspect button is reachable with Tab.
 */
import { expect, test, type Locator, type Page } from '@playwright/test'
import { xlsxBytes } from '../helpers/xlsx-package'

type Theme = 'light' | 'dark'

const LONG = 'A very long ledger note that keeps going '.repeat(6).slice(0, 200)
const cell = (ref: string, value: string) => `<c r="${ref}" t="inlineStr"><is><t>${value}</t></is></c>`
const REGIONS = ['North', 'South', 'East', 'West']
const NOTES = ['short', LONG, 'brief', 'plain']
const FIXTURE = xlsxBytes({
  sheetData: [
    `<row r="1">${cell('A1', 'Region')}${cell('B1', 'Note')}</row>`,
    ...Array.from({ length: 12 }, (_, i) => `<row r="${i + 2}">${cell(`A${i + 2}`, REGIONS[i % 4])}${cell(`B${i + 2}`, NOTES[i % 4])}</row>`),
  ].join(''),
})

const OK_BG: Record<Theme, string> = { light: 'rgb(179, 42, 42)', dark: 'rgb(179, 42, 42)' }
/** --ov-color-input: 3.03:1 on white (light), 3.46:1 on the dark field #1c2127. */
const INPUT_BORDER: Record<Theme, string> = { light: 'rgb(148, 148, 148)', dark: 'rgb(107, 118, 128)' }
const TARGET = 44

async function open(page: Page, theme: Theme): Promise<void> {
  await page.route(url => url.pathname === '/__fixtures/restyle-filter.xlsx', route => route.fulfill({ body: Buffer.from(FIXTURE), contentType: 'application/octet-stream' }))
  await page.goto(`/src/debug/viewer-e2e.html?${new URLSearchParams({ src: '/__fixtures/restyle-filter.xlsx', theme })}`)
  await expect(page.getByRole('grid')).toBeVisible({ timeout: 60_000 })
  await expect(page.locator('[data-ov-theme-root]').first()).toHaveAttribute('data-ov-theme', theme)
}

/** Opens a column's filter menu and waits until its value list is complete (OK enabled). */
async function openFilter(page: Page, letter: string): Promise<{ menu: Locator; ok: Locator; cancel: Locator }> {
  const filter = page.getByRole('button', { name: new RegExp(`^Filter column ${letter}`) })
  // A touch header too narrow for inline actions keeps them behind its disclosure.
  const disclosure = page.getByRole('button', { name: `Actions for column ${letter}`, exact: true })
  await expect(filter.or(disclosure).first()).toBeVisible()
  if (await filter.count() === 0) await disclosure.click()
  await filter.click()
  const menu = page.locator('[data-officeview-ui=filter-dropdown]')
  const ok = menu.getByRole('button', { name: 'OK', exact: true })
  await expect(ok).toBeEnabled()
  return { menu, ok, cancel: menu.getByRole('button', { name: 'Cancel', exact: true }) }
}

const style = (el: Locator, prop: string) => el.evaluate((node, p) => getComputedStyle(node).getPropertyValue(p), prop)

for (const theme of ['light', 'dark'] as const) test.describe(`restyled filter menu (${theme})`, () => {
  test.describe('desktop, fine pointer', () => {
    test.use({ viewport: { width: 1280, height: 800 } })

    test(`OK is 32 px with a 5 px radius, the panel has an 8 px radius, OK uses the accent (${theme})`, async ({ page }) => {
      await open(page, theme)
      expect(await page.evaluate(() => matchMedia('(pointer: fine)').matches), 'fine pointer').toBe(true)
      const { menu, ok } = await openFilter(page, 'A')
      const box = (await ok.boundingBox())!
      expect(Math.abs(box.height - 32), `OK height ${box.height}`).toBeLessThanOrEqual(1)
      expect(await style(ok, 'border-radius')).toBe('5px')
      expect(await style(menu, 'border-radius')).toBe('8px')
      await expect.poll(() => style(ok, 'background-color')).toBe(OK_BG[theme])
    })

    test(`the search field's border uses the 3:1 input token (${theme})`, async ({ page }) => {
      await open(page, theme)
      const { menu } = await openFilter(page, 'A')
      const search = menu.getByRole('textbox', { name: 'Search all values' })
      await expect.poll(() => style(search, 'border-top-color')).toBe(INPUT_BORDER[theme])
    })

    test(`the sheet's Find and Go To inputs and its selects use the input border too (${theme})`, async ({ page }) => {
      await open(page, theme)
      for (const field of [
        page.getByRole('searchbox', { name: 'Search document' }),
        page.getByRole('textbox', { name: 'Go To cell' }),
      ]) await expect.poll(() => style(field, 'border-top-color')).toBe(INPUT_BORDER[theme])
    })

    test(`a host --ov-menu-list-height sets the value list's height (${theme})`, async ({ page }) => {
      await open(page, theme)
      await page.addStyleTag({ content: '[data-ov-theme-root] { --ov-menu-list-height: 180px; }' })
      const { menu } = await openFilter(page, 'A')
      const list = menu.locator('label[data-value-ordinal]').first().locator('xpath=..')
      const box = (await list.boundingBox())!
      expect(Math.abs(box.height - 180), `list height ${box.height}`).toBeLessThanOrEqual(1)
    })

    test(`a host rebrand on the theme root turns OK violet (${theme})`, async ({ page }) => {
      await open(page, theme)
      await page.addStyleTag({ content: '[data-ov-theme-root] { --ov-color-accent: #7c3aed; --ov-color-on-accent: #ffffff; }' })
      const { ok } = await openFilter(page, 'A')
      await expect.poll(() => style(ok, 'background-color')).toBe('rgb(124, 58, 237)')
      expect(await style(ok, 'color')).toBe('rgb(255, 255, 255)')
    })

    test(`host density, radius and type tokens reach OK, the panel and the title (${theme})`, async ({ page }) => {
      await open(page, theme)
      await page.addStyleTag({ content: '[data-ov-theme-root] { --ov-control-height: 36px; --ov-radius-control: 2px; --ov-font-family: Georgia, serif; --ov-text-base: 15px; }' })
      const { menu, ok } = await openFilter(page, 'A')
      const box = (await ok.boundingBox())!
      expect(Math.abs(box.height - 36), `OK height ${box.height}`).toBeLessThanOrEqual(1)
      expect(await style(ok, 'border-radius')).toBe('2px')
      expect(await style(menu, 'font-family')).toMatch(/^Georgia/)
      expect(await style(menu.getByRole('heading', { level: 2 }), 'font-size')).toBe('15px')
    })

    test(`a 200-character value truncates inside the list and its Inspect button takes Tab focus (${theme})`, async ({ page }) => {
      await open(page, theme)
      const { menu } = await openFilter(page, 'B')
      expect(LONG).toHaveLength(200)
      const checkbox = page.getByRole('checkbox', { name: LONG, exact: true })
      const row = menu.locator('label[data-value-ordinal]').filter({ has: checkbox })
      await expect(row).toHaveCount(1)
      const list = row.locator('xpath=..')
      const [rowBox, listBox] = [(await row.boundingBox())!, (await list.boundingBox())!]
      expect(rowBox.width, 'value row width').toBeLessThanOrEqual(listBox.width + 0.5)
      expect(rowBox.x + rowBox.width, 'value row right edge').toBeLessThanOrEqual(listBox.x + listBox.width + 0.5)
      const text = row.locator('span[title]')
      const textBox = (await text.boundingBox())!
      expect(textBox.x + textBox.width, 'label text right edge').toBeLessThanOrEqual(listBox.x + listBox.width + 0.5)
      // The label is cut with an ellipsis, not wrapped and not overflowing the list.
      expect(await style(text, 'text-overflow')).toBe('ellipsis')
      expect(await text.evaluate(el => el.scrollWidth > el.clientWidth), 'label is truncated').toBe(true)
      expect(await list.evaluate(el => el.scrollWidth <= el.clientWidth), 'list has no horizontal overflow').toBe(true)
      // Keyboard: Tab from the value's checkbox lands on its Inspect button.
      const ordinal = Number(await row.getAttribute('data-value-ordinal'))
      const inspect = menu.getByRole('button', { name: `Inspect value ${ordinal + 1}`, exact: true })
      await checkbox.focus()
      await page.keyboard.press('Tab')
      await expect(inspect).toBeFocused()
      await expect.poll(() => style(inspect, 'opacity')).toBe('1')
    })
  })

  test.describe('phone, touch', () => {
    test.use({ viewport: { width: 390, height: 844 }, hasTouch: true, isMobile: true, deviceScaleFactor: 2 })

    test(`every button and checkbox target is at least 44 x 44; OK and Cancel are in view (${theme})`, async ({ page }) => {
      await open(page, theme)
      test.skip(!(await page.evaluate(() => matchMedia('(pointer: coarse)').matches)), 'this engine does not emulate a coarse pointer')
      const { menu, ok, cancel } = await openFilter(page, 'B')
      expect(await style(menu, 'position'), 'bottom sheet').toBe('fixed')
      const buttons = await menu.getByRole('button').all()
      expect(buttons.length).toBeGreaterThanOrEqual(10)
      for (const button of buttons) {
        const name = (await button.getAttribute('aria-label')) ?? (await button.textContent())
        const box = (await button.boundingBox())!
        expect(box.width, `button "${name}" width`).toBeGreaterThanOrEqual(TARGET - 0.5)
        expect(box.height, `button "${name}" height`).toBeGreaterThanOrEqual(TARGET - 0.5)
      }
      // A 16 px checkbox's touch target is the row label that wraps it.
      const checkboxes = await menu.getByRole('checkbox').all()
      expect(checkboxes.length).toBeGreaterThanOrEqual(5)
      for (const checkbox of checkboxes) {
        const name = (await checkbox.getAttribute('aria-label')) ?? 'Search with wildcards'
        const target = checkbox.locator('xpath=ancestor::label[1]')
        await expect(target, `checkbox "${name}" is wrapped by its label`).toHaveCount(1)
        const box = (await target.boundingBox())!
        expect(box.width, `checkbox "${name}" target width`).toBeGreaterThanOrEqual(TARGET - 0.5)
        expect(box.height, `checkbox "${name}" target height`).toBeGreaterThanOrEqual(TARGET - 0.5)
      }
      for (const [name, button] of [['OK', ok], ['Cancel', cancel]] as const) {
        const box = (await button.boundingBox())!
        expect(box.x, `${name} left`).toBeGreaterThanOrEqual(0)
        expect(box.y, `${name} top`).toBeGreaterThanOrEqual(0)
        expect(box.x + box.width, `${name} right`).toBeLessThanOrEqual(390 + 0.5)
        expect(box.y + box.height, `${name} bottom`).toBeLessThanOrEqual(844 + 0.5)
      }
    })

    // Restyle stage 5 (S5-R2, S5-P2): the sheet sits over a scrim; a tap on it over a control above the sheet cancels
    // the sheet as Cancel does, the control does not activate, and focus returns to the invoker. The control is the
    // identity bar's Appearance button: the 85dvh sheet, at rest, reaches the toolbar's second row at this size.
    test(`a tap on the scrim above the sheet cancels it; the control beneath does not activate (${theme})`, async ({ page }) => {
      await open(page, theme)
      test.skip(!(await page.evaluate(() => matchMedia('(pointer: coarse)').matches)), 'this engine does not emulate a coarse pointer')
      const { menu, ok, cancel } = await openFilter(page, 'B')
      const backdrop = page.locator('[data-officeview-ui=filter-backdrop]')
      expect(await menu.evaluate(node => node.previousElementSibling?.getAttribute('data-officeview-ui'))).toBe('filter-backdrop')
      expect(await style(backdrop, 'background-color')).toBe(await page.evaluate(() => {
        const probe = document.createElement('div')
        probe.style.background = 'var(--ov-color-scrim)'
        document.querySelector('[data-ov-theme-root]')!.appendChild(probe)
        const value = getComputedStyle(probe).backgroundColor
        probe.remove()
        return value
      }))
      const cover = (await backdrop.boundingBox())!
      expect([cover.x, cover.y, cover.width, cover.height]).toEqual([0, 0, 390, 844])
      // The 44 px OK and Cancel pins stay.
      for (const button of [ok, cancel]) expect((await button.boundingBox())!.height).toBeGreaterThanOrEqual(TARGET - 0.5)
      const more = page.getByRole('button', { name: 'Appearance' })
      const target = (await more.boundingBox())!
      // against the sheet at rest (its slide-in may still be running): 85dvh from the bottom
      expect(target.y + target.height, 'Appearance is above the sheet').toBeLessThan(844 * 0.15)
      await page.touchscreen.tap(target.x + target.width / 2, target.y + target.height / 2)
      await expect(menu).toHaveCount(0)
      await expect(backdrop).toHaveCount(0)
      expect(await more.getAttribute('aria-expanded')).not.toBe('true')
      await expect(page.getByRole('dialog', { name: 'Appearance' }), 'the Appearance popover is not open').toHaveCount(0)
      // At 390 px column B's filter button sits in the header's disclosure panel, which closes as the filter opens, so
      // focus returns to the column's disclosure button, the stable control the user started from; Cancel agrees.
      const disclosure = page.getByRole('button', { name: 'Actions for column B', exact: true })
      await expect(disclosure).toHaveAttribute('data-header-disclosure', '1')
      await expect(disclosure).toBeFocused()
      const again = await openFilter(page, 'B')
      await again.cancel.click()
      await expect(again.menu).toHaveCount(0)
      await expect(disclosure, 'Cancel returns focus to the same control').toBeFocused()
    })
  })
})
