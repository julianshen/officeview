/**
 * Viewer restyle, stage 3 (Task 2): the PivotTable Fields list on the compact kit, measured with the real stylesheet.
 * The workbook is the Excel-saved fixture tests/fixtures/xlsx-pivots/pivot-layout-compact.xlsx (also used by
 * xlsx-pivots.spec.ts), routed from disk; the list opens from the toolbar's "Pivot fields" button.
 *  - docked (fine pointer, 1280 x 800): every button, select and text input has a visible boundary, unless it is a
 *    ghost button whose background changes on hover; the panel does not scroll sideways; the footer is not covered;
 *  - phone (touch, 390 x 844): every target is at least 44 x 44 (a checkbox's target is its row label), the footer
 *    is inside the viewport, the backdrop paints the scrim token, and Tab stays inside the sheet;
 *  - zoom controls (S3-R5): with the list docked, the floating zoom controls sit inside the grid pane and clear of the list;
 *  - sticky footers (S3-R6): scrolled to the middle, the field list's and the field menu's bottom sheets keep their
 *    footer flush with the sheet's bottom edge, so no content shows beneath it, and both footer buttons in full view;
 *  - dark: the panel paints the surface token (#18181b) and the selects the dark input border;
 *  - value settings, dark (Task 3): opened from a Values chip's Actions select, the panel paints the dark surface, the
 *    active tab's underline is the accent token, ArrowRight moves to and selects the next tab, a blank Custom Name's
 *    error paints the error token, the footer meets the panel's bottom edge, and Escape returns focus to the select;
 *  - value settings, short viewport (S3-R6): at 1280 x 420 the dialog scrolls; scrolled to the middle, its footer
 *    meets the panel's bottom edge with Cancel and OK in view;
 *  - group dialog, dark (Task 3): on interaction/s4-group-date-single-months.xlsx, opened from an Actions select's
 *    Group… option, the panel paints the dark surface, the inputs the dark input border, the footer reads Cancel then
 *    OK, Shift+Tab from the first checkbox wraps to OK, and Escape returns focus to the select;
 *  - slicer and timeline controls, dark (Task 4, S3-R2): on slicer-light1.xlsx and timeline-light1-months.xlsx they sit on
 *    the white paper, so they keep fixed paper-context colours: the Timeline level select paints a white fill, the
 *    #8b8b93 border and a #3f3f46 chevron (not the dark theme's light icon colour), the Clear timeline selection
 *    button its #888 border, the slicer's Clear Filter its #8a8886 border, all with the 4 px item radius, and a
 *    keyboard-focused control draws the ring outline in the paper's #71717a (rgb(113,113,122)) in dark mode, a slicer item's
 *    ring being drawn inside its box;
 *  - long names: the fixture's field names are short, so a 60-character name is written into a field row's name and
 *    a chip's name after the list opens; both truncate and the panel still does not scroll sideways, docked and phone.
 */
import { readFileSync } from 'node:fs'
import { fileURLToPath } from 'node:url'
import { expect, test, type Locator, type Page } from '@playwright/test'

type Theme = 'light' | 'dark'

const FIXTURE = readFileSync(fileURLToPath(new URL('../fixtures/xlsx-pivots/pivot-layout-compact.xlsx', import.meta.url)))
const TARGET = 44
/** --ov-color-surface in dark. */
const DARK_SURFACE = 'rgb(24, 24, 27)'
/** --ov-color-input: 3.38:1 on white (light), 4.12:1 on #09090b (dark). */
const INPUT_BORDER: Record<Theme, string> = { light: 'rgb(139, 139, 147)', dark: 'rgb(113, 113, 122)' }

const GROUP_FIXTURE = readFileSync(fileURLToPath(new URL('../fixtures/xlsx-pivots/interaction/s4-group-date-single-months.xlsx', import.meta.url)))

async function openFieldList(page: Page, theme: Theme, body: Buffer = FIXTURE): Promise<Locator> {
  await page.route(url => url.pathname === '/__fixtures/restyle-pivots.xlsx', route => route.fulfill({ body, contentType: 'application/octet-stream' }))
  await page.goto(`/src/debug/viewer-e2e.html?${new URLSearchParams({ src: '/__fixtures/restyle-pivots.xlsx', theme })}`)
  await expect(page.getByRole('grid')).toBeVisible({ timeout: 60_000 })
  await expect(page.locator('[data-ov-theme-root]').first()).toHaveAttribute('data-ov-theme', theme)
  await page.getByRole('button', { name: 'Pivot fields' }).click({ timeout: 30_000 })
  const list = page.locator('[data-officeview-ui=pivot-field-list]')
  await expect(list).toBeVisible()
  await expect(list.getByRole('checkbox').first()).toBeVisible()
  return list
}

const style = (el: Locator, prop: string) => el.evaluate((node, p) => getComputedStyle(node).getPropertyValue(p), prop)

/** A token's value as a computed colour, resolved under the theme root. */
const tokenColour = (page: Page, token: string) => page.evaluate(name => {
  const probe = document.createElement('div')
  probe.style.background = `var(${name})`
  document.querySelector('[data-ov-theme-root]')!.appendChild(probe)
  const value = getComputedStyle(probe).backgroundColor
  probe.remove()
  return value
}, token)

const LONG = 'A field name that runs on for sixty characters to test trims'

/** Writes LONG into the first field row's name and the first Rows chip's name; true for each span that truncates. */
const injectLongNames = (list: Locator) => list.evaluate((root, text) => {
  const rowName = root.querySelector<HTMLElement>('label input[type="checkbox"] + span')!
  const rows = root.querySelector<HTMLElement>('fieldset[aria-label="Rows"]')!
  const chipName = rows.querySelector<HTMLElement>('[draggable="true"] > span')!
  return [rowName, chipName].map(span => { span.textContent = text; return span.scrollWidth > span.clientWidth })
}, LONG)

type Box = { x: number; y: number; width: number; height: number }
const inside = (a: Box, b: Box) => a.x >= b.x - 0.5 && a.y >= b.y - 0.5 && a.x + a.width <= b.x + b.width + 0.5 && a.y + a.height <= b.y + b.height + 0.5
const intersects = (a: Box, b: Box) => a.x < b.x + b.width && b.x < a.x + a.width && a.y < b.y + b.height && b.y < a.y + a.height

/** Scrolls a bottom sheet to the middle, then checks its footer meets the sheet's bottom edge and its buttons are in view. */
async function footerFlushMidScroll(sheet: Locator, footer: Locator, buttons: Locator[]): Promise<void> {
  const range = await sheet.evaluate(node => node.scrollHeight - node.clientHeight)
  expect(range, 'the sheet scrolls').toBeGreaterThan(40)
  await sheet.evaluate(node => { node.scrollTop = Math.round((node.scrollHeight - node.clientHeight) / 2) })
  const edges = await sheet.evaluate((node, foot) => {
    const box = node.getBoundingClientRect(), border = Number.parseFloat(getComputedStyle(node).borderBottomWidth)
    return { scroller: box.bottom - border, footer: foot!.getBoundingClientRect().bottom }
  }, await footer.elementHandle())
  expect(Math.abs(edges.footer - edges.scroller), `footer bottom ${edges.footer} vs sheet bottom ${edges.scroller}`).toBeLessThanOrEqual(1)
  const sheetBox = (await sheet.boundingBox())!
  for (const button of buttons) {
    const box = (await button.boundingBox())!
    expect(inside(box, sheetBox), `${await button.textContent()} inside the sheet`).toBe(true)
    expect(box.y + box.height, `${await button.textContent()} bottom in the viewport`).toBeLessThanOrEqual(844 + 0.5)
    expect(await button.evaluate(node => { const r = node.getBoundingClientRect(); return node.contains(document.elementFromPoint(r.x + r.width / 2, r.y + r.height / 2)) }), `${await button.textContent()} is not covered`).toBe(true)
  }
}

const nameOf = async (control: Locator) => (await control.getAttribute('aria-label')) ?? (await control.textContent()) ?? ''

test.describe('restyled PivotTable Fields list', () => {
  test.describe('docked, fine pointer', () => {
    test.use({ viewport: { width: 1280, height: 800 } })

    test('every control has a visible boundary, or is a ghost button with a hover background; nothing overflows sideways', async ({ page }) => {
      const list = await openFieldList(page, 'light')
      expect(await list.getAttribute('data-pivot-field-list')).toBe('docked')
      const controls = await list.locator('button, select, input:not([type="checkbox"])').all()
      expect(controls.length).toBeGreaterThanOrEqual(15)
      let ghosts = 0
      for (const control of controls) {
        const name = await nameOf(control)
        const borderStyle = await style(control, 'border-top-style'), borderWidth = Number.parseFloat(await style(control, 'border-top-width'))
        const borderColour = await style(control, 'border-top-color')
        if (borderStyle !== 'none' && borderWidth > 0 && borderColour !== 'rgba(0, 0, 0, 0)') continue
        expect(await control.evaluate(node => node.tagName), `"${name}" is borderless, so it must be a ghost button`).toBe('BUTTON')
        const rest = await style(control, 'background-color')
        await control.hover()
        await expect.poll(() => style(control, 'background-color'), `"${name}" hover background`).not.toBe(rest)
        await page.mouse.move(0, 0)
        ghosts++
      }
      expect(ghosts, 'the close icon and Reset to saved view are the ghost buttons').toBe(2)
      // Checkboxes are 16 px natives with the platform's own boundary; their target is the row label.
      for (const checkbox of await list.getByRole('checkbox').all()) {
        const box = (await checkbox.boundingBox())!
        expect([Math.round(box.width), Math.round(box.height)], await nameOf(checkbox)).toEqual([16, 16])
        expect(await style(checkbox, 'appearance'), await nameOf(checkbox)).toBe('auto')
      }
      for (const select of await list.locator('select').all()) expect(await style(select, 'border-top-color'), await nameOf(select)).toBe(INPUT_BORDER.light)
      expect(await style(list, 'border-left-style')).toBe('solid')
      // The footer sits at the panel's bottom, clear of the sheet's floating zoom controls.
      for (const name of ['Reset to saved view', 'Close']) {
        const button = list.getByRole('button', { name, exact: true })
        expect(await button.evaluate(node => { const r = node.getBoundingClientRect(); return node.contains(document.elementFromPoint(r.x + r.width / 2, r.y + r.height / 2)) }), `${name} is not covered`).toBe(true)
      }
      expect(await list.evaluate(node => node.scrollWidth - node.clientWidth), 'horizontal overflow').toBeLessThanOrEqual(0)
    })

    test('the floating zoom controls sit inside the grid pane and clear of the docked list (S3-R5)', async ({ page }) => {
      const list = await openFieldList(page, 'light')
      const zoom = (await page.getByTestId('officeview-zoom-controls').boundingBox())!
      const pane = (await page.getByTestId('officeview-sheet-pane').boundingBox())!
      const panel = (await list.boundingBox())!
      expect(intersects(zoom, panel), `zoom ${JSON.stringify(zoom)} vs list ${JSON.stringify(panel)}`).toBe(false)
      expect(inside(zoom, pane), `zoom ${JSON.stringify(zoom)} inside pane ${JSON.stringify(pane)}`).toBe(true)
    })

    test('60-character names truncate in the field row and the chip; the panel does not scroll sideways', async ({ page }) => {
      const list = await openFieldList(page, 'light')
      expect(LONG).toHaveLength(60)
      expect(await injectLongNames(list), 'field row name, chip name truncate').toEqual([true, true])
      expect(await list.evaluate(node => node.scrollWidth - node.clientWidth), 'horizontal overflow').toBeLessThanOrEqual(0)
    })
  })

  test.describe('phone, touch', () => {
    test.use({ viewport: { width: 390, height: 844 }, hasTouch: true, isMobile: true, deviceScaleFactor: 2 })

    test('every target is at least 44 x 44, the footer is in view, the backdrop is the scrim, and Tab stays in the sheet', async ({ page }) => {
      const list = await openFieldList(page, 'light')
      test.skip(!(await page.evaluate(() => matchMedia('(pointer: coarse)').matches)), 'this engine does not emulate a coarse pointer')
      expect(await list.getAttribute('data-pivot-field-list')).toBe('bottom-sheet')
      await expect(page.getByRole('dialog', { name: 'PivotTable Fields' })).toBeVisible()
      const controls = await list.locator('button, select, input:not([type="checkbox"])').all()
      expect(controls.length).toBeGreaterThanOrEqual(15)
      for (const control of controls) {
        const name = await nameOf(control)
        await control.scrollIntoViewIfNeeded()
        const box = (await control.boundingBox())!
        expect(box.width, `"${name}" width`).toBeGreaterThanOrEqual(TARGET - 0.5)
        expect(box.height, `"${name}" height`).toBeGreaterThanOrEqual(TARGET - 0.5)
      }
      // A 16 px checkbox's touch target is the row label that wraps it.
      const checkboxes = await list.getByRole('checkbox').all()
      expect(checkboxes.length).toBeGreaterThanOrEqual(5)
      for (const checkbox of checkboxes) {
        const name = await nameOf(checkbox)
        await checkbox.scrollIntoViewIfNeeded()
        const box = (await checkbox.locator('xpath=ancestor::label[1]').boundingBox())!
        expect(box.width, `checkbox "${name}" target width`).toBeGreaterThanOrEqual(TARGET - 0.5)
        expect(box.height, `checkbox "${name}" target height`).toBeGreaterThanOrEqual(TARGET - 0.5)
      }
      await list.evaluate(node => { node.scrollTop = 0 })
      for (const name of ['Reset to saved view', 'Close']) {
        const box = (await list.getByRole('button', { name, exact: true }).boundingBox())!
        expect(box.x, `${name} left`).toBeGreaterThanOrEqual(0)
        expect(box.y, `${name} top`).toBeGreaterThanOrEqual(0)
        expect(box.x + box.width, `${name} right`).toBeLessThanOrEqual(390 + 0.5)
        expect(box.y + box.height, `${name} bottom`).toBeLessThanOrEqual(844 + 0.5)
      }
      const backdrop = page.locator('[data-officeview-ui=pivot-field-list-backdrop]')
      const scrim = await tokenColour(page, '--ov-color-scrim')
      expect(scrim).toBe('rgba(9, 9, 11, 0.4)')
      expect(await style(backdrop, 'background-color')).toBe(scrim)
      const cover = (await backdrop.boundingBox())!
      expect([cover.x, cover.y, cover.width, cover.height]).toEqual([0, 0, 390, 844])
      expect(await list.evaluate(node => node.scrollWidth - node.clientWidth), 'horizontal overflow').toBeLessThanOrEqual(0)
      // The Tab trap: Shift+Tab from the first control wraps to the last, and Tab from the last back to the first.
      const first = list.getByRole('button', { name: 'Close field list' }), last = list.getByRole('button', { name: 'Close', exact: true })
      await first.focus()
      await page.keyboard.press('Shift+Tab')
      await expect(last).toBeFocused()
      await page.keyboard.press('Tab')
      await expect(first).toBeFocused()
      expect(await injectLongNames(list), 'field row name, chip name truncate').toEqual([true, true])
      expect(await list.evaluate(node => node.scrollWidth - node.clientWidth), 'horizontal overflow with long names').toBeLessThanOrEqual(0)
    })
  })

  test.describe('sticky footers on phone (S3-R6)', () => {
    test.use({ viewport: { width: 390, height: 844 }, hasTouch: true, isMobile: true, deviceScaleFactor: 2 })

    test('the field list sheet: scrolled to the middle, the footer meets the sheet bottom and Reset and Close are in view', async ({ page }) => {
      const list = await openFieldList(page, 'light')
      test.skip(!(await page.evaluate(() => matchMedia('(pointer: coarse)').matches)), 'this engine does not emulate a coarse pointer')
      const close = list.getByRole('button', { name: 'Close', exact: true })
      await footerFlushMidScroll(list, close.locator('xpath=..'), [list.getByRole('button', { name: 'Reset to saved view' }), close])
    })

    test('the field menu sheet: scrolled to the middle, the footer meets the sheet bottom and Cancel and OK are in view', async ({ page }) => {
      await page.route(url => url.pathname === '/__fixtures/restyle-pivots.xlsx', route => route.fulfill({ body: FIXTURE, contentType: 'application/octet-stream' }))
      await page.goto(`/src/debug/viewer-e2e.html?${new URLSearchParams({ src: '/__fixtures/restyle-pivots.xlsx', theme: 'light' })}`)
      await expect(page.getByRole('grid')).toBeVisible({ timeout: 60_000 })
      test.skip(!(await page.evaluate(() => matchMedia('(pointer: coarse)').matches)), 'this engine does not emulate a coarse pointer')
      await page.getByRole('button', { name: /^Filter and sort / }).first().click({ timeout: 30_000 })
      const sheet = page.locator('[data-pivot-menu=bottom-sheet]')
      await expect(sheet).toBeVisible()
      const ok = sheet.getByRole('button', { name: 'OK', exact: true }), cancel = sheet.getByRole('button', { name: 'Cancel', exact: true })
      await expect(ok).toBeVisible()
      await footerFlushMidScroll(sheet, ok.locator('xpath=..'), [cancel, ok])
    })
  })

  test.describe('dark', () => {
    test.use({ viewport: { width: 1280, height: 800 } })

    test('the panel paints the dark surface token and the selects the dark input border', async ({ page }) => {
      const list = await openFieldList(page, 'dark')
      expect(await tokenColour(page, '--ov-color-surface')).toBe(DARK_SURFACE)
      expect(await style(list, 'background-color')).toBe(DARK_SURFACE)
      expect(await style(list.getByRole('heading', { name: 'PivotTable Fields' }), 'color')).toBe(await style(page.locator('[data-ov-theme-root]').first(), 'color'))
      for (const select of await list.locator('select').all()) expect(await style(select, 'border-top-color'), await nameOf(select)).toBe(INPUT_BORDER.dark)
    })
  })

  test.describe('value settings, dark (Task 3)', () => {
    test.use({ viewport: { width: 1280, height: 800 } })

    test('surface, accent tab underline, arrow-key tabs, error token, flush footer, and Escape back to the opener', async ({ page }) => {
      const list = await openFieldList(page, 'dark')
      const opener = list.locator('select').filter({ has: page.locator('option[value="valueSettings"]') }).first()
      await expect(opener).toBeVisible()
      await opener.focus()
      await opener.selectOption('valueSettings')
      const dialog = page.getByRole('dialog', { name: 'Value Field Settings' })
      await expect(dialog).toBeVisible()
      await expect(dialog.getByLabel('Custom Name')).toBeFocused()
      const panel = dialog.locator('section')
      expect(await style(panel, 'background-color')).toBe(DARK_SURFACE)
      expect(await style(dialog, 'background-color')).toBe(await tokenColour(page, '--ov-color-scrim'))
      const accent = await tokenColour(page, '--ov-color-accent')
      const summary = dialog.getByRole('tab', { name: 'Summarize Values By' }), showAs = dialog.getByRole('tab', { name: 'Show Values As' })
      await expect.poll(() => style(summary, 'border-bottom-color')).toBe(accent)
      expect(await style(summary, 'border-bottom-width')).toBe('2px')
      await summary.focus()
      await page.keyboard.press('ArrowRight')
      await expect(showAs).toBeFocused()
      await expect(showAs).toHaveAttribute('aria-selected', 'true')
      await expect.poll(() => style(showAs, 'border-bottom-color')).toBe(accent)
      await expect(dialog.getByRole('tabpanel', { name: 'Show Values As' })).toBeVisible()
      for (const control of await dialog.locator('select, input[type="text"], input[type="search"]').all()) {
        expect(await style(control, 'border-top-color'), await nameOf(control)).toBe(INPUT_BORDER.dark)
      }
      await dialog.getByLabel('Custom Name').fill('   ')
      await dialog.getByRole('button', { name: 'OK', exact: true }).click()
      const alert = dialog.getByRole('alert')
      await expect(alert).toHaveText('The custom name cannot be blank.')
      expect(await style(alert, 'color')).toBe(await tokenColour(page, '--ov-color-error'))
      const cancel = dialog.getByRole('button', { name: 'Cancel', exact: true }), ok = dialog.getByRole('button', { name: 'OK', exact: true })
      const [cancelBox, okBox] = [(await cancel.boundingBox())!, (await ok.boundingBox())!]
      expect(cancelBox.x, 'Cancel, then OK').toBeLessThan(okBox.x)
      const edges = await panel.evaluate((node, foot) => {
        const box = node.getBoundingClientRect(), border = Number.parseFloat(getComputedStyle(node).borderBottomWidth)
        return { scroller: box.bottom - border, footer: foot!.getBoundingClientRect().bottom }
      }, await ok.locator('xpath=..').elementHandle())
      expect(Math.abs(edges.footer - edges.scroller), `footer bottom ${edges.footer} vs panel bottom ${edges.scroller}`).toBeLessThanOrEqual(1)
      await page.keyboard.press('Escape')
      await expect(dialog).toHaveCount(0)
      await expect(opener).toBeFocused()
    })
  })

  test.describe('value settings, short viewport (S3-R6)', () => {
    test.use({ viewport: { width: 1280, height: 420 } })

    test('scrolled to the middle, the footer meets the panel bottom and Cancel and OK are in view', async ({ page }) => {
      const list = await openFieldList(page, 'light')
      await list.locator('select').filter({ has: page.locator('option[value="valueSettings"]') }).first().selectOption('valueSettings')
      const dialog = page.getByRole('dialog', { name: 'Value Field Settings' })
      const panel = dialog.locator('section'), ok = dialog.getByRole('button', { name: 'OK', exact: true })
      await expect(ok).toBeVisible()
      await footerFlushMidScroll(panel, ok.locator('xpath=..'), [dialog.getByRole('button', { name: 'Cancel', exact: true }), ok])
    })
  })

  test.describe('group dialog, dark (Task 3)', () => {
    test.use({ viewport: { width: 1280, height: 800 } })

    test('surface, input borders, Cancel then OK, Shift+Tab wraps to OK, and Escape back to the opener', async ({ page }) => {
      const list = await openFieldList(page, 'dark', GROUP_FIXTURE)
      const opener = list.locator('select').filter({ has: page.locator('option[value="group"]') }).first()
      await opener.focus()
      await opener.selectOption('group')
      const dialog = page.locator('[data-officeview-ui=pivot-group-dialog]')
      await expect(dialog).toBeVisible()
      await expect(dialog).toHaveAttribute('aria-modal', 'true')
      expect(await style(dialog.locator('section'), 'background-color')).toBe(DARK_SURFACE)
      expect(await style(dialog, 'background-color')).toBe(await tokenColour(page, '--ov-color-scrim'))
      const inputs = await dialog.locator('input:not([type="checkbox"])').all()
      expect(inputs.length).toBeGreaterThanOrEqual(3)
      for (const input of inputs) expect(await style(input, 'border-top-color'), await nameOf(input)).toBe(INPUT_BORDER.dark)
      const cancel = dialog.getByRole('button', { name: 'Cancel', exact: true }), ok = dialog.getByRole('button', { name: 'OK', exact: true })
      expect((await cancel.boundingBox())!.x, 'Cancel, then OK').toBeLessThan((await ok.boundingBox())!.x)
      const first = dialog.getByRole('checkbox').first()
      await expect(first).toBeFocused()
      await page.keyboard.press('Shift+Tab')
      await expect(ok).toBeFocused()
      await page.keyboard.press('Tab')
      await expect(first).toBeFocused()
      await page.keyboard.press('Escape')
      await expect(dialog).toHaveCount(0)
      await expect(opener).toBeFocused()
    })
  })
})

test.describe('slicer and timeline controls over the paper (Task 4, S3-R2)', () => {
  test.use({ viewport: { width: 1280, height: 800 } })

  const PAPER_BORDER = 'rgb(138, 136, 134)', TIMELINE_BORDER = 'rgb(139, 139, 147)', CLEAR_BORDER = 'rgb(136, 136, 136)', PAPER_ICON = 'rgb(63, 63, 70)'
  const open = async (page: Page, file: string, layer: string): Promise<Locator> => {
    const body = readFileSync(fileURLToPath(new URL(`../fixtures/xlsx-pivots/${file}`, import.meta.url)))
    await page.route(url => url.pathname === '/__fixtures/restyle-controls.xlsx', route => route.fulfill({ body, contentType: 'application/octet-stream' }))
    await page.goto(`/src/debug/viewer-e2e.html?${new URLSearchParams({ src: '/__fixtures/restyle-controls.xlsx', theme: 'dark' })}`)
    await expect(page.getByRole('grid')).toBeVisible({ timeout: 60_000 })
    await expect(page.locator('[data-ov-theme-root]').first()).toHaveAttribute('data-ov-theme', 'dark')
    const root = page.locator(`[data-officeview-ui=${layer}]`)
    await expect(root).toBeAttached({ timeout: 30_000 })
    return root
  }
  /** A programmatic focus after a key press draws the ring (:focus-visible), in the paper's ring colour whatever the theme (S3-R8). */
  const PAPER_RING = 'rgb(113, 113, 122)'
  const ringOn = async (page: Page, control: Locator) => {
    await page.keyboard.press('Shift')
    await control.focus()
    expect(await style(control, 'outline-style'), 'ring style').toBe('solid')
    expect(await style(control, 'outline-width')).toBe('2px')
    expect(await style(control, 'outline-color')).toBe(PAPER_RING)
    expect(await tokenColour(page, '--ov-color-ring'), 'the chrome ring token itself is the dark theme one').not.toBe(PAPER_RING)
  }

  test('the Timeline level select stays a white, bordered, chevroned control on the paper in dark mode', async ({ page }) => {
    const layer = await open(page, 'timeline-light1-months.xlsx', 'timeline-layer')
    const level = layer.getByRole('combobox', { name: 'Timeline level' })
    expect(await style(level, 'background-color')).toBe('rgb(255, 255, 255)')
    expect(await style(level, 'color')).toBe('rgb(36, 36, 36)')
    for (const side of ['top', 'right', 'bottom', 'left']) {
      expect(await style(level, `border-${side}-color`), side).toBe(TIMELINE_BORDER)
      expect(await style(level, `border-${side}-width`), side).toBe('1px')
    }
    expect(await style(level, 'border-top-left-radius')).toBe('4px')
    expect(await style(level, 'background-image')).toContain(PAPER_ICON)
    await ringOn(page, level)
    const clear = layer.getByRole('button', { name: 'Clear timeline selection' })
    expect(await style(clear, 'border-top-color')).toBe(CLEAR_BORDER)
    expect(await style(clear, 'border-top-left-radius')).toBe('4px')
    expect(await style(clear, 'background-color')).toBe('rgb(255, 255, 255)')
    await clear.evaluate(node => node.removeAttribute('disabled'))
    await ringOn(page, clear)
    for (const control of [level, clear]) expect(await control.getAttribute('tabindex'), 'the grid stays the only tab stop').toBe('-1')
  })

  test('the slicer header buttons are bordered over the paper and every item button draws the ring', async ({ page }) => {
    const layer = await open(page, 'slicer-light1.xlsx', 'slicer-layer')
    for (const name of ['Multi-Select unavailable', 'Clear Filter']) {
      const button = layer.getByRole('button', { name })
      expect(await style(button, 'border-top-color'), name).toBe(PAPER_BORDER)
      expect(await style(button, 'border-top-width'), name).toBe('1px')
      expect(await style(button, 'border-top-left-radius'), name).toBe('4px')
      expect(await style(button, 'background-color'), name).toBe('rgb(243, 242, 241)')
    }
    const items = layer.locator('[data-slicer-item]')
    expect(await items.count()).toBeGreaterThan(1)
    await ringOn(page, items.first())
    // The item's ring is drawn inside its box, so the layer's overflow clip cannot cut it.
    expect(await style(items.first(), 'outline-offset')).toBe('-2px')
    for (const item of await items.all()) {
      await item.focus()
      const box = (await item.boundingBox())!, layerBox = (await layer.boundingBox())!
      expect(inside(box, layerBox), 'the item and so its inside ring lie within the layer').toBe(true)
    }
  })
})
