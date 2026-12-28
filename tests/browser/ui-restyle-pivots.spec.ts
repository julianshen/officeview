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
 *  - sticky heading: scrolled to the middle, the field list's heading row (title and Close) stays flush with the top
 *    of the docked panel and of the phone sheet, so no content shows above it, with a 1 px border line beneath it;
 *  - field menu inset: every select and text input in the field menu, the condition editors' included, shares one
 *    left and right edge, on the phone sheet and the desktop dropdown;
 *  - dark: the panel paints the surface token (#22282f) and the selects the dark input border;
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
 *  - coarse pointer (S3-R9, hasTouch at 1280 x 800): measured by elementFromPoint, the slicer's Clear Filter and the
 *    timeline's level select and Clear reach a 44 x 44 hit area without taking a pixel from an item, a period, each
 *    other or the column headers; at zoom 1 the slicer's header has only ~42 px between the headers and its first item,
 *    so there Clear Filter takes all of it (and 44 x 44 once zoomed in). Their drawn pixels match a fine pointer's.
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
const DARK_SURFACE = 'rgb(34, 40, 47)'
/** --ov-color-input: 3.03:1 on white (light), 3.46:1 on the dark field #1c2127. */
const INPUT_BORDER: Record<Theme, string> = { light: 'rgb(148, 148, 148)', dark: 'rgb(107, 118, 128)' }

const PAGE_FIXTURE = readFileSync(fileURLToPath(new URL('../fixtures/xlsx-pivots/pivot-page-field.xlsx', import.meta.url)))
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

/** Scrolls a panel to the middle, then checks its heading row meets the panel's top edge, so no content shows above it. */
async function headerFlushMidScroll(panel: Locator): Promise<void> {
  const range = await panel.evaluate(node => node.scrollHeight - node.clientHeight)
  expect(range, 'the panel scrolls').toBeGreaterThan(40)
  await panel.evaluate(node => { node.scrollTop = Math.round((node.scrollHeight - node.clientHeight) / 2) })
  const edges = await panel.evaluate(node => {
    const box = node.getBoundingClientRect(), border = Number.parseFloat(getComputedStyle(node).borderTopWidth)
    const header = node.querySelector('header')!.getBoundingClientRect(), title = node.querySelector('h2')!.getBoundingClientRect()
    const close = node.querySelector('[aria-label="Close field list"]')!.getBoundingClientRect()
    // Just inside the scroller's top edge, and 2 px in from each side at the heading row's middle (below the sheet's
    // rounded corners): every point is the heading row's, so nothing scrolled under it (a focused control's ring
    // included) shows above or beside it.
    const inner = node.clientWidth, left = box.left + node.clientLeft, mid = (header.top + header.bottom) / 2
    const strip = [[2, mid], [inner * 0.5, box.top + border + 1], [inner - 2, mid]].map(([x, y]) => node.querySelector('header')!.contains(document.elementFromPoint(left + x!, y!)))
    return { scroller: box.top + border, header: header.top, title: title.top, titleHit: node.querySelector('h2')!.contains(document.elementFromPoint(title.left + 4, title.top + title.height / 2)),
      closeHit: node.querySelector('[aria-label="Close field list"]')!.contains(document.elementFromPoint(close.left + close.width / 2, close.top + close.height / 2)), strip }
  })
  expect(Math.abs(edges.header - edges.scroller), `header top ${edges.header} vs panel top ${edges.scroller}`).toBeLessThanOrEqual(1)
  expect(edges.title, 'the title is below the panel top').toBeGreaterThan(edges.scroller)
  expect(edges.titleHit, 'the title is not covered').toBe(true)
  expect(edges.closeHit, 'Close field list is not covered').toBe(true)
  expect(edges.strip, 'no content shows above the heading row').toEqual([true, true, true])
}

/** Scrolled to the bottom, Shift+Tab from the first field checkbox to Search fields: the focused input scrolls clear of the heading row. */
async function focusClearOfHeading(page: Page, list: Locator): Promise<void> {
  await list.evaluate(node => { node.scrollTop = node.scrollHeight })
  const search = list.getByRole('textbox', { name: 'Search fields' })
  await list.getByRole('checkbox').first().evaluate(node => (node as HTMLElement).focus({ preventScroll: true }))
  expect(await list.evaluate(node => node.scrollTop), 'the list starts scrolled down').toBeGreaterThan(40)
  await page.keyboard.press('Shift+Tab')
  await expect(search).toBeFocused()
  const at = await search.evaluate(node => {
    const r = node.getBoundingClientRect(), header = node.closest('section')!.querySelector('header')!.getBoundingClientRect()
    return { top: r.top, headerBottom: header.bottom, hit: node === document.elementFromPoint(r.x + r.width / 2, r.y + r.height / 2) }
  })
  expect(at.top, `Search fields top ${at.top} is below the heading row ${at.headerBottom}`).toBeGreaterThanOrEqual(at.headerBottom - 0.5)
  expect(at.hit, 'Search fields is not covered').toBe(true)
}

/** However little a browser scrolls to show a control, it ends up, with its 4 px focus ring, clear of the heading row and footer. */
async function scrolledClearOfEdges(list: Locator): Promise<void> {
  const covered = await list.evaluate(node => {
    const header = node.querySelector('header')!, footer = node.querySelector('footer')!, names: string[] = []
    const controls = [...node.querySelectorAll('button, input, select')].filter(control => !header.contains(control) && !footer.contains(control))
    for (const from of [node.scrollHeight, 0]) for (const control of controls) {
      node.scrollTop = from
      control.scrollIntoView({ block: 'nearest' })
      const box = control.getBoundingClientRect()
      if (box.top - 4 < header.getBoundingClientRect().bottom - 0.5 || box.bottom + 4 > footer.getBoundingClientRect().top + 0.5) names.push(`${control.getAttribute('aria-label') ?? control.textContent} from ${from ? 'below' : 'above'}`)
    }
    return { controls: controls.length, names }
  })
  expect(covered.controls).toBeGreaterThanOrEqual(10)
  expect(covered.names, 'controls left under the heading row or the footer').toEqual([])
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

    test('scrolled to the middle, the heading row stays at the top of the docked panel', async ({ page }) => {
      // A short window, so the docked list scrolls.
      await page.setViewportSize({ width: 1280, height: 480 })
      const list = await openFieldList(page, 'light')
      expect(await list.getAttribute('data-pivot-field-list')).toBe('docked')
      // A 1 px border-token line under the heading row, so content does not cut off hard beneath it.
      const header = list.locator('header')
      expect([await style(header, 'border-bottom-style'), await style(header, 'border-bottom-width'), await style(header, 'border-bottom-color')]).toEqual(['solid', '1px', await tokenColour(page, '--ov-color-border')])
      await headerFlushMidScroll(list)
      await focusClearOfHeading(page, list)
      await scrolledClearOfEdges(list)
    })

    test('the floating zoom controls sit inside the grid pane and clear of the docked list (S3-R5)', async ({ page }) => {
      const list = await openFieldList(page, 'light')
      const zoom = (await page.getByTestId('officeview-zoom-controls').boundingBox())!
      const pane = (await page.getByTestId('officeview-sheet-pane').boundingBox())!
      const panel = (await list.boundingBox())!
      expect(intersects(zoom, panel), `zoom ${JSON.stringify(zoom)} vs list ${JSON.stringify(panel)}`).toBe(false)
      expect(inside(zoom, pane), `zoom ${JSON.stringify(zoom)} inside pane ${JSON.stringify(pane)}`).toBe(true)
      // Restyle stage 5: the zoom floats 12 px above the pane bottom, left of the dock; the status row spans the whole viewer.
      expect(zoom.x + zoom.width).toBeLessThanOrEqual(panel.x + 0.5)
      expect(Math.abs(zoom.y + zoom.height - (pane.y + pane.height - 12))).toBeLessThanOrEqual(1)
      const status = (await page.locator('[data-officeview-ui=viewer-status]').boundingBox())!
      const root = (await page.locator('[data-officeview-sheet-instance]').boundingBox())!
      expect(Math.abs(status.x - root.x)).toBeLessThanOrEqual(0.5)
      expect(Math.abs(status.x + status.width - (root.x + root.width))).toBeLessThanOrEqual(0.5)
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
      expect(scrim).toBe('rgba(51, 51, 51, 0.4)')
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

    test('the field list sheet: scrolled to the middle, the heading row stays at the sheet top', async ({ page }) => {
      const list = await openFieldList(page, 'light')
      test.skip(!(await page.evaluate(() => matchMedia('(pointer: coarse)').matches)), 'this engine does not emulate a coarse pointer')
      await headerFlushMidScroll(list)
      await focusClearOfHeading(page, list)
      await scrolledClearOfEdges(list)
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

  // Restyle stage 5 (S5-R2, S5-P2): the phone menus sit over a scrim; a tap on it above the sheet cancels the menu,
  // focus returns to the invoker, and the control under the tap (a grid cell, else the toolbar) does not activate.
  test.describe('phone sheet scrim (S5-R2)', () => {
    test.use({ viewport: { width: 390, height: 844 }, hasTouch: true, isMobile: true, deviceScaleFactor: 2 })

    async function scrimTapCancels(page: Page, invokerName: RegExp, body: Buffer): Promise<void> {
      await page.route(url => url.pathname === '/__fixtures/restyle-pivots.xlsx', route => route.fulfill({ body, contentType: 'application/octet-stream' }))
      await page.goto(`/src/debug/viewer-e2e.html?${new URLSearchParams({ src: '/__fixtures/restyle-pivots.xlsx', theme: 'light' })}`)
      await expect(page.getByRole('grid')).toBeVisible({ timeout: 60_000 })
      test.skip(!(await page.evaluate(() => matchMedia('(pointer: coarse)').matches)), 'this engine does not emulate a coarse pointer')
      const invoker = page.getByRole('button', { name: invokerName }).first()
      await invoker.click({ timeout: 30_000 })
      const sheet = page.locator('[data-pivot-menu=bottom-sheet]')
      await expect(sheet).toBeVisible()
      // The scrim paints the scrim token over the whole viewport, as the sheet's previous sibling.
      const backdrop = page.locator('[data-officeview-ui=pivot-menu-backdrop]')
      expect(await sheet.evaluate(node => node.previousElementSibling?.getAttribute('data-officeview-ui'))).toBe('pivot-menu-backdrop')
      expect(await style(backdrop, 'background-color')).toBe(await tokenColour(page, '--ov-color-scrim'))
      const cover = (await backdrop.boundingBox())!
      expect([cover.x, cover.y, cover.width, cover.height]).toEqual([0, 0, 390, 844])
      // A tap point above the sheet: the centre of a grid cell wholly above it, else the toolbar's More sheet actions.
      const sheetTop = (await sheet.boundingBox())!.y
      const cellPoint = await page.evaluate(top => {
        for (const cell of document.querySelectorAll('[role=gridcell]')) {
          const r = cell.getBoundingClientRect()
          if (r.width > 0 && r.height > 0 && r.top >= 0 && r.bottom < top) return { x: r.left + r.width / 2, y: r.top + r.height / 2 }
        }
        return null
      }, sheetTop)
      const more = page.getByRole('button', { name: 'More sheet actions' })
      const moreBox = (await more.boundingBox())!
      const point: { x: number; y: number } = cellPoint ?? { x: moreBox.x + moreBox.width / 2, y: moreBox.y + moreBox.height / 2 }
      expect(point.y, 'the tap point is above the sheet').toBeLessThan(sheetTop)
      const nameBox = page.getByRole('textbox', { name: 'Go To cell' })
      const before = await nameBox.inputValue()
      await page.touchscreen.tap(point.x, point.y)
      await expect(sheet).toHaveCount(0)
      await expect(backdrop).toHaveCount(0)
      await expect(invoker).toBeFocused()
      expect(await nameBox.inputValue(), 'the selection is unchanged').toBe(before)
      await expect(page.locator('[role=menu]'), 'no other menu opened').toHaveCount(0)
      await expect(page.locator('[data-officeview-ui=grid-popup]')).toHaveCount(0)
      expect(await more.getAttribute('aria-expanded')).not.toBe('true')
    }

    test('the field menu sheet: a tap on the scrim above it cancels, focus returns, nothing beneath activates', async ({ page }) => {
      await scrimTapCancels(page, /^Filter and sort /, FIXTURE)
    })

    test('the page menu sheet: a tap on the scrim above it cancels, focus returns, nothing beneath activates', async ({ page }) => {
      await scrimTapCancels(page, /^Report filter/, PAGE_FIXTURE)
    })
  })

  /** Opens the first pivot field menu; on the phone it is a bottom sheet, on the desktop a dropdown. */
  async function openFieldMenu(page: Page): Promise<Locator> {
    await page.route(url => url.pathname === '/__fixtures/restyle-pivots.xlsx', route => route.fulfill({ body: FIXTURE, contentType: 'application/octet-stream' }))
    await page.goto(`/src/debug/viewer-e2e.html?${new URLSearchParams({ src: '/__fixtures/restyle-pivots.xlsx', theme: 'light' })}`)
    await expect(page.getByRole('grid')).toBeVisible({ timeout: 60_000 })
    await page.getByRole('button', { name: /^Filter and sort / }).first().click({ timeout: 30_000 })
    const menu = page.locator('[data-officeview-ui=pivot-menu]')
    await expect(menu).toBeVisible()
    return menu
  }

  /** Every select and text input in the menu (the condition editors' included) shares one left and one right edge. */
  const fieldEdges = (menu: Locator) => menu.evaluate(root => [...root.querySelectorAll('select, input:not([type="checkbox"]):not([type="radio"])')].map(node => {
    const r = node.getBoundingClientRect()
    return { name: node.getAttribute('aria-label'), left: Math.round(r.left * 2) / 2, right: Math.round(r.right * 2) / 2 }
  }))
  const oneInset = (edges: { name: string | null; left: number; right: number }[]) => {
    expect(edges.length, 'the menu has selects and inputs').toBeGreaterThanOrEqual(6)
    for (const edge of edges) expect([edge.left, edge.right], `${edge.name} edges`).toEqual([edges[0]!.left, edges[0]!.right])
  }

  test.describe('field menu inset', () => {
    test.describe('phone', () => {
      test.use({ viewport: { width: 390, height: 844 }, hasTouch: true, isMobile: true, deviceScaleFactor: 2 })
      test('the selects above and the condition editors below sit at one inset', async ({ page }) => {
        const menu = await openFieldMenu(page)
        expect(await menu.getAttribute('data-pivot-menu')).toBe('bottom-sheet')
        oneInset(await fieldEdges(menu))
      })
    })
    test.describe('desktop', () => {
      test.use({ viewport: { width: 1280, height: 800 } })
      test('the selects above and the condition editors below sit at one inset', async ({ page }) => {
        const menu = await openFieldMenu(page)
        expect(await menu.getAttribute('data-pivot-menu')).toBe('dropdown')
        oneInset(await fieldEdges(menu))
      })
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
      // The active tab's rule is the ring token: the accent in light, its signal tier on the dark desk.
      const accent = await tokenColour(page, '--ov-color-ring')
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
    // The caption span sits on the white paper too: a fixed paper colour, never the dark chrome text, legible on white.
    const caption = await layer.evaluate(root => {
      const span = [...root.querySelectorAll<HTMLElement>('span[aria-hidden="true"]')].find(node => node.style.fontWeight === '700')!
      return getComputedStyle(span).color
    })
    expect(caption, 'the caption is not the chrome text colour').not.toBe('rgb(242, 242, 242)')
    const luminance = (rgb: string) => {
      const [r, g, b] = rgb.match(/\d+/g)!.slice(0, 3).map(Number).map(v => v / 255).map(v => v <= 0.03928 ? v / 12.92 : ((v + 0.055) / 1.055) ** 2.4) as [number, number, number]
      return 0.2126 * r + 0.7152 * g + 0.0722 * b
    }
    expect((1 + 0.05) / (luminance(caption) + 0.05), `caption ${caption} contrast on white`).toBeGreaterThanOrEqual(4.5)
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

test.describe('slicer and timeline header controls on a coarse pointer (S3-R9)', () => {
  test.use({ viewport: { width: 1280, height: 800 }, hasTouch: true })

  const openOn = async (page: Page, file: string, layer: string, pointer: 'coarse' | 'fine'): Promise<Locator> => {
    const body = readFileSync(fileURLToPath(new URL(`../fixtures/xlsx-pivots/${file}`, import.meta.url)))
    await page.route(url => url.pathname === '/__fixtures/restyle-hit.xlsx', route => route.fulfill({ body, contentType: 'application/octet-stream' }))
    await page.goto(`/src/debug/viewer-e2e.html?${new URLSearchParams({ src: '/__fixtures/restyle-hit.xlsx', theme: 'light' })}`)
    await expect(page.getByRole('grid')).toBeVisible({ timeout: 60_000 })
    const root = page.locator(`[data-officeview-ui=${layer}]`)
    await expect(root).toBeAttached({ timeout: 30_000 })
    expect(await page.evaluate(() => matchMedia('(pointer: coarse)').matches), `the context is a ${pointer} pointer`).toBe(pointer === 'coarse')
    return root
  }

  /**
   * A control's drawn box: its border box, or, for the Timeline level select on a coarse pointer, where its border box
   * is the hit area (transparent borders), the [data-ov-paper-box] span drawn behind it.
   */
  const drawnBox = (control: Element): Box => {
    const behind = control.previousElementSibling
    const r = (control.tagName === 'SELECT' && behind?.matches('[data-ov-paper-box]') && getComputedStyle(behind).display !== 'none' ? behind : control).getBoundingClientRect()
    return { x: r.x, y: r.y, width: r.width, height: r.height }
  }

  /**
   * Samples every CSS pixel within 32 px of a control and keeps those where elementFromPoint resolves to the control
   * or its label span (a button's ::after resolves to the button), so the hit area is measured as tapped, neighbours included.
   * Returns the drawn box, the largest all-hit square, and the hit run through the drawn centre on each axis.
   */
  const hitAreas = (layer: Locator, names: string[]) => layer.evaluate((root, [labels, drawnSrc]) => {
    const drawn = new Function(`return ${drawnSrc}`)() as (control: Element) => Box
    return labels.map(label => {
      const control = root.querySelector<HTMLElement>(`[aria-label="${label}"]`)!
      const box = drawn(control), pad = 32
      const x0 = Math.floor(box.x - pad), y0 = Math.floor(box.y - pad), w = Math.ceil(box.width + 2 * pad), h = Math.ceil(box.height + 2 * pad)
      const hit = (x: number, y: number) => control.contains(document.elementFromPoint(x + 0.5, y + 0.5))
      let best = { size: 0, x: 0, y: 0 }, prev = new Array<number>(w).fill(0)
      for (let j = 0; j < h; j++) {
        const row = new Array<number>(w).fill(0)
        for (let i = 0; i < w; i++) {
          if (!hit(x0 + i, y0 + j)) continue
          row[i] = 1 + (i > 0 ? Math.min(prev[i]!, row[i - 1]!, prev[i - 1]!) : 0)
          if (row[i]! > best.size) best = { size: row[i]!, x: x0 + i + 1 - row[i]!, y: y0 + j + 1 - row[i]! }
        }
        prev = row
      }
      const cx = Math.floor(box.x + box.width / 2), cy = Math.floor(box.y + box.height / 2)
      let top = cy, bottom = cy, left = cx, right = cx
      while (top > y0 && hit(cx, top - 1)) top--
      while (bottom < y0 + h && hit(cx, bottom + 1)) bottom++
      while (left > x0 && hit(left - 1, cy)) left--
      while (right < x0 + w && hit(right + 1, cy)) right++
      return { label, drawn: box, square: { x: best.x, y: best.y, width: best.size, height: best.size }, run: { top, bottom: bottom + 1, left, right: right + 1 } }
    })
  }, [names, drawnBox.toString()] as const)

  /** True when every sampled pixel of each box (inset by one) still resolves to its own control. */
  const ownBoxes = (locator: Locator) => locator.evaluateAll(nodes => nodes.every(node => {
    const r = node.getBoundingClientRect()
    for (let y = Math.ceil(r.top) + 1; y < r.bottom - 1; y += 2) for (let x = Math.ceil(r.left) + 1; x < r.right - 1; x += 4) {
      if (!node.contains(document.elementFromPoint(x + 0.5, y + 0.5))) return false
    }
    return true
  }))

  /** The largest difference in one colour channel of one pixel between two screenshots of the same size. */
  const largestGap = (page: Page, a: Buffer, b: Buffer) => page.evaluate(async sources => {
    const [p, q] = await Promise.all(sources.map(async source => {
      const image = new Image()
      image.src = `data:image/png;base64,${source}`
      await image.decode()
      const canvas = document.createElement('canvas')
      canvas.width = image.width
      canvas.height = image.height
      const context = canvas.getContext('2d')!
      context.drawImage(image, 0, 0)
      return context.getImageData(0, 0, image.width, image.height)
    }))
    if (p!.width !== q!.width || p!.height !== q!.height) return 255
    return p!.data.reduce((most, value, i) => Math.max(most, Math.abs(value - q!.data[i]!)), 0)
  }, [a.toString('base64'), b.toString('base64')])

  /** Deletes the stylesheet rules that only a coarse pointer gives the layer's elements, and returns how many there were. */
  const dropCoarseRules = (layer: Locator) => layer.evaluate(root => {
    const elements = [...root.querySelectorAll('*')]
    const styles = (selector: string) => elements.some(element => element.matches(selector.replace(/::[\w-]+/g, '')))
    let dropped = 0
    const walk = (parent: CSSStyleSheet | CSSGroupingRule | CSSStyleRule, coarse: boolean, applies: boolean) => {
      for (let i = parent.cssRules.length - 1; i >= 0; i--) {
        const rule = parent.cssRules[i]!
        const inCoarse = coarse || (rule instanceof CSSMediaRule && /pointer:\s*coarse/.test(rule.conditionText))
        const matches = rule instanceof CSSStyleRule ? styles(rule.selectorText.replace(/&/g, '*')) : applies
        if (inCoarse && matches) { parent.deleteRule(i); dropped++ }
        else if ('cssRules' in rule) walk(rule as CSSGroupingRule, inCoarse, matches)
      }
    }
    for (const sheet of document.styleSheets) walk(sheet, false, false)
    return dropped
  })

  /**
   * The controls are drawn on a coarse pointer as on a fine one: the hit area is invisible. The pixels are compared on
   * the coarse page itself, with and without its coarse-pointer rules, because its grid headers are taller and Chromium
   * on Linux antialiases the same control differently on another page. Without those rules, every computed style of the
   * controls must be the fine page's, along with their text, size and subpixel offset and what their ancestors do to them.
   * `levels` is how far one colour channel of a pixel may differ, of 255.
   */
  async function sameDrawing(page: Page, file: string, layer: string, names: string[], { enabledByHand = [], levels = 0 }: { enabledByHand?: string[]; levels?: number } = {}): Promise<void> {
    const clips = (on: Page) => on.locator(`[data-officeview-ui=${layer}]`).evaluate((root, [labels, drawnSrc]) => {
      const drawn = new Function(`return ${drawnSrc}`)() as (control: Element) => Box
      return labels.map(label => {
        const r = drawn(root.querySelector(`[aria-label="${label}"]`)!)
        return { x: Math.floor(r.x) - 4, y: Math.floor(r.y) - 4, width: Math.ceil(r.width) + 8, height: Math.ceil(r.height) + 8, fraction: [r.x % 1, r.y % 1] }
      })
    }, [names, drawnBox.toString()] as const)
    /** Every computed style of the controls, their pseudo-elements and the box drawn behind them, but for the distance
     * to the pane's bottom edge: the pane is shorter on a coarse pointer. Then their text, and the ancestors' effects. */
    const looks = (on: Page) => on.locator(`[data-officeview-ui=${layer}]`).evaluate((root, labels) => {
      const effects: string[] = []
      for (let node: Element | null = root; node; node = node.parentElement) {
        const { opacity, filter, transform, mixBlendMode, visibility } = getComputedStyle(node)
        effects.push([opacity, filter, transform, mixBlendMode, visibility].join(' '))
      }
      return { effects, controls: labels.map(label => {
        const control = root.querySelector(`[aria-label="${label}"]`)!, behind = control.previousElementSibling
        const parts = [control, ...control.querySelectorAll('*'), ...(behind?.matches('[data-ov-paper-box]') ? [behind] : [])]
        return { text: control.textContent, styles: parts.map(part => ['', '::before', '::after'].map(pseudo => {
          const computed = getComputedStyle(part, pseudo)
          return Object.fromEntries([...computed].filter(property => property !== 'bottom' && property !== 'inset-block-end').map(property => [property, computed.getPropertyValue(property)]))
        })) }
      }) }
    }, names)
    const coarseClips = await clips(page)
    let fineLooks: Awaited<ReturnType<typeof looks>>
    // hasTouch: false explicitly: a context opened beside a touch one otherwise matches pointer: coarse in Chromium.
    const fine = await page.context().browser()!.newContext({ viewport: { width: 1280, height: 800 }, hasTouch: false, baseURL: test.info().project.use.baseURL })
    try {
      const other = await fine.newPage()
      await openOn(other, file, layer, 'fine')
      for (const name of enabledByHand) await other.getByLabel(name, { exact: true }).evaluate(node => node.removeAttribute('disabled'))
      fineLooks = await looks(other)
      const fineClips = await clips(other)
      for (const [i, name] of names.entries()) {
        const { fraction: a, ...coarseClip } = coarseClips[i]!, { fraction: b, ...fineClip } = fineClips[i]!
        expect(b.map(v => v.toFixed(2)), `${name} sits at the same subpixel offset on both pointers`).toEqual(a.map(v => v.toFixed(2)))
        expect([fineClip.width, fineClip.height], `${name} is drawn at the same size`).toEqual([coarseClip.width, coarseClip.height])
      }
    } finally {
      await fine.close()
    }
    const shoot = async () => { const shots: Buffer[] = []; for (const { fraction: _, ...clip } of coarseClips) shots.push(await page.screenshot({ clip })); return shots }
    const coarseShots = await shoot()
    expect(await dropCoarseRules(page.locator(`[data-officeview-ui=${layer}]`)), 'the coarse-pointer rules of the layer').toBeGreaterThan(0)
    expect(await clips(page), 'the fine-pointer rules draw the controls in the same place').toEqual(coarseClips)
    expect(await looks(page), 'without the coarse-pointer rules, the controls are styled as on a fine pointer').toEqual(fineLooks)
    const fineShots = await shoot()
    for (const [i, name] of names.entries()) {
      const gap = await largestGap(page, coarseShots[i]!, fineShots[i]!)
      if (gap > levels) for (const [pointer, body] of [['coarse', coarseShots[i]!], ['fine', fineShots[i]!]] as const) await test.info().attach(`${name}, ${pointer} pointer`, { body, contentType: 'image/png' })
      expect(gap, `${name} draws the same on a coarse and a fine pointer`).toBeLessThanOrEqual(levels)
    }
  }

  const TARGET_SIZE = 44

  test('the slicer\'s Clear Filter fills the room between the column headers and the first item, drawn at its own size', async ({ page }) => {
    const layer = await openOn(page, 'slicer-light1.xlsx', 'slicer-layer', 'coarse')
    // At zoom 1 this slicer sits 11 px under the column headers' Actions buttons and 5 px above its first item, so
    // 44 px of height does not fit between them: the hit area takes all of it and covers neither.
    const [clear] = await hitAreas(layer, ['Clear Filter'])
    const layerTop = (await layer.boundingBox())!.y, firstItem = (await layer.locator('[data-slicer-item]').first().boundingBox())!
    expect(clear!.drawn.height, 'the drawn button is smaller than the target').toBeLessThan(TARGET_SIZE)
    expect(firstItem.y - layerTop, 'the room is under 44 px').toBeLessThan(TARGET_SIZE)
    expect(Math.abs(clear!.run.top - layerTop), `hit area top ${clear!.run.top} meets the layer top ${layerTop}`).toBeLessThanOrEqual(1)
    expect(Math.abs(clear!.run.bottom - firstItem.y), `hit area bottom ${clear!.run.bottom} meets the first item ${firstItem.y}`).toBeLessThanOrEqual(1)
    expect(clear!.run.right - clear!.run.left, 'and is at least 44 wide').toBeGreaterThanOrEqual(TARGET_SIZE)
    expect(await page.evaluate(y => document.elementFromPoint(400, y - 1)?.closest('[data-officeview-ui=slicer-layer]'), layerTop), 'the column header above keeps its pixels').toBeNull()
    expect(await ownBoxes(layer.locator('[data-slicer-item]')), 'every item keeps its whole box').toBe(true)
    expect(await ownBoxes(layer.getByRole('button', { name: 'Multi-Select unavailable' })), 'Multi-Select keeps its whole box').toBe(true)
    await sameDrawing(page, 'slicer-light1.xlsx', 'slicer-layer', ['Clear Filter', 'Multi-Select unavailable'])
  })

  test('with room (zoomed in), the slicer\'s Clear Filter is a 44 x 44 tap target clear of the items', async ({ page }) => {
    const layer = await openOn(page, 'slicer-light1.xlsx', 'slicer-layer', 'coarse')
    const before = (await layer.getByRole('button', { name: 'Clear Filter' }).boundingBox())!
    await page.getByRole('button', { name: 'Zoom in' }).click()
    // The zoom keeps the active cell in view, which scrolls the slicer's header under the column headers: back to A1.
    await page.getByRole('grid').focus()
    await page.keyboard.press('Control+Home')
    await expect.poll(async () => (await layer.getByRole('button', { name: 'Clear Filter' }).boundingBox())?.height ?? 0).toBeGreaterThan(before.height + 2)
    const [clear] = await hitAreas(layer, ['Clear Filter'])
    expect(clear!.drawn.height, 'the drawn button is still smaller than the target').toBeLessThan(TARGET_SIZE)
    expect(clear!.square.width, `Clear Filter hit square ${JSON.stringify(clear!.square)}`).toBeGreaterThanOrEqual(TARGET_SIZE)
    expect(await ownBoxes(layer.locator('[data-slicer-item]')), 'every item keeps its whole box').toBe(true)
    expect(await ownBoxes(layer.getByRole('button', { name: 'Multi-Select unavailable' })), 'Multi-Select keeps its whole box').toBe(true)
  })

  test('the timeline\'s level select and Clear are 44 x 44 tap targets that do not overlap, drawn at their own size', async ({ page }) => {
    const layer = await openOn(page, 'timeline-light1-months.xlsx', 'timeline-layer', 'coarse')
    // A disabled control takes no hit area (R9 exempts Multi-Select for the same reason): with nothing selected, Clear
    // has no ::after to swallow taps on the paper around it. The fixture saves no selection, so Clear is enabled by
    // hand for the rest, as the S3-R2 ring check above does.
    const clear = layer.getByRole('button', { name: 'Clear timeline selection' })
    await expect(clear).toBeDisabled()
    expect(await clear.evaluate(node => getComputedStyle(node, '::after').content), 'no hit area while disabled').toBe('none')
    await clear.evaluate(node => node.removeAttribute('disabled'))
    expect(await clear.evaluate(node => getComputedStyle(node, '::after').content), 'a hit area once enabled').toBe('""')
    const areas = await hitAreas(layer, ['Timeline level', 'Clear timeline selection'])
    for (const { label, drawn, square } of areas) {
      expect(drawn.height, `${label}: the drawn control is smaller than the target`).toBeLessThan(TARGET_SIZE)
      expect(square.width, `${label} hit square ${JSON.stringify(square)}`).toBeGreaterThanOrEqual(TARGET_SIZE)
    }
    // The two drawn controls already overlap (Clear is drawn over the select's left edge); the hit areas added
    // around them do not: Clear's ::after ends at or before the select's box, the select's own hit area.
    const edges = await layer.evaluate(root => {
      const clear = root.querySelector('[aria-label="Clear timeline selection"]')!, level = root.querySelector('[aria-label="Timeline level"]')!
      const after = getComputedStyle(clear, '::after')
      return { afterRight: clear.getBoundingClientRect().right - 1 - Number.parseFloat(after.right), levelLeft: level.getBoundingClientRect().left }
    })
    expect(edges.afterRight, `Clear's hit area right ${edges.afterRight} vs the select's left ${edges.levelLeft}`).toBeLessThanOrEqual(edges.levelLeft + 0.5)
    expect(await ownBoxes(layer.locator('[data-timeline-index]')), 'every period keeps its whole box').toBe(true)
    // The keyboard ring is drawn around the drawn box, not the grown hit area, in the paper's ring colour.
    const level = layer.getByRole('combobox', { name: 'Timeline level' }), box = layer.locator('[data-ov-paper-box]')
    await page.keyboard.press('Shift')
    await level.focus()
    expect(await style(level, 'outline-style'), 'the select itself draws no ring').toBe('none')
    expect([await style(box, 'outline-style'), await style(box, 'outline-width'), await style(box, 'outline-offset'), await style(box, 'outline-color')]).toEqual(['solid', '2px', '2px', 'rgb(113, 113, 122)'])
    await level.blur()
    expect(await style(box, 'outline-style'), 'no ring once focus leaves').toBe('none')
    // Last: it takes the coarse-pointer rules off the page.
    // One level: Chromium on Linux redraws Clear's rounded corner one level apart even when no style has changed.
    await sameDrawing(page, 'timeline-light1-months.xlsx', 'timeline-layer', ['Timeline level', 'Clear timeline selection'], { enabledByHand: ['Clear timeline selection'], levels: 1 })
  })

  test('zoomed far out, the timeline\'s header hit areas stop above the periods (PR #134 review)', async ({ page }) => {
    const layer = await openOn(page, 'timeline-light1-months.xlsx', 'timeline-layer', 'coarse')
    await layer.getByRole('button', { name: 'Clear timeline selection' }).evaluate(node => node.removeAttribute('disabled'))
    const zoomOut = page.getByRole('button', { name: 'Zoom out' })
    while (await zoomOut.isEnabled()) await zoomOut.click()
    await page.getByRole('grid').focus()
    await page.keyboard.press('Control+Home')
    // On a coarse pointer the select's border box is its hit area; the span behind it is what is drawn.
    const drawn = layer.locator('[data-ov-paper-box]')
    await expect.poll(async () => (await drawn.boundingBox())?.height ?? 99, 'the header is drawn far below 44 px').toBeLessThan(12)
    expect(await ownBoxes(layer.locator('[data-timeline-index]')), 'every period keeps its whole box').toBe(true)
  })
})
