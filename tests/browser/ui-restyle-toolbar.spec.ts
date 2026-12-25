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
    expect(facts.control).toBe(32)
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

test.describe('name box, keyboard Go To', () => {
  test.use({ viewport: { width: 1280, height: 800 } })
  test('type A6, Tab to Go To, Enter: navigates to A6; Tab out of the navigator reverts an edit', async ({ page }) => {
    await openViewer(page, 'f2-1k.xlsx')
    await nameBox(page).fill('B2')
    await nameBox(page).press('Enter')
    await expect(nameBox(page)).toHaveValue('B2')
    await nameBox(page).fill('A6')
    await page.keyboard.press('Tab')
    await expect(page.getByRole('button', { name: 'Go To' })).toBeFocused()
    await expect(nameBox(page)).toHaveValue('A6')
    await page.keyboard.press('Enter')
    await expect(nameBox(page)).toHaveValue('A6')
    await expect(page.getByRole('grid')).toHaveAttribute('aria-activedescendant', /.+/)
    const active = await page.evaluate(() => {
      const id = document.querySelector('[role=grid]')!.getAttribute('aria-activedescendant')
      const cell = id ? document.getElementById(id) : null
      return cell?.getAttribute('aria-label') ?? cell?.textContent ?? ''
    })
    expect(active).toMatch(/^A6\b/)
    // An edit abandoned by tabbing past Go To reverts to the active cell.
    await nameBox(page).fill('D9')
    await page.keyboard.press('Tab')
    await page.keyboard.press('Tab')
    await expect(page.getByRole('button', { name: 'Go To' })).not.toBeFocused()
    await expect(nameBox(page)).toHaveValue('A6')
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

/** S2-R11: a coarse pointer on a pane under 480 px moves the zoom controls into More sheet actions, so the toolbar
 * keeps at most two rows (S2-R9) and the sheet keeps the height a third row would take. */
test.describe('toolbar, 356 px coarse viewer', () => {
  test.use({ viewport: { width: 356, height: 740 }, hasTouch: true, isMobile: true })
  test('at most two rows; zoom in and out from the More sheet actions menu', async ({ page }) => {
    await openViewer(page, 'f2-1k.xlsx')
    test.skip(!(await page.evaluate(() => matchMedia('(pointer: coarse)').matches)), 'this engine does not emulate a coarse pointer')
    const facts = await page.evaluate(() => {
      const bar = document.querySelector('[data-officeview-ui=sheet-toolbar]') as HTMLElement
      const pane = document.querySelector('[data-testid=officeview-sheet-pane]') as HTMLElement
      const rows = new Set([...bar.children].filter(c => c.getBoundingClientRect().width > 0 && c.getBoundingClientRect().height > 0)
        .map(c => Math.round(c.getBoundingClientRect().top)))
      const style = getComputedStyle(bar)
      return { pane: pane.getBoundingClientRect().toJSON(), bar: bar.getBoundingClientRect().toJSON(), rows: rows.size,
        pad: parseFloat(style.paddingTop) + parseFloat(style.paddingBottom) + parseFloat(style.borderBottomWidth), gap: parseFloat(style.rowGap) }
    })
    expect(facts.pane.width, 'the pane is narrower than 480 px').toBeLessThan(480)
    expect(facts.rows, 'toolbar rows').toBeLessThanOrEqual(2)
    expect(facts.bar.height, 'toolbar height').toBeLessThanOrEqual(2 * TARGET + facts.gap + facts.pad + 0.5)
    // Nothing sits between the toolbar and the sheet: the pane starts where the two-row toolbar ends.
    expect(facts.pane.top - facts.bar.bottom, 'chrome between the toolbar and the pane').toBeLessThanOrEqual(0.5)
    await expect(toolbar(page).getByTestId('officeview-zoom-controls')).toHaveCount(0)
    const more = page.getByRole('button', { name: 'More sheet actions' })
    await more.click()
    const reset = page.getByRole('menuitem', { name: 'Reset zoom' })
    await expect(reset).toContainText('100%')
    await page.getByRole('menuitem', { name: 'Zoom in' }).click()
    await expect(page.getByRole('menu')).toHaveCount(0)
    await more.click()
    await expect(reset).not.toContainText('100%')
    await page.getByRole('menuitem', { name: 'Zoom out' }).click()
    await more.click()
    await expect(reset).toContainText('100%')
    for (const name of ['Zoom out', 'Reset zoom', 'Zoom in']) {
      const box = (await page.getByRole('menuitem', { name }).boundingBox())!
      expect(box.height, `${name} height`).toBeGreaterThanOrEqual(TARGET - 0.5)
      expect(box.x + box.width, `${name} inside the viewport`).toBeLessThanOrEqual(356.5)
    }
  })
})

test.describe('one-row toolbar, dark', () => {
  test.use({ viewport: { width: 1280, height: 800 } })
  test('the name box border is the 3:1 input colour', async ({ page }) => {
    await page.emulateMedia({ colorScheme: 'dark' })
    await openViewer(page, 'f2-1k.xlsx')
    expect(await nameBox(page).evaluate(el => getComputedStyle(el).borderTopColor)).toBe('rgb(107, 118, 128)')
  })
})

test.describe('inline Find arrows', () => {
  test.use({ viewport: { width: 1280, height: 800 } })
  for (const scheme of ['light', 'dark'] as const) {
    test(`Previous and Next match draw in the icon colour, not the text colour; disabled, the muted colour (${scheme})`, async ({ page }) => {
      await page.emulateMedia({ colorScheme: scheme })
      await openViewer(page, 'f2-1k.xlsx')
      const facts = () => page.evaluate(() => {
        const root = document.querySelector('[data-officeview-sheet-instance]') as HTMLElement
        const resolve = (token: string) => {
          const probe = document.createElement('span')
          probe.style.color = `var(${token})`
          root.appendChild(probe)
          const color = getComputedStyle(probe).color
          probe.remove()
          return color
        }
        const arrow = (name: string) => getComputedStyle(document.querySelector(`[aria-label="${name}"]`)!).color
        return { icon: resolve('--ov-color-icon'), text: resolve('--ov-color-text'), muted: resolve('--ov-color-muted'), prev: arrow('Previous match'), next: arrow('Next match') }
      })
      // No query: the arrows are disabled and take the kit icon button's muted colour (fix round 1).
      await expect(page.getByRole('button', { name: 'Previous match' })).toBeDisabled()
      const idle = await facts()
      expect([idle.prev, idle.next]).toEqual([idle.muted, idle.muted])
      // With matches, the enabled arrows draw in the icon colour, not the text colour.
      await page.getByRole('searchbox', { name: 'Search document' }).fill('1')
      await expect(page.getByRole('button', { name: 'Previous match' })).toBeEnabled()
      // The kit colour transition (150 ms) runs from muted to the icon colour.
      await expect.poll(async () => { const f = await facts(); return [f.prev, f.next] }).toEqual([idle.icon, idle.icon])
      expect(idle.icon).not.toBe(idle.text)
    })
  }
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

/**
 * Stage 2 Task 4 (Review Focus 2): what is drawn over the paper keeps canvas tokens in dark mode, where the chrome
 * accent is near-white on a white sheet. The resize guide and its label are measured on a real drag. No browser
 * fixture produces a stale pivot formula, so the stale mark is checked as a token: a probe carrying the mark's own
 * inline background (pinned by tests/xlsx-viewer-pivot-dependents.test.tsx) inside the viewer's theme root.
 */
test.describe('over the paper, dark', () => {
  test.use({ viewport: { width: 1280, height: 800 } })
  test('the resize guide, its label and the stale-mark token keep their canvas colours', async ({ page }) => {
    await page.emulateMedia({ colorScheme: 'dark' })
    await openViewer(page, 'f2-1k.xlsx')
    // A dark-only fact first: the header strip is the dark header token, so the checks below run in the dark theme.
    expect(await page.locator('[data-officeview-ui=grid-headers]').evaluate(el => getComputedStyle(el).backgroundColor)).toBe('rgb(34, 40, 47)')
    const edge = (await page.locator('[data-resize-column="1"]').first().boundingBox())!
    await page.mouse.move(edge.x + edge.width / 2, edge.y + edge.height / 2)
    await page.mouse.down()
    await page.mouse.move(edge.x + edge.width / 2 + 40, edge.y + edge.height / 2, { steps: 4 })
    const guide = page.locator('[data-officeview-ui="resize-guide"]')
    await expect(guide).toBeVisible()
    const facts = await guide.evaluate(el => {
      const label = getComputedStyle(el.querySelector('span')!)
      return { guide: getComputedStyle(el).backgroundColor, label: label.backgroundColor, text: label.color, radius: label.borderRadius, font: label.fontFamily, accent: getComputedStyle(el).getPropertyValue('--ov-color-accent').trim() }
    })
    await page.mouse.up()
    // The guide is drawn over white paper, so it takes the selection token: the accent tier in dark too, not the signal tier.
    expect(facts.accent).toBe('#b32a2a')
    expect(facts.guide).toBe('rgb(179, 42, 42)')
    expect(facts.label).toBe('rgb(179, 42, 42)')
    expect(facts.text).toBe('rgb(255, 255, 255)')
    expect(facts.radius).toBe('4px')
    expect(facts.font).toMatch(/^Roboto, "Noto Sans TC", system-ui/)
    const stale = await page.locator('[data-officeview-ui=grid-headers]').evaluate(el => {
      const probe = el.ownerDocument.createElement('span')
      probe.style.background = 'var(--ov-color-find-active)'
      el.append(probe)
      const colour = getComputedStyle(probe).backgroundColor
      probe.remove()
      return colour
    })
    expect(stale).toBe('rgb(179, 42, 42)')
  })
})

/** Stage 2 Task 4: header actions and the sort dialog on the kit, measured with the real stylesheet. */
test.describe('header actions and sort dialog', () => {
  test.use({ viewport: { width: 1280, height: 800 } })
  test('an applied sort is text colour plus a 2 px accent dot; idle glyphs keep the icon colour; the dialog lays levels out as rows', async ({ page }) => {
    await openViewer(page, 'f2-1k.xlsx')
    const cycle = page.getByRole('button', { name: 'Cycle sort column A' })
    await page.locator('[role=columnheader][aria-label^="Column A"]').first().hover()
    expect(await page.getByRole('button', { name: 'Cycle sort column B' }).evaluate(el => getComputedStyle(el).color)).toBe('rgb(74, 85, 96)')
    // QUIET still fades by opacity (the kit's colour transition must not replace it).
    expect(await page.getByRole('button', { name: 'Cycle sort column B' }).evaluate(el => getComputedStyle(el).transitionProperty)).toBe('opacity')
    await cycle.click()
    await expect(cycle).toHaveAttribute('aria-pressed', 'true', { timeout: 30_000 })
    // The kit's 150 ms colour transition runs from the idle icon colour to the text colour.
    await expect.poll(() => cycle.evaluate(el => getComputedStyle(el).color)).toBe('rgb(51, 51, 51)')
    const applied = await cycle.evaluate(el => {
      const dot = el.querySelector('[data-applied-mark]')!, d = dot.getBoundingClientRect(), b = el.getBoundingClientRect(), icon = el.querySelector('svg')!.getBoundingClientRect()
      return { color: getComputedStyle(el).color, dot: getComputedStyle(dot).backgroundColor, w: d.width, h: d.height, below: d.top - icon.bottom, centre: d.left + d.width / 2 - (icon.left + icon.width / 2), inside: d.bottom <= b.bottom }
    })
    expect(applied.color).toBe('rgb(51, 51, 51)')
    expect(applied.dot).toBe('rgb(179, 42, 42)')
    expect([applied.w, applied.h]).toEqual([2, 2])
    expect(applied.below).toBeGreaterThanOrEqual(0)
    expect(applied.below).toBeLessThanOrEqual(4)
    expect(Math.abs(applied.centre)).toBeLessThanOrEqual(1)
    expect(applied.inside).toBe(true)

    await page.getByRole('button', { name: 'More sort options for A' }).click()
    const dialog = page.getByRole('dialog', { name: 'Sort worksheet' })
    await expect(dialog.getByRole('textbox', { name: 'Column level 1' })).toBeVisible()
    await dialog.getByRole('button', { name: 'Add level' }).click()
    const layout = await dialog.evaluate(el => {
      const mid = (e: Element) => { const r = e.getBoundingClientRect(); return r.top + r.height / 2 }
      const row = el.querySelector('[data-sort-level]')!
      const parts = [row.querySelector('legend')!, row.querySelector('input')!, row.querySelector('select')!, ...row.querySelectorAll('button')]
      const cancel = [...el.querySelectorAll('button')].find(b => b.textContent === 'Cancel')!, ok = [...el.querySelectorAll('button')].find(b => b.textContent === 'OK')!
      return { centres: parts.map(mid), legendLeft: parts[0].getBoundingClientRect().left, inputLeft: parts[1].getBoundingClientRect().left, cancelRight: cancel.getBoundingClientRect().right, okLeft: ok.getBoundingClientRect().left, okRight: ok.getBoundingClientRect().right, dialogRight: el.getBoundingClientRect().right, title: getComputedStyle(el.querySelector('h2')!).fontWeight, scroll: el.scrollWidth - el.clientWidth }
    })
    // One row per level: the legend, column, direction and the three icon buttons share a centre line.
    for (const c of layout.centres) expect(Math.abs(c - layout.centres[0])).toBeLessThanOrEqual(1)
    expect(layout.legendLeft).toBeLessThan(layout.inputLeft)
    expect(layout.cancelRight).toBeLessThanOrEqual(layout.okLeft)
    expect(layout.dialogRight - layout.okRight).toBeLessThanOrEqual(24)
    expect(layout.title).toBe('600')
    expect(layout.scroll).toBeLessThanOrEqual(0)
    await dialog.getByRole('button', { name: 'Cancel' }).click()
    await expect(dialog).toBeHidden()
  })
})

test.describe('sort dialog, phone', () => {
  test.use({ viewport: { width: 390, height: 844 }, hasTouch: true, isMobile: true })
  test('no horizontal scroll; every control a 44 px target; the footer stays in view', async ({ page }) => {
    await openViewer(page, 'f2-1k.xlsx')
    test.skip(!(await page.evaluate(() => matchMedia('(pointer: coarse)').matches)), 'this engine does not emulate a coarse pointer')
    const more = page.getByRole('button', { name: 'More sort options for A' })
    if (!(await more.isVisible())) await page.getByRole('button', { name: 'Actions for column A' }).first().click()
    await more.click()
    const dialog = page.getByRole('dialog', { name: 'Sort worksheet' })
    await expect(dialog.getByRole('textbox', { name: 'Column level 1' })).toBeVisible()
    for (let i = 0; i < 4; i++) await dialog.getByRole('button', { name: 'Add level' }).click()
    const facts = await dialog.evaluate(el => {
      const box = el.getBoundingClientRect()
      const targets = [...el.querySelectorAll<HTMLElement>('button, input:not([type=checkbox]), select, label:has(input[type=checkbox])')].map(t => ({ name: t.getAttribute('aria-label') ?? t.textContent ?? '', w: t.getBoundingClientRect().width, h: t.getBoundingClientRect().height }))
      const ok = [...el.querySelectorAll('button')].find(b => b.textContent === 'OK')!.getBoundingClientRect()
      return { scroll: el.scrollWidth - el.clientWidth, right: box.right, targets, okBottom: ok.bottom, dialogBottom: box.bottom }
    })
    expect(facts.scroll).toBeLessThanOrEqual(0)
    expect(facts.right).toBeLessThanOrEqual(390.5)
    for (const t of facts.targets) {
      expect(t.h, `${t.name} height`).toBeGreaterThanOrEqual(43.5)
      if (!/Level|Case|header/.test(t.name)) expect(t.w, `${t.name} width`).toBeGreaterThanOrEqual(43.5)
    }
    expect(facts.okBottom).toBeLessThanOrEqual(facts.dialogBottom + 0.5)
  })
})
