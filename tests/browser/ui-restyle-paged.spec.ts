/**
 * Viewer restyle Stage 4, Task 6: the paged viewer's toolbar, menus, status line and print notice on the kit, in a
 * real browser with the real stylesheet (the `chromium` project). Page: src/debug/viewer-e2e.html (the shipped
 * <OfficeFile>; `theme=` sets the theme); documents are built here and routed in, as ui-motion.spec.ts does.
 *
 * Covers plan Review Focus 1 (the disabled compact `Copy selection` row) and 2 (375 px fine pointer, a 3-digit page
 * count at 250%; the 4-digit case is paged-toolbar.spec.ts `compact 375x667 fine pointer, 4-digit page count`).
 * `OV_S4_EVIDENCE=<dir>` writes the stage screenshots there; otherwise they go to the test's output folder.
 */
import { expect, test, type Page } from '@playwright/test'
import { join } from 'node:path'
import { buildDocx, buildPptx } from '../../src/testdata/ooxml-builders'

const lines = (n: number, prefix = 'Line') => Array.from({ length: n }, (_, i) => ({ runs: [{ text: `${prefix} ${i + 1} of the paged toolbar test document, with enough words to wrap.` }] }))

const fixtures = new Map<string, Promise<Uint8Array>>()
function fixture(name: string): Promise<Uint8Array> {
  if (!fixtures.has(name)) {
    fixtures.set(name, name === 'Report.docx' ? buildDocx(lines(220))
      : name === 'Hundred.docx' ? buildDocx(lines(4900, 'Row'))
        : name === 'Deck.pptx' ? buildPptx([{ off: ['914400', '914400'], ext: ['7315200', '1828800'], paragraphs: [{ runs: [{ text: 'Slide text for the restyle test' }] }] }])
          : Promise.reject(new Error(`no fixture ${name}`)))
  }
  return fixtures.get(name)!
}

const PRINT_CHUNK_PATH = '/src/components/paged/printDocument.ts'
const PRINT_CHUNK = (url: URL) => url.pathname === PRINT_CHUNK_PATH

/** A console error a test may log: matched by exact text and source URL, never by a pattern. */
type Allowance = (text: string, url: string) => boolean
const pathOf = (url: string): string | null => { try { return new URL(url).pathname } catch { return null } }
/** The one error the print-notice step induces: the aborted print chunk's own load failure. */
const isInducedPrintFailure: Allowance = (text, url) => text === 'Failed to load resource: net::ERR_FAILED' && pathOf(url) === PRINT_CHUNK_PATH
/**
 * Ctrl+wheel zoom logs this once: OfficeDoc's React `onWheel` (a passive listener) calls preventDefault. The zoom
 * still applies, and the native non-passive `suppressPageZoom` listener is what stops the browser's page zoom.
 */
const isPassiveWheel: Allowance = (text) => text === 'Unable to preventDefault inside passive event listener invocation.'

async function open(page: Page, name: string, query: Record<string, string> = {}): Promise<void> {
  await page.route((url) => url.pathname.startsWith('/__fixtures/'), async (route) => {
    const requested = decodeURIComponent(new URL(route.request().url()).pathname.slice('/__fixtures/'.length))
    await route.fulfill({ body: Buffer.from(await fixture(requested)), contentType: 'application/octet-stream' })
  })
  await page.goto(`/src/debug/viewer-e2e.html?${new URLSearchParams({ src: `/__fixtures/${name}`, name: '1', ...query })}`)
  await page.locator('[data-officeview-root] canvas').first().waitFor({ timeout: 60_000 })
  await toolbar(page).waitFor()
  await page.evaluate(() => document.fonts.ready)
}

const toolbar = (page: Page) => page.getByRole('toolbar', { name: 'Document toolbar' })
const statusLine = (page: Page) => page.getByTestId('officeview-status')
const menu = (page: Page, name: string) => page.getByRole('menu', { name })
const coarse = (page: Page) => page.evaluate(() => matchMedia('(pointer: coarse)').matches)
const motionSettled = (page: Page) => page.waitForFunction(() => document.getAnimations().every((a) => a.playState !== 'running'))
/** A token's computed colour, resolved through a probe inside the viewer's theme root. */
const tokenColour = (page: Page, token: string) => page.evaluate((name) => {
  const probe = document.createElement('div')
  probe.style.background = `var(${name})`
  document.querySelector('[data-ov-theme-root]')!.appendChild(probe)
  const value = getComputedStyle(probe).backgroundColor
  probe.remove()
  return value
}, token)

async function shot(page: Page, name: string): Promise<void> {
  await motionSettled(page)
  const dir = process.env.OV_S4_EVIDENCE
  await page.screenshot({ path: dir ? join(dir, `s4-${name}.png`) : test.info().outputPath(`s4-${name}.png`) })
}

interface Seen { errors: string[]; warnings: string[]; allowed: string[]; allow: Allowance | null }
/** Console errors and warnings, page errors included. While `allow` is set, the errors it matches go to `allowed`. */
function watchConsole(page: Page, allow: Allowance | null = null): Seen {
  const seen: Seen = { errors: [], warnings: [], allowed: [], allow }
  page.on('pageerror', (e) => seen.errors.push(`pageerror: ${e.message}`))
  page.on('console', (m) => {
    if (m.type() === 'error') (seen.allow?.(m.text(), m.location().url) ? seen.allowed : seen.errors).push(`${m.text()} (${m.location().url})`)
    if (m.type() === 'warning') seen.warnings.push(m.text())
  })
  return seen
}
function reportConsole(seen: Seen): void {
  console.log(`[s4-console] ${test.info().title}: ${seen.errors.length} errors, ${seen.allowed.length} allowed (${seen.allowed.join(' | ')}), ${seen.warnings.length} warnings${seen.warnings.length ? ` (${seen.warnings.join(' | ')})` : ''}`)
  expect(seen.errors).toEqual([])
}

/** The kit icon buttons: every toolbar control except the zoom readout, a small text button sized by its label. */
const iconButtons = (page: Page) => toolbar(page).evaluate((bar) => [...bar.querySelectorAll<HTMLElement>('button[data-ov-control]')]
  .filter((b) => b.getAttribute('data-ov-control') !== 'zoom-reset')
  .map((b) => ({ key: b.getAttribute('data-ov-control'), width: b.getBoundingClientRect().width, height: b.getBoundingClientRect().height })))

test('the console allowances match only their own error: another failed load or import still counts', () => {
  const base = 'http://127.0.0.1:4173'
  expect(isInducedPrintFailure('Failed to load resource: net::ERR_FAILED', `${base}${PRINT_CHUNK_PATH}`)).toBe(true)
  for (const [text, url] of [
    ['Failed to load resource: net::ERR_FAILED', `${base}/src/components/paged/PagedChrome.tsx`],
    ['Failed to load resource: net::ERR_FAILED', `${base}/src/styles/officeview.css`],
    ['Failed to load resource: net::ERR_FAILED', `${base}/elsewhere${PRINT_CHUNK_PATH}`],
    ['Failed to load resource: net::ERR_FAILED', `${base}${PRINT_CHUNK_PATH}.map`],
    ['Failed to load resource: net::ERR_FAILED', ''],
    [`TypeError: Failed to fetch dynamically imported module: ${base}${PRINT_CHUNK_PATH}`, `${base}${PRINT_CHUNK_PATH}`],
    [`TypeError: Failed to fetch dynamically imported module: ${base}/src/components/paged/PagedChrome.tsx`, ''],
    ['Failed to load resource: the server responded with a status of 404 (Not Found)', `${base}${PRINT_CHUNK_PATH}`],
  ]) expect(isInducedPrintFailure(text, url), `${text} @ ${url}`).toBe(false)
  expect(isPassiveWheel('Unable to preventDefault inside passive event listener invocation.', '')).toBe(true)
  expect(isPassiveWheel('Failed to load resource: net::ERR_FAILED', '')).toBe(false)
})

test.describe('desktop 1280, fine pointer', () => {
  test.use({ viewport: { width: 1280, height: 800 }, hasTouch: false, isMobile: false })

  test('a 56 px identity bar, a 48 px dock of 32 px kit icon buttons over the 64 px band, and muted 12 px status and zoom pills beside it', async ({ page }) => {
    const seen = watchConsole(page)
    await open(page, 'Report.docx')
    expect(await coarse(page)).toBe(false)
    const row = (selector: string) => page.locator(selector).evaluate((bar) => {
      const box = bar.getBoundingClientRect()
      // in-flow children only: the dock and the zoom pill are the identity bar's out-of-flow children
      const visible = [...bar.children].filter((el) => { const r = el.getBoundingClientRect(); return r.width > 0 && r.height > 0 && getComputedStyle(el).position !== 'absolute' && getComputedStyle(el).visibility !== 'hidden' })
      return { top: box.top, bottom: box.bottom, left: box.left, right: box.right, height: box.height, centre: box.top + box.height / 2, centres: visible.map((el) => { const r = el.getBoundingClientRect(); return { name: el.getAttribute('aria-label') ?? el.getAttribute('data-testid') ?? el.tagName, centre: r.top + r.height / 2 } }) }
    })
    const bar = await row('[data-testid=officeview-toolbar]')
    expect(bar.height).toBe(56)
    expect(bar.centres.map((c) => c.name)).toEqual(expect.arrayContaining(['officeview-title', 'officeview-extension', 'officeview-view-only']))
    for (const c of bar.centres) expect(Math.abs(c.centre - bar.centre), c.name).toBeLessThanOrEqual(1)
    const dock = await row('[data-testid=officeview-dock]')
    expect(dock.height).toBe(48)
    expect(dock.centres.length).toBeGreaterThanOrEqual(3)
    for (const c of dock.centres) expect(Math.abs(c.centre - dock.centre), c.name).toBeLessThanOrEqual(1)
    // The dock, the status pill and the zoom pill all sit inside the band under the pages, apart from each other.
    const band = await row('[data-testid=officeview-status-slot]'), status = await row('[data-testid=officeview-status]'), zoom = await row('[data-testid=officeview-zoom-controls]')
    expect(band.height).toBe(64)
    for (const [name, box] of [['dock', dock], ['status', status], ['zoom', zoom]] as const) {
      expect(box.top, name).toBeGreaterThanOrEqual(band.top)
      expect(box.bottom, name).toBeLessThanOrEqual(band.bottom)
    }
    expect(status.right).toBeLessThan(dock.left)
    expect(dock.right).toBeLessThan(zoom.left)
    expect(Math.abs((dock.left + dock.right) / 2 - (band.left + band.right) / 2)).toBeLessThanOrEqual(1)
    const region = (await page.locator('[data-officeview-root]').boundingBox())!
    expect(region.y + region.height, 'the pages end where the band starts').toBeLessThanOrEqual(band.top + 0.5)
    const buttons = await iconButtons(page)
    expect(buttons.map((b) => b.key)).toEqual(['appearance', 'spine', 'prev', 'next', 'copy', 'print', 'zoom-out', 'zoom-in', 'fit'])
    for (const b of buttons) expect([b.key, b.width, b.height]).toEqual([b.key, 32, 32])
    // One font-size class per kit output (fix round 1): icon buttons stay at the base 13 px, the small readout at 12 px.
    const fontSize = (key: string) => toolbar(page).locator(`button[data-ov-control="${key}"]`).evaluate((el) => getComputedStyle(el).fontSize)
    expect([await fontSize('zoom-in'), await fontSize('zoom-reset')]).toEqual(['13px', '12px'])

    const pill = await statusLine(page).evaluate((el) => { const s = getComputedStyle(el); return { fontSize: s.fontSize, color: s.color, background: s.backgroundColor, height: el.getBoundingClientRect().height } })
    expect(pill).toEqual({ fontSize: '12px', color: await tokenColour(page, '--ov-color-muted'), background: await tokenColour(page, '--ov-color-surface'), height: 40 })
    // The dock is the slate, its glyphs white, in both themes.
    const slate = await page.locator('[data-testid=officeview-dock]').evaluate((el) => ({ background: getComputedStyle(el).backgroundColor, glyph: getComputedStyle(el.querySelector('button[data-ov-control=next]')!).color }))
    expect(slate).toEqual({ background: 'rgb(60, 72, 84)', glyph: 'rgb(255, 255, 255)' })
    reportConsole(seen)
  })

  for (const [theme, pressed] of [['light', 'rgb(236, 236, 236)'], ['dark', 'rgb(57, 67, 78)']] as const) {
    test(`${theme}: the pressed Fit to width shows the hover grey`, async ({ page }) => {
      const seen = watchConsole(page)
      await open(page, 'Report.docx', { theme })
      expect(await tokenColour(page, '--ov-color-hover')).toBe(pressed)
      const fit = toolbar(page).getByLabel('Fit to width')
      if (await fit.getAttribute('aria-pressed') !== 'true') await fit.click()
      await expect(fit).toHaveAttribute('aria-pressed', 'true')
      // Off the button, so the grey is the pressed state, not the hover.
      await page.mouse.move(640, 500)
      await expect(fit).toHaveCSS('background-color', pressed)
      await toolbar(page).getByLabel('Zoom in').click()
      await page.mouse.move(640, 500)
      await expect(fit).toHaveAttribute('aria-pressed', 'false')
      await expect(fit).not.toHaveCSS('background-color', pressed)
      reportConsole(seen)
    })
  }
})

test.describe('phone 390, touch', () => {
  test.use({ viewport: { width: 390, height: 844 }, hasTouch: true, isMobile: true })

  test('every toolbar control and More row is at least 44 px and inside 390; the disabled Copy selection is reachable and inert', async ({ page }) => {
    const seen = watchConsole(page)
    await open(page, 'Report.docx')
    expect(await coarse(page)).toBe(true)
    const controls = await toolbar(page).evaluate((bar) => [...bar.querySelectorAll('button, input')].map((el) => ({ name: el.getAttribute('aria-label'), ...el.getBoundingClientRect().toJSON() as DOMRect })))
    expect(controls.map((c) => c.name)).toEqual(['Appearance', 'Previous page', 'Next page', 'Zoom out', 'Reset zoom', 'Zoom in', 'Find', 'More options'])
    for (const c of controls) {
      expect(c.width, c.name!).toBeGreaterThanOrEqual(44)
      expect(c.height, c.name!).toBeGreaterThanOrEqual(44)
      expect(c.left, c.name!).toBeGreaterThanOrEqual(0)
      expect(c.right, c.name!).toBeLessThanOrEqual(390)
    }
    expect(await toolbar(page).evaluate((bar) => bar.scrollWidth)).toBeLessThanOrEqual(390)

    // Review Focus 1: open from the keyboard, arrow onto the disabled Copy selection; Enter and a tap do nothing.
    await toolbar(page).getByLabel('More options').focus()
    await page.keyboard.press('Enter')
    const more = menu(page, 'More options')
    await expect(more).toBeVisible()
    await motionSettled(page)
    const rows = await more.evaluate((m) => ({ panel: m.getBoundingClientRect().toJSON() as DOMRect, rows: [...m.querySelectorAll('[role^=menuitem]')].map((el) => ({ name: el.textContent, ...el.getBoundingClientRect().toJSON() as DOMRect })) }))
    expect(rows.rows.map((r) => r.name)).toEqual(['Fit to width', 'Copy selection', 'Print'])
    for (const r of rows.rows) {
      expect(r.width, r.name!).toBeGreaterThanOrEqual(44)
      expect(r.height, r.name!).toBeGreaterThanOrEqual(44)
      expect(r.right, r.name!).toBeLessThanOrEqual(390)
    }
    expect(rows.panel.left).toBeGreaterThanOrEqual(0)
    expect(rows.panel.right).toBeLessThanOrEqual(390)
    const copy = more.getByRole('menuitem', { name: 'Copy selection' })
    for (let i = 0; i < 3 && !(await copy.evaluate((el) => el === document.activeElement)); i++) await page.keyboard.press('ArrowDown')
    await expect(copy).toBeFocused()
    await expect(copy).toHaveAttribute('aria-disabled', 'true')
    await page.keyboard.press('Enter')
    await expect(more).toBeVisible()
    await expect(copy).toBeFocused()
    const row = (await copy.boundingBox())!
    await page.touchscreen.tap(row.x + row.width / 2, row.y + row.height / 2)
    await expect(more).toBeVisible()
    reportConsole(seen)
  })

  test('reduced motion: the More menu opens with no animation and every kit transition off', async ({ page }) => {
    const seen = watchConsole(page)
    await page.emulateMedia({ reducedMotion: 'reduce' })
    await open(page, 'Report.docx')
    await toolbar(page).getByLabel('More options').tap()
    await expect(menu(page, 'More options')).toBeVisible()
    const state = await page.evaluate(() => new Promise<{ animations: number[]; transitions: string[] }>((resolve) => requestAnimationFrame(() => resolve({
      animations: document.getAnimations().map((a) => Number(a.effect?.getComputedTiming().duration ?? 0)),
      transitions: [...document.querySelectorAll<HTMLElement>('[class*="ov:motion-reduce:transition-none"]')].map((el) => getComputedStyle(el).transitionProperty),
    }))))
    for (const duration of state.animations) expect(duration).toBeLessThanOrEqual(1)
    expect(state.transitions.length).toBeGreaterThan(5)
    for (const property of state.transitions) expect(property).toBe('none')
    reportConsole(seen)
  })
})

test.describe('compact 375x667, fine pointer, 3-digit page count (Review Focus 2)', () => {
  test.use({ viewport: { width: 375, height: 667 }, hasTouch: false, isMobile: false })

  test('a 100-page document at 250%: the bar is no wider than at a95a81f0 (375), every control is 44 px inside it, the open More menu fits', async ({ page }) => {
    test.setTimeout(240_000)
    const seen = watchConsole(page)
    await open(page, 'Hundred.docx')
    expect(await coarse(page)).toBe(false)
    const pos = page.getByTestId('officeview-page-position')
    await expect(pos).toHaveText(/^1 \/ \d{3}$/, { timeout: 120_000 })
    seen.allow = isPassiveWheel
    await page.mouse.move(187, 400)
    await page.keyboard.down('Control')
    await page.mouse.wheel(0, -229)
    await page.keyboard.up('Control')
    await expect(toolbar(page).getByLabel('Reset zoom')).toHaveText('250%')
    seen.allow = null
    await expect(pos).toHaveText(/^1 \/ \d{3}$/)
    await motionSettled(page)
    const m = await toolbar(page).evaluate((el) => ({
      clientWidth: el.clientWidth,
      scrollWidth: el.scrollWidth,
      buttons: [...el.querySelectorAll('button')].map((b) => ({ name: b.getAttribute('aria-label'), ...b.getBoundingClientRect().toJSON() as DOMRect })),
    }))
    expect(m.clientWidth).toBe(375)
    // Task 3 Step 0 measured the base commit a95a81f0 at `1 / 103`, 250%: scrollWidth 375.
    expect(m.scrollWidth).toBeLessThanOrEqual(375)
    expect(m.buttons.map((b) => b.name)).toEqual(['Appearance', 'Previous page', 'Next page', 'Zoom out', 'Reset zoom', 'Zoom in', 'Find', 'More options'])
    for (const b of m.buttons) {
      expect(b.left, b.name!).toBeGreaterThanOrEqual(0)
      expect(b.right, b.name!).toBeLessThanOrEqual(375)
      expect(b.width, b.name!).toBeGreaterThanOrEqual(44)
      expect(b.height, b.name!).toBeGreaterThanOrEqual(44)
    }
    await toolbar(page).getByLabel('More options').click()
    const more = menu(page, 'More options')
    await expect(more).toBeVisible()
    await motionSettled(page)
    const panel = await more.evaluate((el) => el.getBoundingClientRect().toJSON() as DOMRect)
    expect(panel.left).toBeGreaterThanOrEqual(0)
    expect(panel.top).toBeGreaterThanOrEqual(0)
    expect(panel.right).toBeLessThanOrEqual(375)
    expect(panel.bottom).toBeLessThanOrEqual(667)
    for (const r of await more.evaluate((el) => [...el.querySelectorAll('[role^=menuitem]')].map((i) => ({ name: i.textContent, ...i.getBoundingClientRect().toJSON() as DOMRect })))) {
      expect(r.height, r.name!).toBeGreaterThanOrEqual(44)
      expect(r.right, r.name!).toBeLessThanOrEqual(375)
    }
    await shot(page, 'paged-compact-375-250pct-more-light')
    reportConsole(seen)
  })

  for (const [theme, surface] of [['light', 'rgb(255, 255, 255)'], ['dark', 'rgb(34, 40, 47)']] as const) {
    test(`${theme}: the More menu panel is the surface colour`, async ({ page }) => {
      const seen = watchConsole(page)
      await open(page, 'Report.docx', { theme })
      expect(await tokenColour(page, '--ov-color-surface')).toBe(surface)
      await toolbar(page).getByLabel('More options').click()
      await expect(menu(page, 'More options')).toHaveCSS('background-color', surface)
      reportConsole(seen)
    })
  }
})

/** The ui-host-isolation.html hostile sheet, plus Review Focus 4's red `.app button`, before or after officeview.css. */
const HOSTILE_CSS = 'button{all:unset} *{box-sizing:content-box} .flex{display:block} html{font-size:10px} .app button{padding:20px;color:rgb(1,2,3);background:red;border:3px solid red}'

async function hostile(page: Page, order: 'first' | 'last'): Promise<void> {
  await page.evaluate(([css, first]) => {
    const style = document.createElement('style')
    style.id = 'hostile'
    style.textContent = css
    if (first) document.head.prepend(style)
    else document.head.append(style)
    document.body.classList.add('app')
    const probe = document.createElement('button')
    probe.id = 'host-probe'
    probe.textContent = 'Host button'
    document.body.append(probe)
  }, [HOSTILE_CSS, order === 'first'] as const)
  // The sheet is live: a host's own button takes it.
  expect(await page.locator('#host-probe').evaluate((el) => getComputedStyle(el).paddingTop)).toBe('20px')
}

/** Toolbar buttons and the open menu's rows: box, colours, border and padding. */
const snapshot = (page: Page) => page.evaluate(() => {
  const out: Record<string, unknown> = {}
  const els = document.querySelectorAll('[data-testid=officeview-toolbar] button, [role=menu] [role^=menuitem]')
  els.forEach((el, i) => {
    const s = getComputedStyle(el)
    const b = el.getBoundingClientRect()
    out[`${i}:${el.getAttribute('aria-label') ?? el.textContent}`] = {
      box: [b.x, b.y, b.width, b.height].map((v) => Math.round(v * 2) / 2),
      // A zero-width border paints nothing, so its colour is compared only when the border shows.
      color: s.color, background: s.backgroundColor, border: [s.borderTopWidth, s.borderTopStyle, s.borderTopWidth === '0px' ? 'none' : s.borderTopColor], padding: s.padding,
    }
  })
  return out
})

test.describe('host isolation', () => {
  for (const vp of [{ label: 'regular 1280, Present options open', width: 1280, menu: 'Present options' }, { label: 'compact 390, More open', width: 390, menu: 'More options' }]) {
    test(`${vp.label}: a hostile host sheet first or last changes no toolbar button or menu row`, async ({ page }) => {
      const seen = watchConsole(page)
      await page.setViewportSize({ width: vp.width, height: 800 })
      const run = async (order?: 'first' | 'last') => {
        await open(page, 'Deck.pptx')
        if (order) await hostile(page, order)
        await toolbar(page).getByLabel(vp.menu).focus()
        await page.keyboard.press('Enter')
        await expect(menu(page, vp.menu)).toBeVisible()
        await motionSettled(page)
        const snap = await snapshot(page)
        await page.keyboard.press('Escape')
        await page.unrouteAll({ behavior: 'ignoreErrors' })
        return snap
      }
      const clean = await run()
      expect(Object.keys(clean).filter((k) => k.includes('From beginning')).length).toBe(1)
      expect(Object.keys(clean).length).toBeGreaterThan(8)
      for (const order of ['first', 'last'] as const) expect(await run(order), `host=${order}`).toEqual(clean)
      reportConsole(seen)
    })
  }
})

/** Stage screenshots: the DOCX toolbar and status, compact More, PPTX Present options, the print notice. */
for (const theme of ['light', 'dark'] as const) {
  for (const vp of [{ width: 1280, height: 800, touch: false }, { width: 390, height: 844, touch: true }]) {
    test.describe(`screens ${theme} ${vp.width}`, () => {
      test.use({ viewport: { width: vp.width, height: vp.height }, hasTouch: vp.touch, isMobile: vp.touch, colorScheme: theme })

      test(`${theme} ${vp.width}: toolbar and status, menus and the print notice`, async ({ page }) => {
        const seen = watchConsole(page)
        const compact = vp.width < 600
        const tap = (label: string) => (vp.touch ? toolbar(page).getByLabel(label).tap() : toolbar(page).getByLabel(label).click())
        await open(page, 'Report.docx', { theme })
        await shot(page, `paged-docx-${theme}-${vp.width}`)
        if (compact) {
          await tap('More options')
          await expect(menu(page, 'More options')).toBeVisible()
          await shot(page, `paged-compact-more-${theme}-${vp.width}`)
          await page.keyboard.press('Escape')
        }
        // The print notice: the print chunk fails to load, so the viewer says the document could not be printed.
        seen.allow = isInducedPrintFailure
        await page.route(PRINT_CHUNK, (route) => route.abort())
        if (compact) {
          await tap('More options')
          await menu(page, 'More options').getByRole('menuitem', { name: 'Print' }).click()
        } else await tap('Print')
        const notice = page.locator('[data-ov-print-notice]')
        await expect(notice).toContainText('The document could not be printed. Please try again.')
        const dismiss = page.getByRole('button', { name: 'Dismiss print notice' })
        const box = (await dismiss.boundingBox())!
        expect(Math.min(box.width, box.height)).toBeGreaterThanOrEqual(vp.touch ? 44 : 30)
        await shot(page, `paged-print-notice-${theme}-${vp.width}`)
        await page.unrouteAll({ behavior: 'ignoreErrors' })
        // The allowance closes with the print step, and the failure it allowed really happened, once.
        seen.allow = null
        expect(seen.allowed).toHaveLength(1)

        await open(page, 'Deck.pptx', { theme })
        await tap(compact ? 'More options' : 'Present options')
        await expect(menu(page, compact ? 'More options' : 'Present options').getByRole('menuitem', { name: 'Presenter View' })).toBeVisible()
        await shot(page, `paged-pptx-present-${theme}-${vp.width}`)
        await page.keyboard.press('Escape')
        await page.unrouteAll({ behavior: 'ignoreErrors' })
        reportConsole(seen)
      })
    })
  }
}
