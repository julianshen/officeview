/**
 * Viewer restyle Stage 4, Task 5 (S4-R7, S4-R8): the Presenter View popup on the kit, forced dark, in Chromium (the
 * `slideshow` Playwright project) through src/debug/slideshow-start.tsx (`presenter=1`). jsdom twin: the "Presenter
 * View on the kit" block in tests/slideshow-presenter-view.test.tsx.
 */
import { expect, test, type Locator, type Page } from '@playwright/test'
import { fileURLToPath } from 'node:url'
import { checkIdentity, gitIdentity } from '../../scripts/harness/identity'

const ROOT = fileURLToPath(new URL('../..', import.meta.url))
const BASE = `http://127.0.0.1:${process.env.IV_HARNESS_PORT ?? 4173}`
const PAGE = '/src/debug/slideshow-start.html'

const errors: string[] = []

test.beforeAll(async () => {
  const text = await (await fetch(`${BASE}/__harness-id`)).text()
  let body: unknown = text
  try { body = JSON.parse(text) } catch { /* checkIdentity rejects raw text */ }
  expect(checkIdentity(body, { commit: gitIdentity(ROOT).commit, root: ROOT }), 'harness server identity').toBeNull()
})

// The opener's popup inherits the context's colour scheme: a light OS must still get the dark presenter.
test.use({ colorScheme: 'light' })

test.beforeEach(({ page }) => {
  errors.length = 0
  page.on('pageerror', (e) => errors.push(e.message))
})
test.afterEach(() => {
  expect(errors).toEqual([])
})

const log = (page: Page) => page.evaluate(() => [...window.__slideshowStart!.log])

async function startWithPopup(page: Page): Promise<Page> {
  await page.emulateMedia({ colorScheme: 'light' })
  await page.goto(`${PAGE}?presenter=1&deck=nav`)
  await page.waitForFunction(() => window.__slideshowStart?.ready === true)
  await expect(page.locator('[data-officeview-show]').first()).toBeAttached()
  const popupEvent = page.waitForEvent('popup')
  await page.click('#present-a')
  const popup = await popupEvent
  await popup.emulateMedia({ colorScheme: 'light' })
  await expect.poll(() => log(page)).toContain('a:started')
  await expect(popup.locator('[data-officeview-presenter-view]')).toBeVisible()
  return popup
}

test('a light OS: the presenter popup is dark, Next is primary, Previous is outlined, Black screen presses to the accent, focus draws a ring', async ({ page }) => {
  const popup = await startWithPopup(page)
  expect(await popup.evaluate(() => matchMedia('(prefers-color-scheme: light)').matches)).toBe(true)
  const view = popup.locator('[data-officeview-presenter-view]')
  await expect(view).toHaveCSS('background-color', 'rgb(34, 40, 47)')
  await expect(view).toHaveCSS('color', 'rgb(242, 242, 242)')

  const next = popup.locator('button[aria-label="Next slide"]')
  const previous = popup.locator('button[aria-label="Previous slide"]')
  await expect(next).toHaveCSS('background-color', 'rgb(179, 42, 42)')
  await expect(previous).toHaveCSS('border-top-width', '1px')
  await expect(previous).toHaveCSS('border-top-style', 'solid')
  await expect(previous).toHaveCSS('border-top-color', 'rgb(57, 67, 78)')

  const black = popup.locator('button[aria-label="Black screen"]')
  await black.click()
  await expect(black).toHaveAttribute('aria-pressed', 'true')
  await expect(black).toHaveCSS('background-color', 'rgb(179, 42, 42)')
  await expect(black).toHaveCSS('color', 'rgb(255, 255, 255)')
  await black.click()
  await expect(black).toHaveAttribute('aria-pressed', 'false')

  // Keyboard focus: Previous, then Tab to Next.
  await previous.focus()
  await popup.keyboard.press('Tab')
  await expect(next).toBeFocused()
  await expect(next).toHaveCSS('outline-style', 'solid')
  await expect(next).toHaveCSS('outline-width', '2px')

  await page.evaluate(() => window.__slideshowStart!.sessions.a!.exit())
  await expect.poll(() => popup.isClosed()).toBe(true)
})

const FLUENT_GREYS = ['rgb(32, 31, 30)', 'rgb(43, 42, 41)', 'rgb(59, 58, 57)', 'rgb(96, 94, 92)', 'rgb(200, 198, 196)', 'rgb(161, 159, 157)']
/** Review Focus 4's hostile host rule, class-scoped so it outranks a bare element reset. */
const HOSTILE_CSS = '.app button { padding: 20px; background: red; border: 3px solid red }'

async function shot(page: Page, name: string): Promise<void> {
  const dir = process.env.OV_S4_EVIDENCE
  await page.screenshot({ path: dir ? `${dir}/s4-${name}.png` : test.info().outputPath(`s4-${name}.png`) })
}

/** Computed colours on the view or any descendant that equal a Fluent grey. */
const fluentGreys = (view: Locator) => view.evaluate((root, fluent) => [root, ...root.querySelectorAll('*')].flatMap((el) => {
  const s = getComputedStyle(el)
  return [s.color, s.backgroundColor, s.borderTopColor].filter((c) => fluent.includes(c)).map((c) => `${el.tagName}[${el.getAttribute('aria-label') ?? ''}] ${c}`)
}), FLUENT_GREYS)

/** Every presenter button: box, colours, border and padding. A 0 px border paints nothing, so its colour is not compared. */
const controls = (page: Page) => page.locator('[data-officeview-presenter-view] button').evaluateAll((els) => els.map((el) => {
  const s = getComputedStyle(el)
  const b = el.getBoundingClientRect()
  return { name: el.getAttribute('aria-label') ?? el.textContent, box: [b.x, b.y, b.width, b.height].map((v) => Math.round(v * 2) / 2), color: s.color, background: s.backgroundColor, border: [s.borderTopWidth, s.borderTopStyle, s.borderTopWidth === '0px' ? 'none' : s.borderTopColor], padding: s.padding }
}))

for (const scheme of ['light', 'dark'] as const) {
  test.describe(`${scheme} OS`, () => {
    test.use({ colorScheme: scheme })
    // Console errors from the page and the popup join the page errors the file's afterEach requires to be empty;
    // warnings are logged for the evidence report.
    const warnings: string[] = []
    test.beforeEach(({ page, context }) => {
      warnings.length = 0
      const watch = (p: Page) => p.on('console', (m) => {
        if (m.type() === 'error') errors.push(`${m.text()} (${p.url()})`)
        if (m.type() === 'warning') warnings.push(m.text())
      })
      watch(page)
      context.on('page', watch)
    })
    test.afterEach(() => {
      console.log(`[s4-console] ${test.info().title}: ${errors.length} errors, ${warnings.length} warnings${warnings.length ? ` (${warnings.join(' | ')})` : ''}`)
    })

    // A full-screen window cannot be resized, so each width is its own show.
    for (const vp of [{ width: 1280, height: 800 }, { width: 390, height: 844 }]) test(`${scheme} OS, ${vp.width}: the single-screen swap host is dark, keeps no Fluent grey, and a hostile host sheet changes no control`, async ({ page }) => {
      await page.setViewportSize(vp)
      await page.emulateMedia({ colorScheme: scheme })
      await page.goto(`${PAGE}?deck=nav`)
      await page.waitForFunction(() => window.__slideshowStart?.ready === true)
      await page.click('#present-a')
      await expect.poll(() => log(page)).toContain('a:started')
      await page.keyboard.press('Alt+F5')
      const view = page.locator('[data-viewer="a"] [data-officeview-show] [data-officeview-presenter-view]')
      await expect(view).toHaveAttribute('data-host', 'swap')
      expect(await page.evaluate(() => matchMedia('(prefers-color-scheme: light)').matches)).toBe(scheme === 'light')
      await expect(view).toHaveCSS('background-color', 'rgb(34, 40, 47)')
      await expect(view).toHaveCSS('color', 'rgb(242, 242, 242)')
      await expect(view.locator('[data-officeview-presenter-current] canvas')).toHaveCount(1)
      expect(await fluentGreys(view)).toEqual([])
      await shot(page, `presenter-swap-${scheme}-${vp.width}`)
      // Restyle stage 5 (S5-P6): one column on a phone; the desktop two-track grid is unchanged.
      const panes = await view.locator('[data-officeview-presenter-panes]').evaluate((el) => {
        const r = (sel: string) => { const b = el.querySelector(sel)!.getBoundingClientRect(); return { w: b.width, h: b.height } }
        return {
          clientWidth: el.clientWidth, scrollWidth: el.scrollWidth, columns: getComputedStyle(el).gridTemplateColumns,
          current: r('[data-officeview-presenter-current] [data-officeview-presenter-pane]'), next: r('[data-officeview-presenter-next]'),
          notes: r('[data-officeview-presenter-notes-pane]'),
        }
      })
      if (vp.width === 390) {
        expect(Math.abs(panes.current.w - panes.clientWidth)).toBeLessThanOrEqual(1)
        expect(Math.abs(panes.current.h - (panes.current.w * 9) / 16)).toBeLessThanOrEqual(1)
        expect(panes.next.w).toBeLessThanOrEqual(panes.clientWidth / 2 + 1)
        expect(panes.notes.h).toBeGreaterThanOrEqual(96)
        expect(panes.scrollWidth).toBeLessThanOrEqual(panes.clientWidth)
      } else {
        const [a, b] = panes.columns.split(' ').map(parseFloat)
        expect(Math.abs(a! - 746)).toBeLessThanOrEqual(1)
        expect(Math.abs(b! - 498)).toBeLessThanOrEqual(1)
      }

      const clean = await controls(page)
      expect(clean.length).toBeGreaterThan(8)
      await page.evaluate((css) => {
        document.body.classList.add('app')
        const style = document.createElement('style')
        style.textContent = css
        document.head.append(style)
        const probe = document.createElement('button')
        probe.id = 'host-probe'
        probe.textContent = 'Host button'
        document.body.append(probe)
      }, HOSTILE_CSS)
      // The sheet is live: a host's own button takes it.
      expect(await page.locator('#host-probe').evaluate((el) => getComputedStyle(el).paddingTop)).toBe('20px')
      expect(await controls(page)).toEqual(clean)
      await page.keyboard.press('Escape')
      await expect.poll(() => log(page)).toContain('a:ended')
    })

    test(`${scheme} OS: the presenter popup is dark with no Fluent grey (screenshots)`, async ({ page }) => {
      await page.setViewportSize({ width: 1280, height: 800 })
      await page.emulateMedia({ colorScheme: scheme })
      await page.goto(`${PAGE}?presenter=1&deck=nav`)
      await page.waitForFunction(() => window.__slideshowStart?.ready === true)
      await expect(page.locator('[data-officeview-show]').first()).toBeAttached()
      const popupEvent = page.waitForEvent('popup')
      await page.click('#present-a')
      const popup = await popupEvent
      await popup.emulateMedia({ colorScheme: scheme })
      await expect.poll(() => log(page)).toContain('a:started')
      const view = popup.locator('[data-officeview-presenter-view]')
      await expect(view).toHaveCSS('background-color', 'rgb(34, 40, 47)')
      await expect(view.locator('[data-officeview-presenter-current] canvas')).toHaveCount(1)
      expect(await fluentGreys(view)).toEqual([])
      await popup.setViewportSize({ width: 1280, height: 800 })
      await shot(popup, `presenter-popup-${scheme}-1280`)
      await popup.setViewportSize({ width: 390, height: 844 })
      await expect(view).toBeVisible()
      await shot(popup, `presenter-popup-${scheme}-390`)
      await page.evaluate(() => window.__slideshowStart!.sessions.a!.exit())
      await expect.poll(() => popup.isClosed()).toBe(true)
    })
  })
}

// Restyle stage 5 (S5-P3, Review Focus 3): on a coarse pointer an outline button presses to the hover fill, but a
// pressed toggle keeps its accent under its dark text: Black screen, when on and held again, stays legible.
test.describe('coarse pointer', () => {
  test.use({ hasTouch: true, isMobile: true, viewport: { width: 1280, height: 800 } })

  test('the swap host: a held Previous takes the hover fill; a held Black screen that is on keeps the accent', async ({ page }) => {
    await page.goto(`${PAGE}?deck=nav`)
    await page.waitForFunction(() => window.__slideshowStart?.ready === true)
    expect(await page.evaluate(() => matchMedia('(pointer: coarse)').matches), 'coarse pointer').toBe(true)
    await page.click('#present-a')
    await expect.poll(() => log(page)).toContain('a:started')
    await page.keyboard.press('Alt+F5')
    const view = page.locator('[data-viewer="a"] [data-officeview-show] [data-officeview-presenter-view]')
    await expect(view).toHaveAttribute('data-host', 'swap')
    const hover = await view.evaluate((root) => {
      const probe = document.createElement('span')
      probe.style.color = 'var(--ov-color-hover)'
      root.append(probe)
      const value = getComputedStyle(probe).color
      probe.remove()
      return value
    })
    const hold = async (button: Locator) => {
      await button.scrollIntoViewIfNeeded()
      const box = (await button.boundingBox())!
      await page.mouse.move(box.x + box.width / 2, box.y + box.height / 2)
      await page.mouse.down()
    }
    const release = async () => { await page.mouse.move(1, 1); await page.mouse.up() }

    // Positive control: the press state is live in this context.
    const previous = view.locator('button[aria-label="Previous slide"]')
    await hold(previous)
    await expect(previous).toHaveCSS('background-color', hover)
    await release()

    const black = view.locator('button[aria-label="Black screen"]')
    await black.click()
    await expect(black).toHaveAttribute('aria-pressed', 'true')
    await hold(black)
    expect(await black.evaluate((el) => el.matches(':active'))).toBe(true)
    // Any colour transition the press started has run out before the colours are read.
    await expect.poll(() => black.evaluate((el) => el.getAnimations().length)).toBe(0)
    await expect(black).toHaveCSS('background-color', 'rgb(179, 42, 42)')
    await expect(black).toHaveCSS('color', 'rgb(255, 255, 255)')
    await release()
    await page.evaluate(() => window.__slideshowStart!.sessions.a!.exit())
    await expect.poll(() => log(page)).toContain('a:ended')
  })
})

/**
 * Restyle stage 5 evidence (Task 6, S25 and S26): the single-screen swap host at 390 (stacked) and 1280, and the
 * presenter popup at 1280 and 390, each with "See all slides" open and the notes text one step larger. The presenter is
 * forced dark, so each OS scheme is captured to show the view is the same in both. Skipped unless
 * `OV_S5_EVIDENCE=<dir>` is set; each capture is `s5-<surface>-<state>-<width>-<os scheme>.png` there.
 */
async function s5shot(page: Page, name: string): Promise<void> {
  await page.screenshot({ path: `${process.env.OV_S5_EVIDENCE}/s5-${name}.png` })
}
/** "See all slides" open, then closed; the notes text one step larger. */
async function gridAndNotes(page: Page, view: Locator, name: (state: string) => string): Promise<void> {
  await view.locator('button[aria-label="See all slides"]').click()
  await expect(view.locator('[data-officeview-presenter-grid] button[data-slide]').first()).toBeVisible()
  await s5shot(page, name('grid'))
  // The grid's own Close (Escape would end the show).
  await view.locator('[data-officeview-presenter-grid-close]').click()
  await expect(view.locator('[data-officeview-presenter-grid]')).toHaveCount(0)
  const larger = view.locator('button[aria-label="Larger notes text"]')
  await larger.scrollIntoViewIfNeeded()
  await larger.click()
  await s5shot(page, name('notes-larger'))
}

for (const scheme of ['light', 'dark'] as const) {
  test.describe(`stage 5 evidence, ${scheme} OS`, () => {
    test.skip(!process.env.OV_S5_EVIDENCE, 'evidence: set OV_S5_EVIDENCE=<dir>')
    test.use({ colorScheme: scheme })
    // Console errors from the page and the popup join the page errors the file's afterEach requires to be empty.
    const warnings: string[] = []
    test.beforeEach(({ page, context }) => {
      warnings.length = 0
      const watch = (p: Page) => p.on('console', (m) => {
        if (m.type() === 'error') errors.push(`${m.text()} (${p.url()})`)
        if (m.type() === 'warning') warnings.push(m.text())
      })
      watch(page)
      context.on('page', watch)
    })
    test.afterEach(() => {
      console.log(`[s5-console] ${test.info().title}: ${errors.length} errors, ${warnings.length} warnings${warnings.length ? ` (${warnings.join(' | ')})` : ''}`)
    })

    for (const vp of [{ width: 1280, height: 800 }, { width: 390, height: 844 }]) test(`S25 ${scheme} OS, ${vp.width}: the swap host, its grid and notes`, async ({ page }) => {
      await page.setViewportSize(vp)
      await page.emulateMedia({ colorScheme: scheme })
      await page.goto(`${PAGE}?deck=nav`)
      await page.waitForFunction(() => window.__slideshowStart?.ready === true)
      await page.click('#present-a')
      await expect.poll(() => log(page)).toContain('a:started')
      await page.keyboard.press('Alt+F5')
      const view = page.locator('[data-viewer="a"] [data-officeview-show] [data-officeview-presenter-view]')
      await expect(view).toHaveAttribute('data-host', 'swap')
      await expect(view.locator('[data-officeview-presenter-current] canvas')).toHaveCount(1)
      await s5shot(page, `s25-presenter-swap-${vp.width}-${scheme}`)
      await gridAndNotes(page, view, (state) => `s25-presenter-swap-${state}-${vp.width}-${scheme}`)
      await page.evaluate(() => window.__slideshowStart!.sessions.a!.exit())
      await expect.poll(() => log(page)).toContain('a:ended')
    })

    test(`S26 ${scheme} OS: the presenter popup at 1280 and 390, its grid and notes`, async ({ page }) => {
      await page.setViewportSize({ width: 1280, height: 800 })
      await page.emulateMedia({ colorScheme: scheme })
      await page.goto(`${PAGE}?presenter=1&deck=nav`)
      await page.waitForFunction(() => window.__slideshowStart?.ready === true)
      await expect(page.locator('[data-officeview-show]').first()).toBeAttached()
      const popupEvent = page.waitForEvent('popup')
      await page.click('#present-a')
      const popup = await popupEvent
      await popup.emulateMedia({ colorScheme: scheme })
      await expect.poll(() => log(page)).toContain('a:started')
      const view = popup.locator('[data-officeview-presenter-view]')
      await expect(view.locator('[data-officeview-presenter-current] canvas')).toHaveCount(1)
      for (const width of [1280, 390]) {
        await popup.setViewportSize({ width, height: width === 1280 ? 800 : 844 })
        await expect(view).toBeVisible()
        // The current slide has repainted after the resize: the pane canvas's centre pixel is no longer black.
        await expect.poll(() => view.locator('[data-officeview-presenter-current] canvas').evaluate((el) => {
          const c = el as HTMLCanvasElement
          const ctx = c.width > 0 ? c.getContext('2d') : null
          return ctx ? [...ctx.getImageData(c.width >> 1, c.height >> 1, 1, 1).data].slice(0, 3).join(',') : 'no context'
        }), { timeout: 10_000 }).not.toMatch(/^(0,0,0|no context)$/)
        await s5shot(popup, `s26-presenter-popup-${width}-${scheme}`)
        await gridAndNotes(popup, view, (state) => `s26-presenter-popup-${state}-${width}-${scheme}`)
      }
      await page.evaluate(() => window.__slideshowStart!.sessions.a!.exit())
      await expect.poll(() => popup.isClosed()).toBe(true)
    })
  })
}
