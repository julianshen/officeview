/**
 * Viewer restyle Stage 4, Task 4: the streamed view's Print and Present buttons and its print-range dialog on the
 * kit, in a real browser against server/test/app.ts (`print=cap2` caps a job at 2 pages, so Print opens the
 * dialog; lo-tdf104788.pptx has 6 units). jsdom twin: tests/stream/remote-print-ui.test.tsx.
 */
import { expect, test, type Locator, type Page } from '@playwright/test'

const P = Number(process.env.OV_STREAM_PORT ?? 4181)
const open = async (page: Page) => {
  await page.goto(`/src/debug/stream-viewer.html?port=${P}&doc=lo-tdf104788.pptx&print=cap2`)
  await expect(page.locator('[data-unit-wrap]')).toHaveCount(6)
}
const printButton = (page: Page) => page.locator('[data-ov-print-button]')
const presentButton = (page: Page) => page.locator('[data-ov-present-button]')
const dialog = (page: Page) => page.getByRole('dialog', { name: 'Print pages' })
const box = async (l: Locator) => (await l.boundingBox())!
/** Two boxes share some area (touching edges do not count). */
const overlap = (a: Box, b: Box) => a.x < b.x + b.width && b.x < a.x + a.width && a.y < b.y + b.height && b.y < a.y + a.height
type Box = { x: number; y: number; width: number; height: number }
const style = (page: Page, sel: string, prop: string) => page.locator(sel).first().evaluate((el, p) => getComputedStyle(el).getPropertyValue(p), prop)
/** A token's computed colour, resolved through a probe inside the theme root. */
const tokenColour = (page: Page, token: string) => page.evaluate((name) => {
  const probe = document.createElement('div')
  probe.style.background = `var(${name})`
  document.querySelector('[data-ov-theme-root]')!.appendChild(probe)
  const value = getComputedStyle(probe).backgroundColor
  probe.remove()
  return value
}, token)

// One test, one session: the test server admits 30 new sessions a minute per IP (server/src/rate.ts IpRates), and the
// stream project already opens close to that many in a minute.
test.use({ viewport: { width: 390, height: 844 }, hasTouch: true })

test('a 390 px phone: kit Print and Present; the range dialog fits over the scrim, keeps focus, and turns dark; host rules change nothing', async ({ page }) => {
  await open(page)
  // Print and Present: kit outline buttons, at least 30 px high with a 1 px border.
  for (const b of [printButton(page), presentButton(page)]) {
    await expect(b).toBeVisible()
    expect((await b.boundingBox())!.height).toBeGreaterThanOrEqual(30)
    expect(await b.evaluate((el) => [getComputedStyle(el).borderTopWidth, getComputedStyle(el).borderTopStyle])).toEqual(['1px', 'solid'])
  }

  await printButton(page).click()
  const d = dialog(page)
  await expect(d).toBeVisible()
  await page.screenshot({ path: test.info().outputPath('dialog-390.png') })
  const box = (await d.boundingBox())!
  expect(box.x).toBeGreaterThanOrEqual(0)
  expect(box.y).toBeGreaterThanOrEqual(0)
  expect(box.x + box.width).toBeLessThanOrEqual(390)
  expect(box.y + box.height).toBeLessThanOrEqual(844)
  for (const name of ['Cancel', 'Print']) await expect(d.getByRole('button', { name, exact: true })).toBeInViewport({ ratio: 1 })
  const backdrop = d.locator('xpath=..')
  expect(await backdrop.evaluate((el) => getComputedStyle(el).backgroundColor)).toBe(await tokenColour(page, '--ov-color-scrim'))
  expect(await backdrop.evaluate((el) => { const r = el.getBoundingClientRect(); return [r.x, r.y, r.width, r.height] })).toEqual([0, 0, 390, 844])
  // Tab and Shift+Tab cycle From, To, Cancel, Print inside the dialog.
  await expect(d.getByLabel('From')).toBeFocused()
  const inside = () => page.evaluate(() => !!document.activeElement?.closest('[role="dialog"]'))
  for (let i = 0; i < 6; i++) { await page.keyboard.press('Tab'); expect(await inside()).toBe(true) }
  for (let i = 0; i < 6; i++) { await page.keyboard.press('Shift+Tab'); expect(await inside()).toBe(true) }
  // A press on the scrim neither closes the dialog nor takes focus out of it.
  await page.mouse.click(5, 840)
  await expect(d).toBeVisible()
  expect(await inside()).toBe(true)
  // So does a press on the panel's own text (the title).
  await d.getByRole('heading', { name: 'Print pages' }).click()
  expect(await inside()).toBe(true)
  await page.keyboard.press('Escape')
  await expect(d).toHaveCount(0)
  await expect(printButton(page)).toBeFocused()

  // Dark (the harness root follows the OS under the default `system` theme): the panel is the dark surface.
  expect(await page.locator('[data-ov-theme-root]').first().getAttribute('data-ov-theme')).toBe('system')
  // Reduced motion: the kit's colour transitions are off, so computed colours are final at once.
  await page.emulateMedia({ colorScheme: 'dark', reducedMotion: 'reduce' })
  await printButton(page).click()
  await expect(d).toBeVisible()
  expect(await style(page, '[role="dialog"][aria-label="Print pages"]', 'background-color')).toBe('rgb(24, 24, 27)')
  await page.screenshot({ path: test.info().outputPath('dialog-dark.png') })
  await page.keyboard.press('Escape')

  // A hostile host sheet (Review Focus 4: `.app button`, class specificity) changes neither button's box nor colours.
  const look = () => Promise.all([printButton(page), presentButton(page)].map((b) => b.evaluate((el) => {
    const s = getComputedStyle(el)
    return [s.padding, s.backgroundColor, s.color, s.borderTopWidth, s.borderTopColor, el.getBoundingClientRect().height]
  })))
  const before = await look()
  await page.evaluate(() => document.body.classList.add('app'))
  await page.addStyleTag({ content: '.app button { padding: 20px; background: red; color: red; border: 3px solid red }' })
  expect(await look()).toEqual(before)
})

/**
 * Stage 4 evidence (Task 6): the floating Print and Present bar, the range dialog, the floating Find and the
 * text-unavailable notice (`copy=off`), light and dark in one session per width. `OV_S4_EVIDENCE=<dir>` writes the
 * screenshots there; otherwise they go to the test's output folder.
 */
for (const vp of [{ width: 1280, height: 800, touch: false }, { width: 390, height: 844, touch: true }]) {
  test.describe(`screens ${vp.width}`, () => {
    test.use({ viewport: { width: vp.width, height: vp.height }, hasTouch: vp.touch, isMobile: vp.touch })

    test(`${vp.width}: Print and Present, the range dialog, Find and a notice, light and dark`, async ({ page }) => {
      const errors: string[] = []
      const warnings: string[] = []
      page.on('pageerror', (e) => errors.push(`pageerror: ${e.message}`))
      page.on('console', (m) => { if (m.type() === 'error') errors.push(m.text()); if (m.type() === 'warning') warnings.push(m.text()) })
      const shot = (name: string) => {
        const dir = process.env.OV_S4_EVIDENCE
        return page.screenshot({ path: dir ? `${dir}/s4-${name}.png` : test.info().outputPath(`s4-${name}.png`) })
      }
      await page.emulateMedia({ colorScheme: 'light', reducedMotion: 'reduce' })
      await page.goto(`/src/debug/stream-viewer.html?port=${P}&doc=lo-tdf104788.pptx&print=cap2&copy=off`)
      await expect(page.locator('[data-unit-wrap]')).toHaveCount(6)
      const notice = page.getByText("Text selection and search aren't available in this view.")
      await expect(notice).toHaveCount(1)
      await expect(page.locator('[role="status"][data-officeview-notice]')).toHaveText("Text selection and search aren't available in this view.")
      const unit0 = page.locator('[data-unit-wrap="0"]')
      const unitY = (await box(unit0)).y
      for (const theme of ['light', 'dark'] as const) {
        await page.emulateMedia({ colorScheme: theme, reducedMotion: 'reduce' })
        await expect(page.locator('[data-ov-theme-root]').first()).toHaveCSS('color', theme === 'light' ? 'rgb(9, 9, 11)' : 'rgb(250, 250, 250)')
        await expect(printButton(page)).toBeVisible()
        await expect(presentButton(page)).toBeVisible()
        await expect(notice).toBeVisible()
        await shot(`stream-bar-notice-${theme}-${vp.width}`)
        // The notice is a real box holding its text, and neither floating control covers it.
        const noticeBox = await box(notice)
        expect(noticeBox.width * noticeBox.height).toBeGreaterThan(0)
        for (const b of [printButton(page), presentButton(page)]) expect(overlap(await box(b), noticeBox), `${theme} ${vp.width}`).toBe(false)

        await printButton(page).click()
        await expect(dialog(page)).toBeVisible()
        await shot(`stream-print-dialog-${theme}-${vp.width}`)
        await page.keyboard.press('Escape')
        await expect(dialog(page)).toHaveCount(0)

        await page.locator('[role="document"]').focus()
        await page.keyboard.press('Control+f')
        const input = page.getByLabel('Search document')
        await expect(input).toBeFocused()
        await input.fill('Slide')
        await shot(`stream-find-${theme}-${vp.width}`)
        // The open Find panel covers neither the notice nor, on a phone, the Print and Present buttons, and opening it
        // does not move the pages.
        const find = await box(page.getByTestId('officeview-search'))
        expect(overlap(find, await box(notice)), `${theme} ${vp.width}`).toBe(false)
        for (const b of [printButton(page), presentButton(page)]) expect(overlap(find, await box(b)), `${theme} ${vp.width}`).toBe(false)
        expect((await box(unit0)).y).toBe(unitY)
        await page.keyboard.press('Escape')
        await page.keyboard.press('Escape')
        await expect(page.getByTestId('officeview-search')).toHaveCount(0)
        expect((await box(unit0)).y).toBe(unitY)
      }
      console.log(`[s4-console] stream ${vp.width}: ${errors.length} errors, ${warnings.length} warnings${warnings.length ? ` (${warnings.join(' | ')})` : ''}`)
      expect(errors).toEqual([])
    })
  })
}

// Restyle stage 5: a tiles-mode stream sheet keeps its status line under the worksheet tabs (or under the pane).
test('a streamed sheet shows its status line below the tabs', async ({ page }) => {
  await page.goto(`/src/debug/stream-viewer.html?port=${P}&doc=grid500x100&sheets=tiles`)
  await expect(page.getByRole('grid')).toBeVisible()
  const status = page.locator('[data-officeview-ui=viewer-status]')
  await expect(status).toBeVisible()
  const statusBox = await box(status)
  const tabs = page.locator('[data-officeview-ui=sheet-tabs]')
  if (await tabs.count()) expect(statusBox.y).toBeGreaterThanOrEqual((await box(tabs)).y + (await box(tabs)).height - 0.5)
  else {
    const pane = await box(page.getByTestId('officeview-sheet-pane'))
    expect(statusBox.y).toBeGreaterThanOrEqual(pane.y + pane.height - 0.5)
  }
})
