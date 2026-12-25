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
    // The small kit button's one font-size class (fix round 1).
    expect(await b.evaluate((el) => getComputedStyle(el).fontSize)).toBe('12px')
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
  for (const name of ['Cancel', 'Print']) expect(await d.getByRole('button', { name, exact: true }).evaluate((el) => getComputedStyle(el).fontSize), name).toBe('13px')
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
  expect(await style(page, '[role="dialog"][aria-label="Print pages"]', 'background-color')).toBe('rgb(34, 40, 47)')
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
        await expect(page.locator('[data-ov-theme-root]').first()).toHaveCSS('color', theme === 'light' ? 'rgb(51, 51, 51)' : 'rgb(242, 242, 242)')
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

/**
 * Restyle stage 5 (S5-P7, S5-R3, S5-R4): mid-print on a phone. The page's stream socket is routed through
 * `routeWebSocket`: every frame is forwarded, except that once the client sends its print request the server's frames
 * are held (in order) until the test releases them, so the progress chip stays up to be measured. A second print is
 * answered by the route with a `print-too-large` refusal instead of reaching the server. One session per width.
 */
for (const vp of [{ width: 390, height: 844 }, { width: 320, height: 640 }]) {
  test.describe(`mid-print ${vp.width}`, () => {
    test.use({ viewport: vp, hasTouch: true, isMobile: true })

    test(`${vp.width}: Find sits under the wrapped Print/Present row, clear of Cancel and of the print notice`, async ({ page }) => {
      await page.addInitScript(() => {
        // The print surface's frame prints into a stub; the window itself never prints.
        const rec = { frames: 0 }
        ;(window as unknown as { __ovPrints: typeof rec }).__ovPrints = rec
        new MutationObserver((records) => {
          for (const r of records) for (const n of r.addedNodes) {
            if (n instanceof HTMLIFrameElement && n.hasAttribute('data-officeview-print-frame') && n.contentWindow) n.contentWindow.print = () => { rec.frames++ }
          }
        }).observe(document, { childList: true, subtree: true })
      })
      const route = { hold: false, held: [] as Array<string | Buffer>, refuse: false, client: undefined as undefined | { send(m: string | Buffer): void } }
      await page.routeWebSocket(new RegExp(`:${P}/`), (ws) => {
        const server = ws.connectToServer()
        route.client = ws
        ws.onMessage((m) => {
          const msg = typeof m === 'string' ? (JSON.parse(m) as { type?: string; reqId?: number }) : undefined
          if (msg?.type === 'print' && route.refuse) { ws.send(JSON.stringify({ reqId: msg.reqId, type: 'refused', code: 'print-too-large' })); return }
          if (msg?.type === 'print') route.hold = true
          server.send(m)
        })
        server.onMessage((m) => { if (route.hold) route.held.push(m); else ws.send(m) })
      })
      const release = () => { route.hold = false; for (const m of route.held.splice(0)) route.client!.send(m) }

      await open(page)
      await page.locator('[role="document"]').focus()
      await page.keyboard.press('Control+f')
      const find = page.getByTestId('officeview-search')
      await expect(find).toBeVisible()
      const bar = printButton(page).locator('xpath=..')
      const printRange = async () => {
        await printButton(page).click()
        await expect(dialog(page)).toBeVisible()
        await dialog(page).getByRole('button', { name: 'Print', exact: true }).click()
      }

      await printRange()
      const live = page.locator('[aria-live]', { hasText: 'Preparing pages' })
      await expect(live).toHaveText(/^Preparing pages \d+ of \d+…$/)
      expect(route.hold).toBe(true)
      await expect(find).toBeVisible()
      const chip = live.locator('xpath=..')
      const cancel = chip.getByRole('button', { name: 'Cancel' })
      await page.screenshot({ path: test.info().outputPath(`mid-print-${vp.width}.png`) })
      const findBox = await box(find), barBox = await box(bar)
      expect(overlap(findBox, await box(chip))).toBe(false)
      const gap = findBox.y - (barBox.y + barBox.height)
      expect(gap).toBeGreaterThanOrEqual(0)
      expect(gap).toBeLessThanOrEqual(8.5)
      const c = await box(cancel)
      expect(await page.evaluate(([x, y]) => document.elementFromPoint(x!, y!)?.textContent, [c.x + c.width / 2, c.y + c.height / 2])).toBe('Cancel')
      expect(await cancel.evaluate((el, [x, y]) => el.contains(document.elementFromPoint(x!, y!)), [c.x + c.width / 2, c.y + c.height / 2])).toBe(true)
      expect(await chip.evaluate((el) => el.scrollWidth <= el.clientWidth)).toBe(true)

      // Released, the job completes: the chip goes and the print frame prints.
      release()
      await expect(live).toHaveCount(0)
      await expect.poll(() => page.evaluate(() => (window as unknown as { __ovPrints: { frames: number } }).__ovPrints.frames)).toBe(1)

      // A refused print: the notice joins the bar, and Find stays clear of it.
      route.refuse = true
      await printRange()
      const notice = page.locator('[data-ov-print-notice]')
      await expect(notice).toBeVisible()
      await expect(find).toBeVisible()
      await page.screenshot({ path: test.info().outputPath(`print-notice-${vp.width}.png`) })
      await expect.poll(async () => overlap(await box(find), await box(notice))).toBe(false)
      const after = await box(bar)
      expect((await box(find)).y).toBeGreaterThanOrEqual(after.y + after.height - 0.5)

      // Ruling S5-C5: with the present notice up (the show chunk fails to load), a held print's chip and Find both sit
      // below it, so nothing covers the notice, and Find stays clear of the chip.
      route.refuse = false
      await noticeStaysClear(page, { find, chip, release })
    })
  })
}

/** Raises the present notice, starts a print the route holds, and checks that chip, Find and notice do not overlap. */
async function noticeStaysClear(page: Page, o: { find: Locator; chip: Locator; release: () => void }): Promise<void> {
  await page.route((url) => url.pathname === '/src/stream/remote/show.ts', (r) => r.abort())
  await presentButton(page).click()
  const notice = page.locator('[data-ov-present-notice]')
  await expect(notice).toHaveText('Slideshow could not load. Reload to retry.')
  await printButton(page).click()
  await expect(dialog(page)).toBeVisible()
  await dialog(page).getByRole('button', { name: 'Print', exact: true }).click()
  await expect(page.locator('[aria-live]', { hasText: 'Preparing pages' })).toHaveText(/^Preparing pages \d+ of \d+…$/)
  await expect(o.find).toBeVisible()
  // Find follows the bar through its ResizeObserver, so its box is read once that has run (as the refusal check above).
  const boxes = async () => { const [n, c, f] = [await box(notice), await box(o.chip), await box(o.find)]; return { chipNotice: overlap(c, n), findNotice: overlap(f, n), findChip: overlap(f, c), n, c, f } }
  await expect.poll(async () => { const b = await boxes(); return [b.chipNotice, b.findNotice, b.findChip] }).toEqual([false, false, false])
  o.release()
}

// Ruling S5-C5 at 1280 (one row): the held print's chip and Find stay clear of the present notice there too.
test.describe('present notice 1280', () => {
  test.use({ viewport: { width: 1280, height: 800 } })
  test('1280: a held print\'s chip and Find stay clear of the present notice', async ({ page }) => {
    const route = { hold: false, held: [] as Array<string | Buffer>, client: undefined as undefined | { send(m: string | Buffer): void } }
    await page.routeWebSocket(new RegExp(`:${P}/`), (ws) => {
      const server = ws.connectToServer()
      route.client = ws
      ws.onMessage((m) => {
        const msg = typeof m === 'string' ? (JSON.parse(m) as { type?: string }) : undefined
        if (msg?.type === 'print') route.hold = true
        server.send(m)
      })
      server.onMessage((m) => { if (route.hold) route.held.push(m); else ws.send(m) })
    })
    await page.addInitScript(() => {
      new MutationObserver((records) => {
        for (const r of records) for (const n of r.addedNodes) {
          if (n instanceof HTMLIFrameElement && n.hasAttribute('data-officeview-print-frame') && n.contentWindow) n.contentWindow.print = () => {}
        }
      }).observe(document, { childList: true, subtree: true })
    })
    await open(page)
    await page.locator('[role="document"]').focus()
    await page.keyboard.press('Control+f')
    const find = page.getByTestId('officeview-search')
    await expect(find).toBeVisible()
    const chip = page.locator('[aria-live]', { hasText: 'Preparing pages' }).locator('xpath=..')
    await noticeStaysClear(page, { find, chip, release: () => { route.hold = false; for (const m of route.held.splice(0)) route.client!.send(m) } })
  })
})

// Ruling S5-C6: on a phone the streamed sheet's grid reaches the pane's bottom edge: no blank band under the last row.
test.describe('streamed sheet 390', () => {
  test.use({ viewport: { width: 390, height: 844 }, hasTouch: true, isMobile: true })
  test('390: the streamed grid fills its pane down to the tabs', async ({ page }) => {
    await page.goto(`/src/debug/stream-viewer.html?port=${P}&doc=grid500x100&sheets=tiles`)
    await expect(page.getByRole('grid')).toBeVisible()
    const grid = await box(page.getByRole('grid')), pane = await box(page.getByTestId('officeview-sheet-pane'))
    expect(Math.abs(grid.y + grid.height - (pane.y + pane.height)), `grid ${JSON.stringify(grid)} pane ${JSON.stringify(pane)}`).toBeLessThanOrEqual(1)
  })
})

/**
 * Restyle stage 5 evidence (Task 6, S23 and S24): the streamed document's Print/Present overlay and notice, Find, the
 * range dialog, the mid-print chip with Find open (held by the same `routeWebSocket` hold as above), the present
 * notice (the remote show chunk fails to load) and the session-ended alert (the control port revokes the session);
 * then the streamed sheet. Light and dark in one session per width and document. Skipped unless
 * `OV_S5_EVIDENCE=<dir>` is set; each capture is `s5-<surface>-<state>-<width>-<theme>.png` there, and the console
 * totals go to `stream-console.jsonl`.
 */
const S5 = process.env.OV_S5_EVIDENCE
const SHOW_CHUNK = '/src/stream/remote/show.ts'
for (const vp of [{ width: 1280, height: 800, touch: false }, { width: 390, height: 844, touch: true }]) {
  test.describe(`stage 5 evidence ${vp.width}`, () => {
    test.skip(!S5, 'evidence: set OV_S5_EVIDENCE=<dir>')
    test.use({ viewport: { width: vp.width, height: vp.height }, hasTouch: vp.touch, isMobile: vp.touch })

    const watch = (page: Page, allow: (text: string, url: string) => boolean) => {
      const seen = { errors: [] as string[], allowed: [] as string[], warnings: [] as string[] }
      page.on('pageerror', (e) => seen.errors.push(`pageerror: ${e.message}`))
      page.on('console', (m) => {
        if (m.type() === 'error') (allow(m.text(), m.location().url) ? seen.allowed : seen.errors).push(`${m.text()} (${m.location().url})`)
        if (m.type() === 'warning') seen.warnings.push(m.text())
      })
      return seen
    }
    const log = async (name: string, seen: { errors: string[]; allowed: string[]; warnings: string[] }) => {
      const { appendFileSync } = await import('node:fs')
      appendFileSync(`${S5}/stream-console.jsonl`, `${JSON.stringify({ test: name, width: vp.width, ...seen })}\n`)
    }

    test(`${vp.width}: S23 the streamed document, light and dark`, async ({ page }) => {
      test.setTimeout(240_000)
      const seen = watch(page, (text, url) => {
        try { return text === 'Failed to load resource: net::ERR_FAILED' && new URL(url).pathname === SHOW_CHUNK } catch { return false }
      })
      const shot = (state: string, theme: string) => page.screenshot({ path: `${S5}/s5-s23-${state}-${vp.width}-${theme}.png` })
      await page.addInitScript(() => {
        new MutationObserver((records) => {
          for (const r of records) for (const n of r.addedNodes) {
            if (n instanceof HTMLIFrameElement && n.hasAttribute('data-officeview-print-frame') && n.contentWindow) n.contentWindow.print = () => {}
          }
        }).observe(document, { childList: true, subtree: true })
      })
      const route = { hold: false, held: [] as Array<string | Buffer>, client: undefined as undefined | { send(m: string | Buffer): void } }
      await page.routeWebSocket(new RegExp(`:${P}/`), (ws) => {
        const server = ws.connectToServer()
        route.client = ws
        ws.onMessage((m) => {
          const msg = typeof m === 'string' ? (JSON.parse(m) as { type?: string }) : undefined
          if (msg?.type === 'print') route.hold = true
          server.send(m)
        })
        server.onMessage((m) => { if (route.hold) route.held.push(m); else ws.send(m) })
      })
      const release = () => { route.hold = false; for (const m of route.held.splice(0)) route.client!.send(m) }
      await page.route((url) => url.pathname === SHOW_CHUNK, (r) => r.abort())

      await page.emulateMedia({ colorScheme: 'light', reducedMotion: 'reduce' })
      await page.goto(`/src/debug/stream-viewer.html?port=${P}&doc=lo-tdf104788.pptx&print=cap2&copy=off`)
      await expect(page.locator('[data-unit-wrap]')).toHaveCount(6)
      const find = page.getByTestId('officeview-search')
      /** Mid-print with Find open (Task 4's hold), captured, then released, and Find closed. */
      const midPrint = async (state: string, theme: string) => {
        await printButton(page).click()
        await expect(dialog(page)).toBeVisible()
        await dialog(page).getByRole('button', { name: 'Print', exact: true }).click()
        const live = page.locator('[aria-live]', { hasText: 'Preparing pages' })
        await expect(live).toHaveText(/^Preparing pages \d+ of \d+…$/)
        await expect(find).toBeVisible()
        await shot(state, theme)
        release()
        await expect(live).toHaveCount(0)
        await page.getByLabel('Search document').focus()
        await page.keyboard.press('Escape')
        await page.keyboard.press('Escape')
        await expect(find).toHaveCount(0)
      }
      // The clean states first in both themes, so the dark captures carry no notice from the light pass.
      for (const theme of ['light', 'dark'] as const) {
        await page.emulateMedia({ colorScheme: theme, reducedMotion: 'reduce' })
        await expect(page.locator('[data-ov-theme-root]').first()).toHaveCSS('color', theme === 'light' ? 'rgb(51, 51, 51)' : 'rgb(242, 242, 242)')
        await expect(printButton(page)).toBeVisible()
        await shot('overlay-notice', theme)
        await printButton(page).click()
        await expect(dialog(page)).toBeVisible()
        await shot('print-range-dialog', theme)
        await page.keyboard.press('Escape')
        await expect(dialog(page)).toHaveCount(0)
        await page.locator('[role="document"]').focus()
        await page.keyboard.press('Control+f')
        await expect(page.getByLabel('Search document')).toBeFocused()
        await page.getByLabel('Search document').fill('Slide')
        await shot('find', theme)
        await midPrint('mid-print-find', theme)
      }
      // Then the present notice (the remote show chunk fails to load), and mid-print with Find open under it.
      const notice = page.locator('[data-ov-present-notice]')
      for (const theme of ['light', 'dark'] as const) {
        await page.emulateMedia({ colorScheme: theme, reducedMotion: 'reduce' })
        await expect(page.locator('[data-ov-theme-root]').first()).toHaveCSS('color', theme === 'light' ? 'rgb(51, 51, 51)' : 'rgb(242, 242, 242)')
        await presentButton(page).click()
        await expect(notice).toHaveText('Slideshow could not load. Reload to retry.')
        await shot('present-notice', theme)
        await page.locator('[role="document"]').focus()
        await page.keyboard.press('Control+f')
        await expect(page.getByLabel('Search document')).toBeFocused()
        await page.getByLabel('Search document').fill('Slide')
        await midPrint('mid-print-find-present-notice', theme)
      }
      // The session-ended alert, last: the control port revokes every live session.
      const sids = (await (await page.request.get(`http://127.0.0.1:${P + 1}/sessions`)).json() as Array<{ sid: string; status: string }>).filter((x) => x.status === 'stream')
      for (const { sid } of sids) await page.request.post(`http://127.0.0.1:${P + 1}/revoke?sid=${sid}`)
      const ended = page.getByRole('alert').filter({ hasText: 'This viewing session has ended.' })
      await expect(ended).toBeVisible({ timeout: 30_000 })
      for (const theme of ['light', 'dark'] as const) {
        await page.emulateMedia({ colorScheme: theme, reducedMotion: 'reduce' })
        await expect(page.locator('[data-ov-theme-root]').first()).toHaveCSS('color', theme === 'light' ? 'rgb(51, 51, 51)' : 'rgb(242, 242, 242)')
        await shot('session-ended', theme)
      }
      await log('S23', seen)
      expect(seen.errors).toEqual([])
    })

    test(`${vp.width}: S24 the streamed sheet, light and dark`, async ({ page }) => {
      const seen = watch(page, () => false)
      await page.goto(`/src/debug/stream-viewer.html?port=${P}&doc=grid500x100&sheets=tiles`)
      await expect(page.getByRole('grid')).toBeVisible()
      await expect(page.locator('[data-officeview-ui=viewer-status]')).toBeVisible()
      const stats = () => page.evaluate(() => (window as unknown as { __ovSheetStats?: { frames: number; pendingTiles: number; tileHits: number } }).__ovSheetStats ?? null)
      for (const theme of ['light', 'dark'] as const) {
        const before = (await stats())?.frames ?? 0
        await page.emulateMedia({ colorScheme: theme, reducedMotion: 'reduce' })
        await expect(page.locator('[data-ov-theme-root]').first()).toHaveCSS('color', theme === 'light' ? 'rgb(51, 51, 51)' : 'rgb(242, 242, 242)')
        // Settled: a frame after the theme change shows server tiles and nothing is pending (stream-sheet.spec.ts's wait).
        await expect.poll(async () => { const s = await stats(); return s ? s.frames > before && s.pendingTiles === 0 && s.tileHits > 0 : false }, { timeout: 30_000 }).toBe(true)
        await page.screenshot({ path: `${S5}/s5-s24-streamed-sheet-${vp.width}-${theme}.png` })
        const more = page.getByRole('button', { name: 'More sheet actions' })
        if (await more.count()) {
          await more.click()
          await expect(page.getByRole('menu').first()).toBeVisible()
          await page.screenshot({ path: `${S5}/s5-s24-streamed-sheet-more-${vp.width}-${theme}.png` })
          await page.keyboard.press('Escape')
        }
      }
      await log('S24', seen)
      expect(seen.errors).toEqual([])
    })
  })
}
