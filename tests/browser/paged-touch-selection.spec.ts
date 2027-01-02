/**
 * Text selection by touch in the paged viewer (Word, PowerPoint): press and hold, drag, handles, the loupe and the
 * Copy button, at phone and tablet sizes with touch emulation.
 *
 * Page: src/debug/viewer-e2e.html (the shipped <OfficeFile>). Chromium gets real touch input (tests/browser/touch.ts),
 * so "the page does not scroll under a selecting finger" and "a swipe still scrolls" are the engine's own answers.
 * Playwright's WebKit build runs the same steps with dispatched pointer events and skips the two scrolling checks;
 * it is not Safari, and nothing here is device evidence.
 */
import { expect, test, type Page } from '@playwright/test'
import { buildDocx, buildPptx } from '../../src/testdata/ooxml-builders'
import { finger } from './touch'

const LINE = (i: number) => `Line ${i + 1} of the touch selection test document, with enough words to wrap on a page.`
const fixtures = new Map<string, Promise<Uint8Array>>()
function fixture(name: string): Promise<Uint8Array> {
  if (!fixtures.has(name)) {
    fixtures.set(name, name === 'Touch.docx' ? buildDocx(Array.from({ length: 140 }, (_, i) => ({ runs: [{ text: LINE(i) }] })))
      : name === 'Touch.pptx' ? buildPptx([{ off: ['914400', '914400'], ext: ['7315200', '1828800'], paragraphs: [{ runs: [{ text: 'Slide text for the touch selection test' }] }] }])
        : Promise.reject(new Error(`no fixture ${name}`)))
  }
  return fixtures.get(name)!
}

async function open(page: Page, name: string): Promise<void> {
  await page.route((url) => url.pathname.startsWith('/__fixtures/'), async (route) => {
    const requested = decodeURIComponent(new URL(route.request().url()).pathname.slice('/__fixtures/'.length))
    await route.fulfill({ body: Buffer.from(await fixture(requested)), contentType: 'application/octet-stream' })
  })
  await page.goto(`/src/debug/viewer-e2e.html?${new URLSearchParams({ src: `/__fixtures/${name}`, name: '1' })}`)
  await page.locator('[data-officeview-root] canvas').first().waitFor({ timeout: 60_000 })
  await page.getByRole('toolbar', { name: 'Document toolbar' }).waitFor()
}

type Box = { left: number; top: number; right: number; bottom: number; width: number; height: number }
const region = (page: Page) => page.locator('[data-officeview-root]')
const handles = (page: Page) => page.locator('[data-officeview-ui="selection-handle"]')
const handle = (page: Page, side: 'start' | 'end') => page.locator(`[data-officeview-ui="selection-handle"][data-side="${side}"]`)
const loupe = (page: Page) => page.locator('[data-officeview-ui="selection-loupe"]')
const copyButton = (page: Page) => page.locator('[data-officeview-ui="selection-copy"]')
const scrollTop = (page: Page) => region(page).evaluate((el) => el.scrollTop)
const clipboard = (page: Page) => page.evaluate(() => (window as unknown as { __viewerE2E: { clipboard: string[] } }).__viewerE2E.clipboard.at(-1))
const frames = (page: Page) => page.evaluate(() => new Promise<void>((r) => requestAnimationFrame(() => requestAnimationFrame(() => r()))))

/** The first row of text on the first page: a point on its ink about a third of the way along, and the row's box. */
async function firstText(page: Page): Promise<{ x: number; y: number; line: Box }> {
  const found = await page.evaluate(() => {
    const canvas = document.querySelector('[data-officeview-root] canvas') as HTMLCanvasElement
    const r = canvas.getBoundingClientRect(), ctx = canvas.getContext('2d')!
    const { data, width, height } = ctx.getImageData(0, 0, canvas.width, canvas.height)
    const dark = (x: number, y: number) => { const i = (y * width + x) * 4; return data[i + 3] > 200 && data[i] + data[i + 1] + data[i + 2] < 300 }
    // A row of text has some ink, but not a line's worth: a shape's outline is either a full row of it or two dots.
    const count = (y: number) => { let n = 0; for (let x = 0; x < width; x++) if (dark(x, y)) n++; return n }
    const inked = (y: number) => { const n = count(y); return n > 6 && n < width / 2 }
    let top = 0
    while (top < height && !inked(top)) top++
    let bottom = top
    while (bottom < height && inked(bottom)) bottom++
    if (top >= height) return null
    const mid = Math.floor((top + bottom) / 2)
    // Columns inked just above the row belong to an outline, not to the text.
    const outline = (x: number) => top >= 2 && dark(x, top - 2)
    let left = width, right = 0
    for (let y = top; y < bottom; y++) for (let x = 0; x < width; x++) if (dark(x, y) && !outline(x)) { left = Math.min(left, x); right = Math.max(right, x) }
    // Ink nearest a third of the way along the row, so the point is on a word and not on a space.
    const want = Math.floor(left + (right - left) / 3)
    let x = want
    for (let d = 0; d < width; d++) { if (dark(want + d, mid)) { x = want + d; break } if (dark(want - d, mid)) { x = want - d; break } }
    const k = r.width / width
    return { x: r.left + x * k, y: r.top + mid * k, line: { left: r.left + left * k, right: r.left + right * k, top: r.top + top * k, bottom: r.top + bottom * k, width: (right - left) * k, height: (bottom - top) * k } }
  })
  if (!found) throw new Error('no text on the first page')
  return found
}

/** Whether the loupe has drawn page ink (dark pixels), not only its blank surface. */
const loupeHasInk = (page: Page) => loupe(page).evaluate((el) => {
  const canvas = el as HTMLCanvasElement, { data } = canvas.getContext('2d')!.getImageData(0, 0, canvas.width, canvas.height)
  for (let i = 0; i < data.length; i += 4) if (data[i + 3] > 200 && data[i] + data[i + 1] + data[i + 2] < 300) return true
  return false
})

for (const vp of [{ label: 'phone 390x844', viewport: { width: 390, height: 844 } }, { label: 'tablet 834x1194', viewport: { width: 834, height: 1194 } }]) {
  test.describe(`${vp.label}, touch`, () => {
    test.use({ viewport: vp.viewport, hasTouch: true, isMobile: true, deviceScaleFactor: 2 })

    test('press and hold selects a word; the drag grows it with a loupe and never scrolls the page', async ({ page }) => {
      await open(page, 'Touch.docx')
      const text = await firstText(page), f = await finger(page)
      await f.hold(text.x, text.y)
      await expect(loupe(page)).toBeVisible()
      // The loupe stands above the held line, clear of the finger, and shows the page's text.
      const glass = (await loupe(page).boundingBox())!
      expect(glass.y + glass.height).toBeLessThanOrEqual(text.line.top + 1)
      await frames(page)
      expect(await loupeHasInk(page)).toBe(true)

      // Down the page and to the right: a swipe this long would scroll, a selection does not.
      await f.move(text.x + 40, text.y + 160, 12)
      expect(await scrollTop(page)).toBe(0)
      await expect(loupe(page)).toBeVisible()
      await f.up()
      await expect(loupe(page)).toHaveCount(0)
      await expect(handles(page)).toHaveCount(2)
      for (const side of ['start', 'end'] as const) {
        const box = (await handle(page, side).boundingBox())!
        expect(box.width, side).toBeGreaterThanOrEqual(44)
        expect(box.height, side).toBeGreaterThanOrEqual(44)
      }
      // The start handle stands on the held line, the end handle lower down.
      const start = (await handle(page, 'start').boundingBox())!, end = (await handle(page, 'end').boundingBox())!
      expect(end.y).toBeGreaterThan(start.y + 40)

      const copy = copyButton(page)
      await expect(copy).toBeVisible()
      expect((await copy.boundingBox())!.height).toBeGreaterThanOrEqual(44)
      await copy.tap()
      await expect(copy).toHaveAttribute('data-state', 'copied')
      const copied = (await clipboard(page))!
      // From inside line 1 across whole lines into a later one.
      expect(copied.split('\n').length).toBeGreaterThan(3)
      expect(LINE(0).endsWith(copied.split('\n')[0])).toBe(true)
      expect(copied.split('\n')[1]).toBe(LINE(1))
    })

    test('the menu by the selection: it fits the screen, Select all keeps it in reach, Find searches for the selection', async ({ page }) => {
      await open(page, 'Touch.docx')
      const text = await firstText(page), f = await finger(page)
      await f.hold(text.x, text.y)
      await f.up()
      const menu = page.locator('[data-officeview-ui="selection-menu"]')
      await expect(menu).toBeVisible()
      await expect(menu.getByRole('button')).toHaveText(await page.evaluate(() => typeof navigator.share === 'function') ? ['Copy', 'Select all', 'Find', 'Share'] : ['Copy', 'Select all', 'Find'])
      const inPane = async () => {
        const m = (await menu.boundingBox())!, pane = (await region(page).boundingBox())!
        expect(m.x).toBeGreaterThanOrEqual(pane.x)
        expect(m.x + m.width).toBeLessThanOrEqual(pane.x + pane.width + 0.5)
        expect(m.y).toBeGreaterThanOrEqual(pane.y)
        expect(m.y + m.height).toBeLessThanOrEqual(pane.y + pane.height)
        expect(m.height).toBeGreaterThanOrEqual(44)
      }
      await inPane()

      // Select all: the selection runs far past the screen, and the menu stays on it.
      await menu.getByRole('button', { name: 'Select all' }).tap()
      await expect(handle(page, 'start')).toHaveCount(1)
      await inPane()
      await copyButton(page).tap()
      await expect(copyButton(page)).toHaveAttribute('data-state', 'copied')
      const all = (await clipboard(page))!.split('\n')
      expect(all[0]).toBe(LINE(0))
      expect(all[all.length - 1]).toBe(LINE(139))

      // Find: back to one word, then search for it.
      await region(page).evaluate((el) => { el.scrollTop = 0 })
      await f.down(text.x, text.y + 300)
      await f.up()
      await expect(handles(page)).toHaveCount(0)
      await f.hold(text.x, text.y)
      await f.up()
      await copyButton(page).tap()
      const word = (await clipboard(page))!
      await menu.getByRole('button', { name: 'Find' }).tap()
      const field = page.locator('input[type="search"]')
      await expect(field).toHaveValue(word)
      await expect(field).not.toBeFocused()
      await expect(handles(page)).toHaveCount(0)
      await expect(page.getByTestId('officeview-search-status')).toContainText(/\d/)
    })

    test('a hold alone copies the one word; a tap elsewhere puts the selection away', async ({ page }) => {
      await open(page, 'Touch.docx')
      const text = await firstText(page), f = await finger(page)
      await f.hold(text.x, text.y)
      await f.up()
      await expect(handles(page)).toHaveCount(2)
      await copyButton(page).tap()
      const word = (await clipboard(page))!
      expect(word).toMatch(/^[\p{L}\p{N}]+$/u)
      expect(LINE(0).split(/[ ,.]+/)).toContain(word)

      const box = (await region(page).boundingBox())!
      await f.down(box.x + box.width / 2, box.y + box.height - 40)
      await f.up()
      await expect(handles(page)).toHaveCount(0)
      await expect(copyButton(page)).toHaveCount(0)
    })

    test('dragging the end handle moves that end, with the loupe; the start stays', async ({ page }) => {
      await open(page, 'Touch.docx')
      const text = await firstText(page), f = await finger(page)
      await f.hold(text.x, text.y)
      await f.up()
      await expect(handles(page)).toHaveCount(2)
      await copyButton(page).tap()
      const word = (await clipboard(page))!
      const startBefore = (await handle(page, 'start').boundingBox())!

      const end = (await handle(page, 'end').boundingBox())!
      const grip = { x: end.x + end.width / 2, y: end.y + end.height / 2 }
      await f.down(grip.x, grip.y)
      await f.move(grip.x + 30, grip.y + 120, 12)
      await expect(loupe(page)).toBeVisible()
      await expect(copyButton(page)).toHaveCount(0)
      expect(await scrollTop(page)).toBe(0)
      await f.up()
      await expect(loupe(page)).toHaveCount(0)
      const startAfter = (await handle(page, 'start').boundingBox())!
      expect(Math.abs(startAfter.x - startBefore.x)).toBeLessThan(1)
      expect(Math.abs(startAfter.y - startBefore.y)).toBeLessThan(1)
      await copyButton(page).tap()
      const grown = (await clipboard(page))!
      expect(grown.startsWith(word)).toBe(true)
      expect(grown.split('\n').length).toBeGreaterThan(2)
    })

    test('a handle held at the bottom edge scrolls the pages and the selection follows', async ({ page }) => {
      await open(page, 'Touch.docx')
      const text = await firstText(page), f = await finger(page)
      await f.hold(text.x, text.y)
      await f.up()
      const end = (await handle(page, 'end').boundingBox())!
      const box = (await region(page).boundingBox())!
      await f.down(end.x + end.width / 2, end.y + end.height / 2)
      await f.move(end.x + end.width / 2, box.y + box.height - 6, 10)
      await expect.poll(() => scrollTop(page), { timeout: 10_000 }).toBeGreaterThan(200)
      await f.up()
      const settled = await scrollTop(page)
      await frames(page)
      expect(await scrollTop(page)).toBe(settled)
      await copyButton(page).tap()
      // More lines than fit between the first line and the bottom edge without scrolling.
      expect((await clipboard(page))!.split('\n').length).toBeGreaterThan(20)
    })

    test('a swipe still scrolls and selects nothing', async ({ page }) => {
      await open(page, 'Touch.docx')
      const f = await finger(page)
      test.skip(!f.native, 'native scrolling needs real touch input (Chromium)')
      const box = (await region(page).boundingBox())!
      await f.down(box.x + box.width / 2, box.y + box.height * 0.7)
      await f.move(box.x + box.width / 2, box.y + box.height * 0.3, 10)
      await f.up()
      await expect.poll(() => scrollTop(page)).toBeGreaterThan(50)
      await expect(handles(page)).toHaveCount(0)
      await expect(loupe(page)).toHaveCount(0)
    })

    test('a slide: hold, handles and copy work on PowerPoint text', async ({ page }) => {
      await open(page, 'Touch.pptx')
      const text = await firstText(page), f = await finger(page)
      await f.hold(text.x, text.y)
      await expect(loupe(page)).toBeVisible()
      await f.move(text.line.right + 20, text.y, 8)
      await f.up()
      await expect(handles(page)).toHaveCount(2)
      await copyButton(page).tap()
      const copied = (await clipboard(page))!
      expect('Slide text for the touch selection test'.endsWith(copied)).toBe(true)
      expect(copied.split(' ').length).toBeGreaterThan(1)
    })
  })
}

test.describe('desktop 1280x800, mouse', () => {
  test.use({ viewport: { width: 1280, height: 800 } })
  test('a mouse drag selects as before, without handles, loupe or the floating Copy button', async ({ page }) => {
    await open(page, 'Touch.docx')
    const text = await firstText(page)
    await page.mouse.move(text.x, text.y)
    await page.mouse.down()
    await page.mouse.move(text.x + 200, text.y + 60, { steps: 6 })
    await page.mouse.up()
    await expect(page.getByTestId('officeview-copy-selection')).toBeEnabled()
    await expect(handles(page)).toHaveCount(0)
    await expect(loupe(page)).toHaveCount(0)
    await expect(copyButton(page)).toHaveCount(0)
  })
})
