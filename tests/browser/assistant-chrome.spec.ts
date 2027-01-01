/**
 * The floating assistant's pencil button and the viewer's own controls (src/debug/assistant-chrome.html: the layout the
 * assistant's README documents). At each width no viewer control may sit under the button, for a document, a deck and a
 * workbook. Every case first proves that its document does put a control where the button rests when nothing is in the
 * way: a short document's viewer ends far above that corner and would pass whatever the button did.
 */
import { expect, test, type Page } from '@playwright/test'
import { buildDocx, buildPptxDeck, buildXlsx } from '../../src/testdata/ooxml-builders'

const WIDTHS = [{ width: 1300, height: 800 }, { width: 900, height: 800 }, { width: 390, height: 844 }]
const PHONE = WIDTHS[2]

const sheet = (name: string, rows: number) => ({
  name,
  rows: Array.from({ length: rows }, (_, r) => ({ r: r + 1, cells: ['A', 'B', 'C'].map((col, c) => ({ ref: `${col}${r + 1}`, v: r * c })) })),
})
const lines = (count: number) => buildDocx(Array.from({ length: count }, (_, i) => ({ runs: [{ text: `Line ${i + 1} of the document.` }] })))
const FILES: Record<string, () => Promise<Uint8Array>> = {
  'Report.docx': () => lines(120),
  'Short.docx': () => lines(1),
  'Deck.pptx': () => buildPptxDeck({ slides: Array.from({ length: 5 }, () => ({ shapes: [{ off: ['914400', '914400'], ext: ['7315200', '1828800'], paragraphs: [{ runs: [{ text: 'Slide' }] }] }] })) }),
  'Book.xlsx': () => buildXlsx([sheet('Data', 200)]),
  'Tabs.xlsx': () => buildXlsx(Array.from({ length: 40 }, (_, i) => sheet(`Sheet ${i + 1}`, 60))),
}

async function open(page: Page, name: string, query: Record<string, string> = {}): Promise<void> {
  await page.route((url) => url.pathname.startsWith('/__fixtures/'), async (route) => {
    const wanted = new URL(route.request().url()).pathname.slice('/__fixtures/'.length)
    await route.fulfill({ body: Buffer.from(await FILES[wanted]()), contentType: 'application/octet-stream' })
  })
  await page.goto(`/src/debug/assistant-chrome.html?${new URLSearchParams({ src: `/__fixtures/${name}`, ...query })}`)
  await page.getByRole('button', { name: 'Zoom in' }).waitFor()
}

const pencil = (page: Page) => page.getByRole('button', { name: /^Assistant/ })

/** The names of the viewer's visible controls under the button now, and under its resting place in the corner. */
function covered(page: Page): Promise<{ now: string[]; atRest: string[] }> {
  return page.evaluate(() => {
    const box = document.querySelector('.ov-assistant-floating')!.getBoundingClientRect()
    const under = (area: DOMRect) => [...document.querySelectorAll<HTMLElement>('[data-ov-instance] :is(button, input, select, a[href])')].filter((el) => !el.closest('.ov-assistant')).filter((el) => {
      const r = el.getBoundingClientRect(), strip = el.closest('[role=tablist]')?.getBoundingClientRect()
      const left = Math.max(r.left, strip?.left ?? r.left), right = Math.min(r.right, strip?.right ?? r.right)
      return right - left > 1 && r.height > 1 && left < area.right && right > area.left && r.top < area.bottom && r.bottom > area.top
    }).map((el) => el.getAttribute('aria-label') ?? el.textContent ?? '')
    return { now: under(document.querySelector('.ov-assistant-launcher')!.getBoundingClientRect()), atRest: under(new DOMRect(box.right - 80, box.bottom - 80, 64, 64)) }
  })
}

/** Px between the bottom edges of the button and its box: 16 at rest. */
const bottomGap = (page: Page) => page.evaluate(() => Math.round(document.querySelector('.ov-assistant-floating')!.getBoundingClientRect().bottom - document.querySelector('.ov-assistant-launcher')!.getBoundingClientRect().bottom))

/** What a click at the button's centre reaches. */
const reachable = (page: Page) => page.evaluate(() => {
  const r = document.querySelector('.ov-assistant-launcher')!.getBoundingClientRect()
  return !!document.elementFromPoint((r.left + r.right) / 2, (r.top + r.bottom) / 2)?.closest('.ov-assistant-launcher')
})

for (const { label, name, query } of [
  { label: 'docx', name: 'Report.docx', query: {} },
  { label: 'docx, dark', name: 'Report.docx', query: { theme: 'dark' } },
  { label: 'docx, mounted inside the viewer', name: 'Report.docx', query: { placement: 'inside' } },
  { label: 'pptx', name: 'Deck.pptx', query: {} },
  { label: 'xlsx', name: 'Book.xlsx', query: {} },
  { label: 'xlsx, interactive with many sheets', name: 'Tabs.xlsx', query: { interactive: '1' } },
] as { label: string; name: string; query: Record<string, string> }[]) {
  test(`${label}: no viewer control sits under the button at 1300, 900 and 390 px`, async ({ page }) => {
    await page.setViewportSize(WIDTHS[0])
    await open(page, name, query)
    for (const size of WIDTHS) {
      await page.setViewportSize(size)
      await expect.poll(async () => (await covered(page)).atRest, { message: `${size.width}: a control is where the button rests` }).not.toEqual([])
      await expect.poll(async () => (await covered(page)).now, { message: `${size.width}: controls under the button` }).toEqual([])
      // Polled like the two checks above: the button is placed by observers, a frame or more after the viewer's own layout.
      await expect.poll(() => reachable(page), { message: `${size.width}: the button can be clicked` }).toBe(true)
    }
  })
}

test('the button rests in the corner when nothing is there: a short document, or no toolbar', async ({ page }) => {
  await page.setViewportSize(WIDTHS[0])
  await open(page, 'Short.docx')
  // Its one page is short enough for this window: the viewer ends above the corner.
  await page.setViewportSize({ width: 390, height: 1100 })
  await expect.poll(async () => (await covered(page)).atRest).toEqual([])
  await expect.poll(() => bottomGap(page)).toBe(16)

  await page.setViewportSize(WIDTHS[0])
  await expect.poll(() => bottomGap(page)).toBeGreaterThan(16)
  await page.evaluate(() => window.__assistantChrome!.set({ toolbar: false }))
  await expect.poll(() => bottomGap(page)).toBe(16)
  await page.evaluate(() => window.__assistantChrome!.set({ toolbar: true }))
  await expect.poll(() => bottomGap(page)).toBeGreaterThan(16)
})

test('phone: the button follows the worksheet tabs when a long status message moves them', async ({ page }) => {
  await page.setViewportSize(PHONE)
  await open(page, 'Tabs.xlsx', { interactive: '1' })
  await expect.poll(async () => (await covered(page)).now).toEqual([])
  const tabs = page.getByRole('tablist'), top = (await tabs.boundingBox())!.y
  // The whole sheet is more than Copy takes: the status line says so, wraps, and pushes the tabs up.
  await page.getByRole('button', { name: 'Select worksheet' }).click()
  await page.getByRole('button', { name: 'Copy selection' }).click()
  await expect.poll(async () => (await tabs.boundingBox())!.y, { message: 'the tabs moved' }).toBeLessThan(top)
  await expect.poll(async () => (await covered(page)).now).toEqual([])
})

test('the button follows the viewer when the host puts something above it', async ({ page }) => {
  await page.setViewportSize(WIDTHS[0])
  await open(page, 'Short.docx')
  await page.setViewportSize({ width: 390, height: 1100 })
  await expect.poll(() => bottomGap(page)).toBe(16)
  // The banner leaves the viewer its height, so the viewer only moves: its dock ends 20 px or so above the box's bottom.
  const height = () => page.evaluate(() => Math.round(document.querySelector('[data-ov-instance]')!.getBoundingClientRect().height))
  const before = await height()
  await page.evaluate((banner) => window.__assistantChrome!.set({ banner }), 1100 - before - 20)
  await expect.poll(async () => (await covered(page)).atRest, { message: 'a control moved to the corner' }).not.toEqual([])
  expect(await height()).toBe(before)
  await expect.poll(async () => (await covered(page)).now).toEqual([])
})

test('phone: the open popover fits, upright and on its side, and the button stays usable', async ({ page }) => {
  await page.setViewportSize(PHONE)
  await open(page, 'Report.docx')
  await pencil(page).click()
  for (const size of [PHONE, { width: 844, height: 390 }]) {
    await page.setViewportSize(size)
    await expect.poll(async () => (await covered(page)).now).toEqual([])
    const [popover, button] = [(await page.getByRole('dialog').boundingBox())!, (await pencil(page).boundingBox())!]
    expect(popover.x).toBeGreaterThanOrEqual(0)
    expect(popover.y).toBeGreaterThanOrEqual(0)
    expect(popover.x + popover.width).toBeLessThanOrEqual(size.width)
    expect(popover.y + popover.height, 'the popover ends above the button').toBeLessThanOrEqual(button.y)
    await expect(page.getByRole('textbox', { name: 'Message to Assistant' })).toBeInViewport({ ratio: 1 })
  }
  await pencil(page).click()
  await expect(page.getByRole('dialog')).toHaveCount(0)
})

test('phone: the More menu opens over the button, not under it', async ({ page }) => {
  await page.setViewportSize(PHONE)
  await open(page, 'Report.docx')
  await page.getByRole('button', { name: 'More options' }).click()
  const menu = page.getByRole('menu', { name: 'More options' })
  await menu.waitFor()
  // Every point of every item, sampled across its width, belongs to the menu.
  expect(await menu.evaluate((el) => [...el.querySelectorAll('[role^=menuitem]')].flatMap((item) => {
    const r = item.getBoundingClientRect()
    return [0.05, 0.25, 0.5, 0.75, 0.95].filter((at) => !el.contains(document.elementFromPoint(r.left + r.width * at, r.top + r.height / 2))).map(() => item.textContent)
  }))).toEqual([])
})

test('docked: there is no button over the viewer', async ({ page }) => {
  await page.setViewportSize(WIDTHS[0])
  await open(page, 'Report.docx', { placement: 'docked' })
  await expect(pencil(page)).toHaveCount(0)
  await expect(page.getByRole('region', { name: 'Assistant' })).toBeVisible()
})
