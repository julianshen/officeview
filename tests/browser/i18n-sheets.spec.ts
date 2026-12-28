/** Spreadsheets in longer languages: no text is cut off, leaves the viewer or covers another control. */
import { expect, test, type Page } from '@playwright/test'
import type { english } from '../../src/debug/marked'
import { fmt } from '../../src/i18n/fmt'
import { buildXlsx } from '../../src/testdata/ooxml-builders'
import { language, LANGUAGES, layoutFaults, SCREENS, shortened, type Language } from './layout-faults'
import { conditions, filterList, find, headerActions, notice, sheetReady, sortDialog, wrongAddress, wrongValue } from './sheet-states'

const LOCALES = ['zh-CN', 'zh-TW', 'ja', 'ko', 'de', 'es'] as const
const F = fmt('en-US')
const book = () => buildXlsx([
  { name: 'Sales', rows: Array.from({ length: 24 }, (_, r) => ({ r: r + 1, cells: ['A', 'B', 'C', 'D'].map((col, c) => ({ ref: `${col}${r + 1}`, v: r === 0 ? c + 1 : r * (c + 1) })) })) },
  { name: 'Costs', rows: [{ r: 1, cells: [{ ref: 'A1', v: 1 }] }] },
])

async function open(page: Page, { query, table }: Language): Promise<void> {
  await page.route((url) => url.pathname.startsWith('/__fixtures/'), async (route) => route.fulfill({ body: Buffer.from(await book()), contentType: 'application/octet-stream' }))
  await page.goto(`/src/debug/viewer-e2e.html?src=/__fixtures/Sales.xlsx&name=1&${query}`)
  await sheetReady(page, table)
}
const settled = (page: Page) => page.waitForFunction(() => document.getAnimations().every((a) => a.playState !== 'running'))

/** Every state of a spreadsheet that shows interface text, one after the other. */
async function states(page: Page, { table }: Language, look: (state: string) => Promise<void>): Promise<void> {
  await look('at rest')
  await find(page, 'nowhere to be found')
  await expect(page.getByTestId('officeview-search-status')).toHaveText(table['controls.noMatches']({}, F))
  await look('find, no matches')
  await find(page, '')
  await wrongAddress(page, table)
  await look('wrong address')
  await page.keyboard.press('Escape')
  await notice(page, table)
  await look('resize notice')
  await headerActions(page, 'B', table)
  await look('column menu')
  await filterList(page, 'B', table)
  await look('filter list')
  await conditions(page, table)
  await look('two conditions')
  await wrongValue(page, table)
  await look('wrong value')
  await page.keyboard.press('Escape')
  await sortDialog(page, 'B', table)
  await look('sort dialog')
  await page.keyboard.press('Escape')
}

for (const { size, use } of SCREENS) test.describe(size, () => {
  test.use(use)
  for (const [name, lang] of Object.entries(LANGUAGES)) test(`a spreadsheet in ${name}`, async ({ page }, info) => {
    const faults: Record<string, string[]> = {}
    await open(page, lang)
    await states(page, lang, async (state) => {
      await settled(page)
      await page.screenshot({ path: info.outputPath(`${state}.png`) })
      const found = await layoutFaults(page)
      if (found.length) faults[state] = found
    })
    expect(faults).toEqual({})
  })

  for (const locale of LOCALES) test(`buttons, refusals and "no matches" are shown whole in ${locale}`, async ({ page }) => {
    const lang = language(`locale=${locale}`, (await import(`../../src/i18n/locales/${locale}.ts`)).default as typeof english)
    const faults: Record<string, string[]> = {}
    await open(page, lang)
    await states(page, lang, async (state) => {
      const found = [...(await shortened(page)).filter((text) => text.whole).map(({ text }) => text), ...(await layoutFaults(page)).filter((fault) => fault.startsWith('cut off'))]
      if (found.length) faults[state] = found
    })
    expect(faults).toEqual({})
  })
})

for (const locale of ['en-US', ...LOCALES] as const) test(`a failed copy is shown whole on a phone in ${locale}`, async ({ page }) => {
  const lang = locale === 'en-US' ? LANGUAGES.English! : language(`locale=${locale}`, (await import(`../../src/i18n/locales/${locale}.ts`)).default as typeof english)
  await page.setViewportSize({ width: 375, height: 667 })
  await open(page, lang)
  const status = page.locator('[data-officeview-ui=viewer-status]')
  const shown = async () => {
    await settled(page)
    return status.evaluate((el) => ({ right: el.scrollWidth - el.clientWidth, below: el.scrollHeight - el.clientHeight, inView: el.getBoundingClientRect().bottom <= innerHeight + 0.5 }))
  }
  await page.evaluate(() => { navigator.clipboard.writeText = () => Promise.reject(new Error('denied')); document.execCommand = () => false })
  await page.getByRole('grid').focus()
  await page.keyboard.press('ControlOrMeta+c')
  await expect(status).toContainText(lang.table['sheet.copyFailed'])
  expect(await shown()).toEqual({ right: 0, below: 0, inView: true })
})

test('the sort direction is shown whole on a phone in a wide font', async ({ page }) => {
  await page.setViewportSize({ width: 375, height: 667 })
  await open(page, LANGUAGES.marked)
  await page.addStyleTag({ content: '[role=dialog] select { font-family: monospace !important }' })
  await sortDialog(page, 'B', LANGUAGES.marked.table)
  await settled(page)
  expect(await layoutFaults(page)).toEqual([])
})

test('a button outside the viewer, and one whose name is shortened, are reported', async ({ page }) => {
  await page.setViewportSize({ width: 1280, height: 800 })
  await open(page, LANGUAGES.English)
  await sortDialog(page, 'B', LANGUAGES.English.table)
  await settled(page)
  expect(await layoutFaults(page)).toEqual([])
  const style = await page.addStyleTag({ content: '[data-officeview-ui=sheet-navigator] [type=submit]{position:relative;left:2000px} [data-add-level]{display:block!important;width:30px!important;overflow:hidden;text-overflow:ellipsis;white-space:nowrap}' })
  expect(await layoutFaults(page)).toContain(`leaves the viewer: "${LANGUAGES.English.table['sheet.goTo']}"`)
  expect(await shortened(page)).toContainEqual({ text: LANGUAGES.English.table['sheet.addLevel'], whole: true })
  await style.evaluate((el) => (el as Element).remove())
  expect(await layoutFaults(page)).toEqual([])
})
