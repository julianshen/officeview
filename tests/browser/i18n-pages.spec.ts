/** Word and PowerPoint pages in longer languages: no text is cut off, leaves the viewer or covers another control. */
import { expect, test, type Page } from '@playwright/test'
import JSZip from 'jszip'
import { buildDocx, buildPptx } from '../../src/testdata/ooxml-builders'
import type { english } from '../../src/debug/marked'
import { fmt } from '../../src/i18n/fmt'
import { LANGUAGES, layoutFaults, SCREENS, type Language } from './layout-faults'

const LOCALES = ['zh-CN', 'zh-TW', 'ja', 'ko', 'de', 'es'] as const

/** A deck of the same slide `count` times. */
async function deck(count: number): Promise<Uint8Array> {
  const zip = await JSZip.loadAsync(await buildPptx([{ off: ['914400', '914400'], ext: ['7315200', '1828800'], paragraphs: [{ runs: [{ text: 'The report in one line' }] }] }]))
  const read = (path: string) => zip.file(path)!.async('string')
  const slide = await read('ppt/slides/slide1.xml'), slideRels = await read('ppt/slides/_rels/slide1.xml.rels')
  let rels = await read('ppt/_rels/presentation.xml.rels'), presentation = await read('ppt/presentation.xml')
  for (let n = 2; n <= count; n++) {
    zip.file(`ppt/slides/slide${n}.xml`, slide)
    zip.file(`ppt/slides/_rels/slide${n}.xml.rels`, slideRels)
    rels = rels.replace('</Relationships>', `<Relationship Id="rSlide${n}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide" Target="slides/slide${n}.xml"/></Relationships>`)
    presentation = presentation.replace('</p:sldIdLst>', `<p:sldId id="${300 + n}" r:id="rSlide${n}"/></p:sldIdLst>`)
  }
  zip.file('ppt/_rels/presentation.xml.rels', rels)
  zip.file('ppt/presentation.xml', presentation)
  return zip.generateAsync({ type: 'uint8array' })
}

const FILES = {
  'Report.docx': () => buildDocx(Array.from({ length: 220 }, (_, i) => ({ runs: [{ text: `Line ${i + 1} of the report.` }] }))),
  'Deck.pptx': () => deck(6),
} as const
type File = keyof typeof FILES

const settled = (page: Page) => page.waitForFunction(() => document.getAnimations().every((a) => a.playState !== 'running'))
const control = (page: Page, key: string) => page.locator(`[data-ov-control="${key}"]`)
const find = (page: Page) => page.locator('[data-officeview-chrome] input[type=search]')

async function open(page: Page, file: File, language: Language): Promise<void> {
  await page.route((url) => url.pathname.startsWith('/__fixtures/'), async (route) => route.fulfill({ body: Buffer.from(await FILES[file]()), contentType: 'application/octet-stream' }))
  // Printing fails, for its notice.
  await page.route((url) => url.pathname === '/src/components/paged/printDocument.ts', (route) => route.abort())
  await page.goto(`/src/debug/viewer-e2e.html?src=/__fixtures/${file}&name=1&${language.query}`)
  await page.locator('[data-officeview-root] canvas').first().waitFor({ timeout: 60_000 })
  await expect(page.getByRole('toolbar')).toHaveAccessibleName(language.toolbar)
  await expect(page.getByTestId('officeview-status-position')).not.toHaveText('')
}

for (const { size, use } of SCREENS) test.describe(size, () => {
  test.use(use)
  const phone = use.isMobile
  for (const file of Object.keys(FILES) as File[]) for (const [name, language] of Object.entries(LANGUAGES)) {
    test(`${file} in ${name}`, async ({ page }, info) => {
      const faults: Record<string, string[]> = {}
      const look = async (state: string) => {
        await settled(page)
        await page.screenshot({ path: info.outputPath(`${state}.png`) })
        const found = await layoutFaults(page)
        if (found.length) faults[state] = found
      }
      await open(page, file, language)
      await look('at rest')

      if (phone) await control(page, 'find').click()
      await find(page).fill('report')
      await expect(page.getByTestId('officeview-search-status')).toHaveText(/\d/)
      if (!phone) await expect(page.getByTestId('officeview-find-count')).toHaveText(/\d/)
      await look('find')
      await find(page).fill('nowhere to be found')
      await expect(page.getByTestId('officeview-search-status')).toHaveText(language.noMatches)
      await look('find, no matches')
      await find(page).fill('')
      if (phone) await find(page).press('Escape')

      const menu = phone ? 'more' : 'present-more'
      if (phone || file === 'Deck.pptx') {
        await control(page, menu).click()
        await expect(page.getByRole('menu')).toBeVisible()
        await look('menu')
        await page.keyboard.press('Escape')
      }

      await control(page, 'appearance').click()
      await page.locator('[data-accent=custom]').click()
      await expect(page.locator('input[type=color]')).toBeVisible()
      // Too light to read: the card says that it was darkened.
      await page.locator('input[type=color]').fill('#ffee00')
      await expect(page.getByTestId('officeview-accent-adjusted')).toBeVisible()
      await look('appearance')
      await page.keyboard.press('Escape')

      if (phone) { await control(page, 'more').click(); await page.getByRole('menuitem').last().click() } else await control(page, 'print').click()
      await expect(page.locator('[data-ov-print-notice] [role=status]')).not.toHaveText('')
      await look('print notice')

      expect(faults).toEqual({})
    })
  }
})

test.describe('on a phone', () => {
  test.use(SCREENS[0].use)
  // The line may end in "…", but its end can be the word that says "no".
  for (const locale of LOCALES) test(`"no matches" is shown whole in ${locale}`, async ({ page }) => {
    const table = (await import(`../../src/i18n/locales/${locale}.ts`)).default as typeof english
    await open(page, 'Report.docx', { ...LANGUAGES.English, query: `locale=${locale}`, toolbar: table['paged.toolbar'] })
    await control(page, 'find').click()
    await find(page).fill('nowhere to be found')
    const status = page.getByTestId('officeview-search-status')
    await expect(status).toHaveText(table['controls.noMatches']({}, fmt(locale)))
    expect(await status.evaluate((el) => el.scrollWidth - el.clientWidth)).toBeLessThanOrEqual(0)
  })
})

test('a cut label, a control outside the viewer and two controls on top of each other are named', async ({ page }) => {
  await page.setViewportSize({ width: 1280, height: 800 })
  await open(page, 'Deck.pptx', LANGUAGES.English)
  expect(await layoutFaults(page)).toEqual([])
  const broken = async (css: string) => {
    const style = await page.addStyleTag({ content: css })
    const found = await layoutFaults(page)
    await style.evaluate((el) => (el as Element).remove())
    return found
  }
  expect(await broken('[data-ov-control=present]{width:40px!important;min-width:0!important}')).toContain('cut off: "Present" (present)')
  expect(await broken('[data-ov-control=fit]{position:relative;left:60px}')).toContain('leaves the viewer: "Fit to width" (fit)')
  expect(await broken('[data-ov-control=print]{position:relative;left:60px}')).toContain('overlap: "Print" (print) and "Present" (present)')
  expect(await layoutFaults(page)).toEqual([])
})
