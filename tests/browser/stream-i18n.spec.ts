/** A streamed deck and a streamed spreadsheet in longer languages: no text is cut off, leaves the viewer or covers another control. */
import { expect, test, type Page } from '@playwright/test'
import { LANGUAGES, layoutFaults, SCREENS } from './layout-faults'
import { filterList, sheetReady, sortDialog } from './sheet-states'

const P = Number(process.env.OV_STREAM_PORT ?? 4181)
const settled = (page: Page) => page.waitForFunction(() => document.getAnimations().every((a) => a.playState !== 'running'))

for (const { size, use } of SCREENS) test.describe(size, () => {
  test.use(use)
  for (const [name, language] of Object.entries(LANGUAGES)) {
    test(`a streamed deck in ${name}`, async ({ page }, info) => {
      const faults: Record<string, string[]> = {}
      const look = async (state: string) => {
        await settled(page)
        await page.screenshot({ path: info.outputPath(`${state}.png`) })
        const found = await layoutFaults(page)
        if (found.length) faults[state] = found
      }
      await page.goto(`/src/debug/stream-viewer.html?port=${P}&doc=lo-tdf115394.pptx&print=cap2&copy=full&${language.query}`)
      await expect(page.locator('[data-unit-wrap]')).toHaveCount(5)
      const print = page.locator('[data-ov-print-button]')
      await expect(print).toHaveAccessibleName(language.print)
      await look('at rest')

      await page.locator('[role="document"]').focus()
      await page.keyboard.press('Control+f')
      const field = page.getByTestId('officeview-search').locator('input')
      await field.fill('transition')
      await expect(page.getByTestId('officeview-search-status')).toHaveText(/\d/)
      await look('search')
      await field.fill('nowhere to be found')
      await expect(page.getByTestId('officeview-search-status')).toHaveText(language.noMatches)
      await look('search, no matches')
      await field.press('Escape')
      await expect(page.getByTestId('officeview-search')).toHaveCount(0)

      await print.click()
      const dialog = page.getByRole('dialog')
      await expect(dialog).toBeVisible()
      await look('print dialog')

      // Three pages, one more than the server allows.
      await dialog.locator('input').last().fill('3')
      await dialog.getByRole('button').last().click()
      await expect(page.locator('[data-ov-print-notice]')).not.toHaveText('')
      await look('print notice')

      expect(faults).toEqual({})
    })

    test(`a streamed spreadsheet in ${name}`, async ({ page }, info) => {
      const faults: Record<string, string[]> = {}
      const look = async (state: string) => {
        await settled(page)
        await page.screenshot({ path: info.outputPath(`${state}.png`) })
        const found = await layoutFaults(page)
        if (found.length) faults[state] = found
      }
      // The author hid rows in this workbook, and copying is off: both are said above the sheet.
      await page.goto(`/src/debug/stream-viewer.html?port=${P}&sheets=view&doc=filter-auto-hidden&copy=off&${language.query}`)
      await sheetReady(page, language.table)
      const notice = page.locator('[data-officeview-notice]')
      await expect(notice).toContainText(language.table['sheet.streamAuthorHidden'])
      await expect(notice).toContainText(language.table['stream.textOff'])
      await look('at rest')
      await filterList(page, 'B', language.table)
      await look('filter list')
      await page.keyboard.press('Escape')
      await sortDialog(page, 'B', language.table)
      await look('sort dialog')
      expect(faults).toEqual({})
    })
  }
})
