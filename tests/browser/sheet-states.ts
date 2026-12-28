/** Brings a spreadsheet into the states that show interface text, by the words of the language it is in. */
import { expect, type Page } from '@playwright/test'
import type { english } from '../../src/debug/marked'
import { fmt } from '../../src/i18n/fmt'

type Table = typeof english
const F = fmt('en-US')
const control = (page: Page, key: string) => page.locator(`[data-ov-control="${key}"]`)

/** The sheet is painted, and its tabs are named in the language. */
export async function sheetReady(page: Page, table: Table): Promise<void> {
  await page.locator('[role=gridcell]').first().waitFor({ state: 'attached', timeout: 60_000 })
  await expect(page.getByRole('tablist')).toHaveAccessibleName(table['sheet.tabs'])
}
export async function find(page: Page, text: string): Promise<void> {
  const field = page.locator('input[type=search]').first()
  if (!await field.isVisible()) await control(page, 'find').click()
  await field.fill(text)
  if (!text) await field.press('Escape')
}
/** Makes the selected column wider, which is announced. */
export async function notice(page: Page, table: Table): Promise<void> {
  await page.getByRole('grid').focus()
  await page.keyboard.press('Control+Home')
  await page.keyboard.press('Alt+Shift+ArrowRight')
  const width = table['sheet.columnSize']({ name: 'A', px: 0 }, F).split('0')[0]!
  await expect(page.locator('[data-officeview-ui=viewer-status]')).toContainText(width)
}
export async function headerActions(page: Page, letter: string, table: Table): Promise<void> {
  const col = letter.charCodeAt(0) - 65, open = page.locator(`[data-header-disclosure="${col}"]`)
  if (await open.count()) await open.click()
  else await page.locator(`[data-header-column="${col}"]`).first().hover()
  await expect(page.locator(`[data-action-column="${col}"]`).last()).toHaveAccessibleName(table['sheet.moreSort']({ name: letter }, F))
}
const action = async (page: Page, letter: string, table: Table, at: number) => {
  const button = page.locator(`[data-action-column="${letter.charCodeAt(0) - 65}"]`).nth(at)
  if (!await button.isVisible()) await headerActions(page, letter, table)
  await button.click()
}
export async function filterList(page: Page, letter: string, table: Table): Promise<void> {
  await action(page, letter, table, 1)
  const dialog = page.locator('[data-officeview-ui=filter-dropdown]')
  await expect(dialog.getByRole('button', { name: table['sheet.sortAsc'], exact: true })).toBeEnabled({ timeout: 30_000 })
  await expect(dialog.locator('[data-value-ordinal]').first()).toBeVisible()
}
export async function conditions(page: Page, table: Table): Promise<void> {
  const dialog = page.locator('[data-officeview-ui=filter-dropdown]')
  await dialog.getByLabel(table['sheet.method'], { exact: true }).selectOption('custom')
  await dialog.getByRole('checkbox', { name: table['sheet.twoConditions'], exact: true }).check()
  await expect(dialog.getByLabel(table['sheet.combineConditions'], { exact: true })).toBeVisible()
}
/** An address that no sheet has is refused beside the box; `wrongValue` is refused in the open filter. */
export async function wrongAddress(page: Page, table: Table): Promise<void> {
  const nav = page.locator('[data-officeview-ui=sheet-navigator]')
  await nav.locator('input').fill('?')
  await nav.locator('input').press('Enter')
  await expect(nav.getByRole('alert')).toBeVisible()
  await expect(nav).toHaveAccessibleName(table['sheet.goToNav'])
}
export async function wrongValue(page: Page, table: Table): Promise<void> {
  const dialog = page.locator('[data-officeview-ui=filter-dropdown]')
  await dialog.getByLabel(table['sheet.value'], { exact: true }).or(dialog.locator('input:not([type=checkbox])')).first().fill('abc')
  await expect(dialog.getByRole('alert').first()).toBeVisible()
}
export async function sortDialog(page: Page, letter: string, table: Table): Promise<void> {
  await action(page, letter, table, 2)
  const dialog = page.locator('[data-officeview-ui=sort-dialog]')
  for (let n = 1; n < 3; n++) await dialog.locator('[data-add-level]').click()
  await expect(dialog.locator('fieldset')).toHaveCount(3)
  // On a phone this dialog is taller than the grid, and its focused field scrolls the grid's own headers up, in every language.
  await page.getByTestId('officeview-sheet-pane').evaluate((el) => { el.scrollTop = 0 })
}
