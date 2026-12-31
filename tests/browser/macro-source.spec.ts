import { expect, test, type Page } from '@playwright/test'
import { asVariant, type MacroVariant } from '../../src/testdata/macro-fixtures'
import { buildDocx, buildPptx, buildXlsx } from '../../src/testdata/ooxml-builders'
import { code, fixture, metadata } from '../helpers/vba-fixture'

// Only synthetic packages. This harness never opts in to VBA execution.
async function open(page: Page, format: MacroVariant, project: Uint8Array, { paged = false, copy = false } = {}) {
  const [dir, base] = format.startsWith('d')
    ? ['word', await buildDocx([{ runs: [{ text: 'Report' }] }])] as const
    : format.startsWith('p')
      ? ['ppt', await buildPptx([{ paragraphs: [{ runs: [{ text: 'Report' }] }] }])] as const
      : ['xl', await buildXlsx([{ name: 'Data', rows: [{ r: 1, cells: [{ ref: 'A1', v: 1 }, { ref: 'B1', v: 2 }] }] }])] as const
  const bytes = await asVariant(base, format, { parts: { [dir + '/vbaProject.bin']: project }, signed: true })
  const path = '/__fixtures/report.' + format
  await page.route(path, route => route.fulfill({ body: Buffer.from(bytes), contentType: 'application/octet-stream' }))
  const requests: string[] = []
  await page.route('**/officeview-vba.js*', route => {
    requests.push(route.request().method())
    return route.abort()
  })
  await page.goto('/src/debug/viewer-e2e.html?name=1&copy=' + Number(copy) + '&src=' + path + (paged ? '&worker=1&paged=1' : ''))
  const toggle = page.getByRole('button', { name: 'Macros', exact: true })
  await expect(toggle).toHaveAttribute('aria-expanded', 'false')
  await expect(page.getByText('This file contains macros. They are not run.')).toBeVisible()
  if (paged) expect(await page.evaluate(() => window.__viewerE2E?.counts().open)).toBe(1)
  await expect(page.getByText(/café/)).toHaveCount(0)
  await expect(page.getByLabel('Manual Excel macros')).toHaveCount(0)
  await toggle.click()
  return { toggle, requests }
}

for (const format of ['docm', 'dotm', 'pptm', 'potm', 'ppsm', 'xlsm', 'xltm', 'paged-xlsm'] as const) {
  test(format + ' displays and searches source as inert text on demand', async ({ page }) => {
    const { toggle, requests } = await open(page, format === 'paged-xlsm' ? 'xlsm' : format, fixture(), { paged: format === 'paged-xlsm' })
    const panel = page.getByRole('region', { name: 'VBA source' })
    const pre = panel.locator('pre')
    await expect(pre).toBeVisible()
    expect(await pre.textContent()).toBe(code)
    await expect(pre.locator('i')).toHaveCount(0)
    await expect(panel.getByText('Automatic procedure names (inactive): workbook_open')).toBeVisible()
    const search = panel.getByRole('searchbox', { name: 'Find in modules' })
    await search.fill('<I>')
    await search.press('Enter')
    await expect(pre.locator('mark')).toHaveText('<i>')
    await expect(panel.getByRole('status')).toHaveText('Book, line 2')
    expect(await pre.textContent()).toBe(code)
    expect(await pre.evaluate(el => el.dispatchEvent(new Event('copy', { bubbles: true, cancelable: true })))).toBe(false)
    await toggle.click()
    await expect(panel).toHaveCount(0)
    await expect(page.getByLabel('Manual Excel macros')).toHaveCount(0)
    expect(requests).toEqual([])
  })
}

for (const format of ['docm', 'pptm', 'xlsm'] as const) {
  test(format + ' withholds source and search when protection is indeterminate', async ({ page }) => {
    const { requests } = await open(page, format, fixture(''))
    await expect(page.getByText(/VBA source withheld/)).toBeVisible()
    await expect(page.getByRole('searchbox', { name: 'Find in modules' })).toHaveCount(0)
    await expect(page.getByText(/café/)).toHaveCount(0)
    expect(requests).toEqual([])
  })
}

test('the host can allow copying without enabling execution', async ({ page }) => {
  const { requests } = await open(page, 'docm', fixture(), { copy: true })
  const pre = page.getByRole('region', { name: 'VBA source' }).locator('pre')
  await expect(pre).toBeVisible()
  expect(await pre.evaluate(el => el.dispatchEvent(new Event('copy', { bubbles: true, cancelable: true })))).toBe(true)
  expect(requests).toEqual([])
})

test('a nonempty protection marker keeps the signed project withheld', async ({ page }) => {
  const { requests } = await open(page, 'xlsm', fixture(metadata.replace('19E9"', '19E900"')))
  await expect(page.getByText(/VBA source withheld/)).toBeVisible()
  await expect(page.getByRole('region', { name: 'VBA source' })).toHaveCount(0)
  expect(requests).toEqual([])
})

test('a broken project reports failure without displaying partial source', async ({ page }) => {
  const { requests } = await open(page, 'pptm', fixture(metadata, 0xffffffff))
  await expect(page.getByText(/VBA source unavailable/)).toBeVisible()
  await expect(page.getByRole('region', { name: 'VBA source' })).toHaveCount(0)
  expect(requests).toEqual([])
})
