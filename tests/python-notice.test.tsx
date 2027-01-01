import { afterEach, expect, it, vi } from 'vitest'
import { readFileSync } from 'node:fs'
import { join } from 'node:path'
import { cleanup, render, waitFor } from '@testing-library/react'
import { OfficeFile } from '../src/components/OfficeFile'
import * as loader from '../src/components/loadOfficeSource'
import { PYTHON_NOTICE } from '../src/core/python'
import de from '../src/i18n/locales/de'
import { workbookOf } from './helpers/xlsx-find'

afterEach(() => { cleanup(); vi.restoreAllMocks() })
const sample = () => new Uint8Array(readFileSync(join(__dirname, 'fixtures', 'xlsx-python', 'excel-mac-16.118.xlsx')))
const pythonWorkbook = () => {
  const doc = workbookOf([{ sheetId: 'A', cells: [{ row: 0, col: 0, value: 1 }] }])
  doc.python = { part: 'xl/python.xml', bytes: 10, scripts: ['1'], cells: [{ sheet: 'A', ref: 'A1', script: 0, returns: 'value', args: [], hasSavedResult: true }], cellCount: 1 }
  return doc
}
const count = (c: HTMLElement, text = PYTHON_NOTICE) => c.textContent?.split(text).length! - 1
const lines = (c: HTMLElement) => [...c.querySelectorAll('[role="status"][data-officeview-python-notice]')].map(n => n.textContent)

it('the page view shows one line for a workbook Excel saved with Python cells', async () => {
  const ui = render(<OfficeFile data={sample()} />)
  await waitFor(() => expect(lines(ui.container)).toEqual([PYTHON_NOTICE]), { timeout: 15000 })
}, 20000)

it('pythonNotice={false} hides the line in the page view', async () => {
  const ui = render(<OfficeFile data={sample()} pythonNotice={false} />)
  await waitFor(() => expect(ui.container.querySelector('canvas')).toBeTruthy(), { timeout: 15000 })
  expect(lines(ui.container)).toEqual([])
}, 20000)

it('the interactive spreadsheet viewer shows the line exactly once, in the viewer language', async () => {
  vi.spyOn(loader, 'loadOfficeSource').mockResolvedValue(pythonWorkbook())
  const ui = render(<OfficeFile data={new Uint8Array([1])} interactiveSheets />)
  await waitFor(() => expect(count(ui.container)).toBe(1), { timeout: 15000 })
  expect(de['core.python']).not.toBe(PYTHON_NOTICE)
}, 20000)

it('pythonNotice={false} hides it there too, and a workbook without Python shows none', async () => {
  vi.spyOn(loader, 'loadOfficeSource').mockResolvedValue(pythonWorkbook())
  const ui = render(<OfficeFile data={new Uint8Array([1])} interactiveSheets pythonNotice={false} />)
  await waitFor(() => { expect(ui.container.textContent).not.toMatch(/Loading/); expect(ui.container.querySelector('canvas')).toBeTruthy() }, { timeout: 15000 })
  expect(count(ui.container)).toBe(0)
}, 20000)
