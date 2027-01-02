import { afterEach, expect, it, vi } from 'vitest'
import { readFileSync } from 'node:fs'
import { join } from 'node:path'
import { cleanup, fireEvent, render, waitFor, within } from '@testing-library/react'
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
  cleanup()
  const german = render(<OfficeFile data={new Uint8Array([1])} interactiveSheets locale="de" />)
  await waitFor(() => expect(count(german.container, de['core.python'])).toBe(1), { timeout: 15000 })
  expect(count(german.container)).toBe(0)
}, 30000)

it('allowPrint={false} keeps the panel out of print output, with a guard that names this panel only', async () => {
  vi.spyOn(loader, 'loadOfficeSource').mockResolvedValue(pythonWorkbook())
  const guards = () => [...document.head.querySelectorAll('style[data-officeview-print-guard]')].map(n => n.textContent ?? '').filter(text => text.includes('data-officeview-python-panel'))
  const ui = render(<OfficeFile data={new Uint8Array([1])} allowPrint={false} />)
  await waitFor(() => expect(guards()).toHaveLength(1), { timeout: 15000 })
  const id = ui.container.querySelector('[data-officeview-python-panel]')!.getAttribute('data-officeview-python-panel')!
  expect(guards()[0]).toContain('@media print')
  expect(document.querySelector(guards()[0]!.slice(guards()[0]!.indexOf('{') + 1, guards()[0]!.indexOf('{display')))).toBe(ui.container.querySelector('[data-officeview-python-panel]'))
  expect(id).not.toBe('')
  cleanup()
  expect(guards()).toHaveLength(0)
  const allowed = render(<OfficeFile data={new Uint8Array([1])} />)
  await waitFor(() => expect(allowed.container.querySelector('[data-officeview-python-panel]')).toBeTruthy(), { timeout: 15000 })
  expect(guards()).toHaveLength(0)
}, 30000)

it('pythonNotice={false} hides it there too, and a workbook without Python shows none', async () => {
  vi.spyOn(loader, 'loadOfficeSource').mockResolvedValue(pythonWorkbook())
  const ui = render(<OfficeFile data={new Uint8Array([1])} interactiveSheets pythonNotice={false} />)
  await waitFor(() => { expect(ui.container.textContent).not.toMatch(/Loading/); expect(ui.container.querySelector('canvas')).toBeTruthy() }, { timeout: 15000 })
  expect(count(ui.container)).toBe(0)
}, 20000)

it('the Python button opens the code and the saved cards, and runs nothing', async () => {
  const ui = render(<OfficeFile data={sample()} />)
  const button = await ui.findByRole('button', { name: 'Python' }, { timeout: 15000 })
  expect(button.getAttribute('aria-expanded')).toBe('false')
  expect(ui.container.querySelector('[data-officeview-python-cell]')).toBeNull()
  fireEvent.click(button)
  await waitFor(() => expect(ui.container.querySelectorAll('[data-officeview-python-cell]')).toHaveLength(4), { timeout: 15000 })
  const panel = ui.getByRole('region', { name: 'Python in this workbook' })
  expect(panel.textContent).toContain('The code is shown for reading. It is not run.')
  expect(panel.textContent).toContain('xl(%P2%, headers=True)["y"].sum()')
  expect(panel.textContent).toContain('Reads A1:B4')
  expect(panel.textContent).toContain('Saved result: DataFrame')
  // The start-up code is there, folded.
  expect(panel.querySelector('details pre')!.textContent).toContain('import pandas as pd')
  // The DataFrame card: header row, index column and the values Excel saved.
  const table = within(panel).getByRole('table', { name: 'Saved preview' })
  expect([...table.querySelectorAll('tr')].map(r => [...r.children].map(c => c.textContent))).toEqual([['', 'x', 'y'], ['0', '1', '10'], ['1', '2', '20'], ['2', '3', '40']])
  expect(panel.querySelectorAll('[data-officeview-python-result="object"]')).toHaveLength(2)
  expect(panel.querySelectorAll('[data-officeview-python-result="image"]')).toHaveLength(1)
  fireEvent.click(button)
  expect(ui.container.querySelector('[data-officeview-python-cell]')).toBeNull()
}, 30000)

it('allowCopy={false} refuses copying code from the panel', async () => {
  const ui = render(<OfficeFile data={sample()} allowCopy={false} />)
  fireEvent.click(await ui.findByRole('button', { name: 'Python' }, { timeout: 15000 }))
  const panel = await ui.findByRole('region', { name: 'Python in this workbook' }, { timeout: 15000 })
  expect(panel.style.userSelect).toBe('none')
  expect(fireEvent.copy(panel.querySelector('pre')!)).toBe(false)
}, 30000)

it('the panel lists a bounded number of cells and a bounded length of each script, however many share one long script', async () => {
  const { default: PythonPanel, PANEL_CELLS, PANEL_CODE_CHARS } = await import('../src/components/PythonPanel')
  const cells = Array.from({ length: PANEL_CELLS + 50 }, (_, i) => ({ sheet: 'A', ref: `A${i + 1}`, script: 0, returns: 'value' as const, args: [], hasSavedResult: true }))
  const ui = render(<PythonPanel python={{ part: 'xl/python.xml', bytes: 10, scripts: ['x'.repeat(PANEL_CODE_CHARS * 3)], cells, cellCount: cells.length }} copy />)
  fireEvent.click(ui.container.querySelector('button')!)
  const listed = ui.container.querySelectorAll('[data-officeview-python-cell]')
  expect(listed).toHaveLength(PANEL_CELLS)
  expect(listed[0]!.querySelector('pre')!.textContent!.length).toBeLessThanOrEqual(PANEL_CODE_CHARS + 2)
  expect(ui.container.querySelector('section')!.lastElementChild!.textContent).toContain('50')
})

it('cells that show the same picture share one blob URL, revoked when the panel closes', async () => {
  const { default: PythonPanel } = await import('../src/components/PythonPanel')
  const made: string[] = [], revoked: string[] = []
  const create = vi.spyOn(URL, 'createObjectURL').mockImplementation(() => { made.push(`blob:test-${made.length}`); return made.at(-1)! })
  const revoke = vi.spyOn(URL, 'revokeObjectURL').mockImplementation((url: string) => { revoked.push(url) })
  const data = new Uint8Array([0x89, 0x50, 0x4e, 0x47])
  const cells = Array.from({ length: 5 }, (_, i) => ({ sheet: 'A', ref: `A${i + 1}`, script: 0, returns: 'value' as const, args: [], hasSavedResult: true, result: { kind: 'image' as const, image: { part: 'xl/media/image1.png', data, mime: 'image/png' as const } } }))
  const ui = render(<PythonPanel python={{ part: 'xl/python.xml', bytes: 10, scripts: ['1'], cells, cellCount: cells.length }} copy />)
  fireEvent.click(ui.container.querySelector('button')!)
  await waitFor(() => expect(ui.container.querySelectorAll('img')).toHaveLength(5))
  expect(made).toHaveLength(1)
  expect(new Set([...ui.container.querySelectorAll('img')].map(img => img.getAttribute('src')))).toEqual(new Set(made))
  expect(revoked).toEqual([])
  ui.unmount()
  expect(revoked).toEqual(made)
  create.mockRestore(); revoke.mockRestore()
})
