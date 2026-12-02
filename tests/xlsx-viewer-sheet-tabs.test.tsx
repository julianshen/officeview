/**
 * Restyle stage 2, Task 2: the worksheet tabs under the grid replace the
 * Worksheet select (S2-R3: the same sheets, in order; S2-R4: manual activation).
 */
import { afterEach, describe, expect, it } from 'vitest'
import { act, cleanup, fireEvent, render, waitFor, type RenderResult } from '@testing-library/react'
import InteractiveSheetDoc from '../src/components/xlsx/InteractiveSheetDoc'
import { SheetTabs } from '../src/components/xlsx/SheetTabs'
import { workbookOf } from './helpers/xlsx-find'
import { chooseSheet } from './helpers/sheet-tabs'

afterEach(cleanup)

const sheetOf = (sheetId: string) => ({ sheetId, cells: [{ row: 0, col: 0, value: `Head ${sheetId}` }, { row: 1, col: 0, value: `${sheetId}-cell` }] })
const settled = () => act(async () => { for (let i = 0; i < 4; i++) await new Promise(resolve => setTimeout(resolve, 0)) })

async function mount(): Promise<RenderResult> {
  const ui = render(<InteractiveSheetDoc doc={workbookOf([sheetOf('A'), sheetOf('B'), sheetOf('C')])} />)
  await waitFor(() => expect(ui.getByRole('status').textContent).not.toContain('Loading sheet'))
  await settled()
  return ui
}

describe('worksheet tabs (restyle stage 2)', () => {
  it('renders one tab per sheet in order with the active one selected', async () => {
    const ui = await mount()
    const list = ui.getByRole('tablist', { name: 'Worksheets' })
    expect(list.getAttribute('aria-orientation')).toBe('horizontal')
    expect(list.closest('[data-officeview-ui="sheet-tabs"]')).not.toBeNull()
    const tabs = ui.getAllByRole('tab')
    expect(tabs.map(tab => tab.textContent)).toEqual(['Sheet A', 'Sheet B', 'Sheet C'])
    expect(tabs.map(tab => tab.getAttribute('aria-selected'))).toEqual(['true', 'false', 'false'])
    expect(tabs.map(tab => tab.tabIndex)).toEqual([0, -1, -1])
  })

  it('clicking a tab switches the sheet (grid shows the other sheet\'s cells)', async () => {
    const ui = await mount()
    await chooseSheet(ui, 'Sheet B')
    await waitFor(() => expect(ui.getByRole('grid').textContent).toContain('B-cell'))
    expect(ui.getByRole('grid').textContent).not.toContain('A-cell')
    expect(ui.getByRole('tab', { name: 'Sheet B' }).getAttribute('aria-selected')).toBe('true')
    expect(ui.getByRole('tab', { name: 'Sheet A' }).getAttribute('aria-selected')).toBe('false')
  })

  it('ArrowRight moves focus without switching; Enter switches', async () => {
    const ui = await mount()
    const first = ui.getByRole('tab', { name: 'Sheet A' }), second = ui.getByRole('tab', { name: 'Sheet B' })
    first.focus()
    fireEvent.keyDown(first, { key: 'ArrowRight' })
    expect(document.activeElement).toBe(second)
    await settled()
    expect(second.getAttribute('aria-selected')).toBe('false')
    expect(ui.getByRole('grid').textContent).toContain('A-cell')
    fireEvent.keyDown(second, { key: 'End' })
    expect(document.activeElement).toBe(ui.getByRole('tab', { name: 'Sheet C' }))
    fireEvent.keyDown(document.activeElement!, { key: 'Home' })
    expect(document.activeElement).toBe(first)
    fireEvent.keyDown(first, { key: 'ArrowRight' })
    // A button activates on Enter through its click; jsdom does not synthesise that click, so it is fired here.
    fireEvent.keyDown(second, { key: 'Enter' })
    fireEvent.click(second)
    await waitFor(() => expect(ui.getByRole('grid').textContent).toContain('B-cell'))
    expect(second.getAttribute('aria-selected')).toBe('true')
    expect(document.activeElement).toBe(second)
  })

  it('a 60-character name truncates visually but keeps the full accessible name and title', () => {
    const name = 'Quarterly revenue by region and product line, fiscal 2026 Q4'.padEnd(60, '.')
    expect(name).toHaveLength(60)
    const ui = render(<SheetTabs sheets={[{ id: '1', name }, { id: '2', name: 'Short' }]} activeSheetId="1" onSheetChange={() => {}} />)
    const tab = ui.getByRole('tab', { name })
    expect(tab.getAttribute('title')).toBe(name)
    expect(tab.className).toContain('ov:max-w-[200px]')
    expect(tab.querySelector('.ov\\:truncate')?.textContent).toBe(name)
  })

  it('there is no Worksheet select any more', async () => {
    const ui = await mount()
    expect(ui.queryByRole('combobox', { name: 'Worksheet' })).toBeNull()
  })
})
