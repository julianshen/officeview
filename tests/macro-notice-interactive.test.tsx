import { afterEach, expect, it, vi } from 'vitest'
import { cleanup, render, waitFor } from '@testing-library/react'
import { OfficeFile } from '../src/components/OfficeFile'
import * as loader from '../src/components/loadOfficeSource'
import { MACRO_NOTICE } from '../src/core/macros'
import { workbookOf } from './helpers/xlsx-find'

afterEach(() => { cleanup(); vi.restoreAllMocks() })
const macroWorkbook = () => {
  const doc = workbookOf([{ sheetId: 'A', cells: [{ row: 0, col: 0, value: 1 }] }])
  doc.macros = [{ kind: 'vba', part: 'xl/vbaProject.bin', bytes: 12, signed: false, bindings: [] }]
  return doc
}
const count = (c: HTMLElement) => c.textContent?.split(MACRO_NOTICE).length! - 1

it('the interactive spreadsheet viewer shows the macro line exactly once', async () => {
  vi.spyOn(loader, 'loadOfficeSource').mockResolvedValue(macroWorkbook())
  const ui = render(<OfficeFile data={new Uint8Array([1])} interactiveSheets />)
  await waitFor(() => expect(count(ui.container)).toBe(1), { timeout: 15000 })
}, 20000)

it('macroNotice={false} hides it there too', async () => {
  vi.spyOn(loader, 'loadOfficeSource').mockResolvedValue(macroWorkbook())
  const onMacros = vi.fn()
  const ui = render(<OfficeFile data={new Uint8Array([1])} interactiveSheets macroNotice={false} onMacros={onMacros} />)
  await waitFor(() => { expect(ui.container.textContent).not.toMatch(/Loading/); expect(ui.container.querySelector('canvas')).toBeTruthy() }, { timeout: 15000 })
  expect(count(ui.container)).toBe(0)
  expect(onMacros).toHaveBeenCalledExactlyOnceWith(macroWorkbook().macros)
}, 20000)
