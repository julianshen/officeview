import { cleanup, fireEvent, render, within } from '@testing-library/react'
import { afterEach, expect, it } from 'vitest'
import { SourceModules } from '../src/components/MacroSource'
import type { VbaModule } from '../src/core/vba/source'

afterEach(cleanup)
const modules: VbaModule[] = [
  { name: 'Data', kind: 'document', automatic: ['workbook_open'], text: "Sub Workbook_Open()\r\n' İExample [*]\r\nEnd Sub" },
  { name: 'Billing', kind: 'standard', automatic: [], text: "Sub Example()\n' EXAMPLE\rEnd Sub" },
]

it('finds literal text across modules in both directions, preserving source and copy policy', () => {
  const ui = render(<SourceModules modules={modules} copy={false} />)
  const pane = ui.getByRole('region', { name: 'VBA source' })
  const search = within(pane).getByRole('searchbox')
  const selected = () => pane.querySelector('mark')?.textContent
  const source = () => pane.querySelector('pre')!
  fireEvent.change(search, { target: { value: 'example' } })
  fireEvent.keyDown(search, { key: 'Enter' })
  expect(selected()).toBe('Example')
  expect(ui.getByRole('status').textContent).toContain('Data')
  expect(ui.getByRole('status').textContent).toContain('2')
  expect(source().textContent).toBe(modules[0].text)
  expect(fireEvent.copy(pane.querySelector('mark')!)).toBe(false)
  fireEvent.click(ui.getByRole('button', { name: 'Next match' }))
  expect(ui.getByRole('status').textContent).toContain('Billing')
  expect(ui.queryByText(/workbook_open/)).toBeNull()
  expect(source().textContent).toBe(modules[1].text)
  fireEvent.keyDown(search, { key: 'Enter' })
  expect(selected()).toBe('EXAMPLE')
  fireEvent.keyDown(search, { key: 'Enter' })
  expect(source().textContent).toBe(modules[0].text)
  fireEvent.keyDown(search, { key: 'Enter', shiftKey: true })
  expect(selected()).toBe('EXAMPLE')
  fireEvent.click(ui.getByRole('button', { name: 'Previous match' }))
  expect(selected()).toBe('Example')
  fireEvent.change(ui.getByRole('combobox'), { target: { value: '0' } })
  expect(selected()).toBeUndefined()
  expect(ui.getByText(/workbook_open/)).toBeTruthy()
})

it('treats characters literally, ignores IME confirmation and clears a miss', () => {
  const ui = render(<SourceModules modules={modules} copy />)
  const input = ui.getByRole('searchbox')
  fireEvent.change(input, { target: { value: '[*]' } })
  fireEvent.keyDown(input, { key: 'Enter', isComposing: true })
  expect(ui.container.querySelector('mark')).toBeNull()
  fireEvent.keyDown(input, { key: 'Enter' })
  expect(ui.container.querySelector('mark')?.textContent).toBe('[*]')
  expect(fireEvent.copy(ui.container.querySelector('mark')!)).toBe(true)
  fireEvent.change(input, { target: { value: '.*' } })
  expect(ui.container.querySelector('mark')).toBeNull()
  fireEvent.keyDown(input, { key: 'Enter' })
  expect(ui.getByRole('status').textContent).toContain('No matches')
  fireEvent.change(input, { target: { value: '' } })
  expect(ui.getByRole('status').textContent).toBe('')
  expect(ui.getByRole('button', { name: 'Next match' }).hasAttribute('disabled')).toBe(true)
})
