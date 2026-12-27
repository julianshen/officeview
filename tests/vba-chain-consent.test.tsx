import { afterEach, expect, it, vi } from 'vitest'
import { act, cleanup, fireEvent, render } from '@testing-library/react'
import MacroSheet from '../src/components/xlsx/MacroSheet'
import { OfficePackage } from '../src/core/zip'
import { projectReader } from '../src/core/vba/access'
import { parseXlsx } from '../src/xlsx/parse'
import { dispatchOnce } from '../src/worker/vba/host'
import { Wire } from '../src/worker/vba/wire'
import { buildVbaCase, VBA_CASES } from './helpers/vba-cases'

// Simulate late transport replies only. Browser cases cover trusted clicks.
vi.mock('../src/worker/vba/host', () => ({ dispatchOnce: vi.fn() }))
afterEach(() => { cleanup(); vi.resetAllMocks() })

it.each(['navigate', 'cancel', 'unmount'])('drops a late chain result after %s', async interrupt => {
  const item = VBA_CASES.find(c => c.id === 'F13-ordinary')!
  const doc = await parseXlsx(await OfficePackage.load(await buildVbaCase(item)))
  let reply!: (value: Wire) => void
  const late = new Promise<Wire>(resolve => { reply = resolve })
  vi.mocked(dispatchOnce).mockReturnValue(late)
  const ui = render(<MacroSheet doc={doc} read={projectReader(doc)!} title="Invoice.xlsm">
    {(model, move) => <>
      <button onClick={() => move(0, 1, 4)}>Select total</button>
      <button onClick={() => move(0, 1, 0)}>Select units</button>
      <span>Amount {model.sheets[0].rows[1].cells[4].value}</span>
    </>}
  </MacroSheet>)
  const click = (label: string) => fireEvent.click(ui.getByRole('button', { name: label }))
  click('Select total')
  click('Choose a macro')
  fireEvent.click(await ui.findByRole('button', { name: 'Review formula chain' }))
  expect(ui.getByText(/C2, D2, E2/)).toBeTruthy()
  expect(ui.getByText(/Book.AddFee/)).toBeTruthy()
  click('Select units')
  expect(ui.queryByText('Calculate chain once')).toBeNull()
  click('Select total')
  click('Review formula chain')
  expect(dispatchOnce).not.toHaveBeenCalled()
  click('Calculate chain once')
  expect(dispatchOnce).toHaveBeenCalledTimes(1)
  const signal = vi.mocked(dispatchOnce).mock.calls[0][3]
  expect(signal.aborted).toBe(false)
  if (interrupt === 'unmount') ui.unmount()
  else click(interrupt === 'navigate' ? 'Select units' : 'Cancel')
  expect(signal.aborted).toBe(true)
  const output = new Wire(new Uint8Array(64))
  output.write(3)
  for (const n of [120, 12, 132]) output.scalar(n)
  output.finish()
  await act(async () => { reply(new Wire(output.bytes, true)); await late })
  expect(ui.queryByText('Reset to saved values')).toBeNull()
  expect(ui.queryByText('Calculate chain once')).toBeNull()
  if (interrupt !== 'unmount') expect(ui.getByText('Amount -1')).toBeTruthy()
})
