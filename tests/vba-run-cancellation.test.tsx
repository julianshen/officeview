import { afterEach, describe, expect, it, vi } from 'vitest'
import { act, cleanup, fireEvent, render, type RenderResult } from '@testing-library/react'
import MacroSheet from '../src/components/xlsx/MacroSheet'
import { OfficePackage } from '../src/core/zip'
import { projectReader } from '../src/core/vba/access'
import { parseXlsx } from '../src/xlsx/parse'
import { WorkbookSnapshot } from '../src/xlsx/vba/overlay'
import { dispatchOnce } from '../src/worker/vba/host'
import { BATCH, DEPENDENT, Wire, type Value } from '../src/worker/vba/wire'
import { businessWorkbook } from './helpers/vba-workbook'

// Simulate late transport replies only. Browser cases cover trusted clicks.
vi.mock('../src/worker/vba/host', () => ({ dispatchOnce: vi.fn() }))
afterEach(() => { cleanup(); vi.restoreAllMocks(); vi.resetAllMocks() })

function deferred<T>() {
  let resolve!: (value: T) => void
  let reject!: (reason: unknown) => void
  const promise = new Promise<T>((done, fail) => { resolve = done; reject = fail })
  return { promise, resolve, reject }
}

function reply(result: Value, changes: [number, number, number, Value][], messages: string[] = [], filter?: number[]) {
  const w = new Wire(new Uint8Array(1024))
  for (const m of messages) { w.write(1); w.string(m, 1024) }
  w.write(0)
  w.scalar(result)
  w.write(changes.length)
  for (const [s, r, c, v] of changes) { w.write(s); w.write(r); w.write(c); w.scalar(v) }
  if (filter) { w.write(1); for (const n of filter) w.write(n) }
  w.finish()
  return new Wire(w.bytes, true)
}

async function mount(batch: boolean | 'filtered' = false) {
  const doc = await parseXlsx(await OfficePackage.load(await businessWorkbook()))
  if (batch) {
    const cells = doc.sheets[0].rows[0].cells
    if (batch === 'filtered') doc.sheets[1].rows[0].cells[1].formula = 'SUBTOTAL(109,Data!A2:A2)'
    cells[1].formula = batch === 'filtered' ? 'SUBTOTAL(109,A2:A2)' : 'A1*2'
    cells.push({ ...cells[1], col: 2, formula: 'A1+3' })
  }
  return render(<MacroSheet doc={doc} read={projectReader(doc)!} title="Budget.xlsm">
    {(model, move) => <>
      <button onClick={() => move(0, 0, 0)}>Select A1</button>
      <button onClick={() => move(0, 0, 0, { rows: { kind: 'intervals', intervals: [{ r0: 0, r1: 0 }] },
        cols: [{ c0: 0, c1: 1 }] })}>Extend A1</button>
      <button onClick={() => move(0, 0, 1)}>Select B1</button>
      <button onClick={() => move(1, 0, 0)}>Select Orders</button>
      {batch === 'filtered' && <>
        <button onClick={() => move(1, 0, 1)}>Select dashboard</button>
        <span data-testid="dashboard">{String(model.sheets[1].rows[0].cells[1].value)}</span>
      </>}
      <span data-testid="cells">
        A1={String(model.sheets[0].rows[0].cells[0].value)} B1={String(model.sheets[0].rows[0].cells[1].value)}
      </span>
    </>}
  </MacroSheet>)
}

function chooseOption(ui: RenderResult, label: string) {
  const select = ui.getByRole('combobox')
  if (!(select instanceof HTMLSelectElement)) throw new Error('Missing procedure list')
  const option = [...select.options].find(o => o.textContent === label)
  if (!option) throw new Error('Missing procedure option ' + label)
  fireEvent.change(select, { target: { value: option.value } })
}

async function startRun(ui: RenderResult, kind: 'sub' | 'udf', proc = kind === 'sub' ? 'Book.Total' : 'Book.Tax') {
  if (kind === 'udf') fireEvent.click(ui.getByRole('button', { name: 'Select B1' }))
  if (ui.queryByRole('button', { name: 'Choose a macro' })) {
    fireEvent.click(ui.getByRole('button', { name: 'Choose a macro' }))
    await ui.findByRole('combobox')
  }
  chooseOption(ui, proc)
  const confirm = kind === 'sub' ? 'Run once' : 'Calculate this cell once'
  fireEvent.click(ui.getByRole('button', { name: confirm }))
}

const settle = () => act(async () => { await Promise.resolve() })

describe('single-cell UDF and Sub late-reply cancellation', () => {
  it.each<[kind: 'sub' | 'udf', interrupt: 'cancel' | 'navigate' | 'extend' | 'switch-sheet' | 'unmount']>([
    ['sub', 'cancel'],
    ['sub', 'navigate'],
    ['sub', 'extend'],
    ['sub', 'switch-sheet'],
    ['sub', 'unmount'],
    ['udf', 'cancel'],
    ['udf', 'navigate'],
    ['udf', 'switch-sheet'],
    ['udf', 'unmount'],
  ])('drops a late %s result after %s', async (kind, interrupt) => {
    const late = deferred<Wire>()
    vi.mocked(dispatchOnce).mockReturnValueOnce(late.promise)
    const ui = await mount()
    if (interrupt === 'extend') fireEvent.click(ui.getByRole('button', { name: 'Select A1' }))
    await startRun(ui, kind)
    expect(dispatchOnce).toHaveBeenCalledTimes(1)
    const signal = vi.mocked(dispatchOnce).mock.calls[0][3]
    expect(signal.aborted).toBe(false)

    if (interrupt === 'unmount') ui.unmount()
    else if (interrupt === 'cancel') fireEvent.click(ui.getByRole('button', { name: 'Cancel' }))
    else if (interrupt === 'extend') fireEvent.click(ui.getByRole('button', { name: 'Extend A1' }))
    else if (interrupt === 'navigate') fireEvent.click(ui.getByRole('button', { name: kind === 'udf' ? 'Select A1' : 'Select B1' }))
    else fireEvent.click(ui.getByRole('button', { name: 'Select Orders' }))

    expect(signal.aborted).toBe(true)
    const expectedStatus = interrupt === 'cancel' ? 'Cancelled.' : 'Cancelled after navigation.'
    if (interrupt !== 'unmount') expect(ui.getByRole('status').textContent).toBe(expectedStatus)

    const accept = vi.spyOn(WorkbookSnapshot.prototype, 'accept')
    const wire = kind === 'sub' ? reply(null, [[0, 0, 0, 7]], ['stale notice']) : reply(15, [])
    await act(async () => { late.resolve(wire); await late.promise })
    expect(accept).not.toHaveBeenCalled()

    expect(ui.queryByRole('button', { name: 'Reset to saved values' })).toBeNull()
    expect(ui.queryByRole('button', { name: 'Run once' })).toBeNull()
    expect(ui.queryByRole('button', { name: 'Calculate this cell once' })).toBeNull()
    expect(ui.queryByText(/Macro message: stale notice/)).toBeNull()
    if (interrupt !== 'unmount') {
      expect(ui.getByTestId('cells').textContent).toBe('A1=5 B1=10')
      expect(ui.getByRole('status').textContent).toBe(expectedStatus)
    }
  })

  it.each<[kind: 'sub' | 'udf', interrupt: 'cancel' | 'navigate']>([
    ['sub', 'cancel'],
    ['sub', 'navigate'],
    ['udf', 'cancel'],
    ['udf', 'navigate'],
  ])('ignores a late %s rejection after %s and allows a fresh run', async (kind, interrupt) => {
    const stale = deferred<Wire>(), fresh = deferred<Wire>()
    vi.mocked(dispatchOnce).mockReturnValueOnce(stale.promise).mockReturnValueOnce(fresh.promise)
    const ui = await mount()
    await startRun(ui, kind)
    const firstSignal = vi.mocked(dispatchOnce).mock.calls[0][3]

    if (interrupt === 'cancel') fireEvent.click(ui.getByRole('button', { name: 'Cancel' }))
    else fireEvent.click(ui.getByRole('button', { name: kind === 'udf' ? 'Select A1' : 'Select B1' }))
    expect(firstSignal.aborted).toBe(true)
    const statusAfterInterrupt = ui.getByRole('status').textContent

    stale.reject(new Error('MacroRuntimeError (division by zero)'))
    await settle()
    expect(ui.getByRole('status').textContent).toBe(statusAfterInterrupt)
    expect(ui.getByTestId('cells').textContent).toBe('A1=5 B1=10')

    await startRun(ui, kind)
    expect(dispatchOnce).toHaveBeenCalledTimes(2)
    const nextWire = kind === 'sub' ? reply(null, [[0, 0, 0, 7]], ['fresh ok']) : reply(15, [])
    await act(async () => { fresh.resolve(nextWire); await fresh.promise })
    expect(ui.getByRole('status').textContent).toBe('Run complete.')
    expect(ui.getByTestId('cells').textContent).toBe(kind === 'sub' ? 'A1=7 B1=10' : 'A1=5 B1=15')
  })

  it.each<['sub' | 'udf']>([['sub'], ['udf']])(
    'aborts an in-flight %s, drops its late reply on reset of an existing overlay, and supports a fresh run',
    async kind => {
      const first = deferred<Wire>(), second = deferred<Wire>(), third = deferred<Wire>()
      vi.mocked(dispatchOnce)
        .mockReturnValueOnce(first.promise)
        .mockReturnValueOnce(second.promise)
        .mockReturnValueOnce(third.promise)
      const ui = await mount()

      // Establish an existing overlay from a completed Sub run.
      await startRun(ui, 'sub', 'Book.Total')
      await act(async () => { first.resolve(reply(null, [[0, 0, 0, 7]], ['initial run'])); await first.promise })
      expect(ui.getByTestId('cells').textContent).toBe('A1=7 B1=10')
      expect(ui.getByText('Macro message: initial run')).toBeTruthy()
      expect(ui.getByRole('button', { name: 'Reset to saved values' })).toBeTruthy()

      // Launch a second run (Sub or UDF) while the existing overlay is active.
      await startRun(ui, kind, kind === 'sub' ? 'Book.Clear' : 'Book.Tax')
      expect(dispatchOnce).toHaveBeenCalledTimes(2)
      const secondSignal = vi.mocked(dispatchOnce).mock.calls[1][3]
      expect(secondSignal.aborted).toBe(false)

      // Reset while the second run is still in flight.
      fireEvent.click(ui.getByRole('button', { name: 'Reset to saved values' }))
      expect(secondSignal.aborted).toBe(true)
      expect(ui.getByTestId('cells').textContent).toBe('A1=5 B1=10')
      expect(ui.queryByRole('button', { name: 'Reset to saved values' })).toBeNull()
      expect(ui.queryByText(/Macro message:/)).toBeNull()
      expect(ui.getByRole('status').textContent).toBe('Saved values restored.')

      // Late reply from the aborted second run must not reinstate or mutate the overlay.
      const staleWire = kind === 'sub' ? reply(null, [[0, 0, 0, 9]], ['stale second']) : reply(21, [])
      await act(async () => { second.resolve(staleWire); await second.promise })
      expect(ui.getByTestId('cells').textContent).toBe('A1=5 B1=10')
      expect(ui.queryByRole('button', { name: 'Reset to saved values' })).toBeNull()
      expect(ui.queryByText(/Macro message: stale second/)).toBeNull()
      expect(ui.getByRole('status').textContent).toBe('Saved values restored.')

      // A subsequent fresh run still succeeds cleanly with incremented run/overlay stamps.
      await startRun(ui, kind, kind === 'sub' ? 'Book.Total' : 'Book.Tax')
      expect(dispatchOnce).toHaveBeenCalledTimes(3)
      const secondStamp = vi.mocked(dispatchOnce).mock.calls[1][2]
      const thirdStamp = vi.mocked(dispatchOnce).mock.calls[2][2]
      expect(thirdStamp.run).toBeGreaterThan(secondStamp.run)
      expect(thirdStamp.overlay).toBeGreaterThan(secondStamp.overlay)
      const freshWire = kind === 'sub' ? reply(null, [[0, 0, 0, 7]]) : reply(15, [])
      await act(async () => { third.resolve(freshWire); await third.promise })
      expect(ui.getByTestId('cells').textContent).toBe(kind === 'sub' ? 'A1=7 B1=10' : 'A1=5 B1=15')
      expect(ui.getByRole('status').textContent).toBe('Run complete.')
    },
  )

  it.each<[kind: 'sub' | 'udf', interrupt: 'cancel' | 'navigate']>([
    ['sub', 'cancel'],
    ['sub', 'navigate'],
    ['udf', 'cancel'],
    ['udf', 'navigate'],
  ])('preserves an existing overlay when a second %s is interrupted by %s and drops its late reply', async (kind, interrupt) => {
    const first = deferred<Wire>(), second = deferred<Wire>()
    vi.mocked(dispatchOnce).mockReturnValueOnce(first.promise).mockReturnValueOnce(second.promise)
    const ui = await mount()

    await startRun(ui, 'sub', 'Book.Total')
    await act(async () => { first.resolve(reply(null, [[0, 0, 0, 7]])); await first.promise })
    expect(ui.getByTestId('cells').textContent).toBe('A1=7 B1=10')

    await startRun(ui, kind, kind === 'sub' ? 'Book.Clear' : 'Book.Tax')
    const secondSignal = vi.mocked(dispatchOnce).mock.calls[1][3]

    if (interrupt === 'cancel') fireEvent.click(ui.getByRole('button', { name: 'Cancel' }))
    else fireEvent.click(ui.getByRole('button', { name: kind === 'udf' ? 'Select A1' : 'Select B1' }))
    expect(secondSignal.aborted).toBe(true)

    const staleWire = kind === 'sub' ? reply(null, [[0, 0, 0, 9]], ['stale edit']) : reply(21, [])
    await act(async () => { second.resolve(staleWire); await second.promise })

    expect(ui.getByTestId('cells').textContent).toBe('A1=7 B1=10')
    expect(ui.queryByText(/Macro message: stale edit/)).toBeNull()
    expect(ui.getByRole('button', { name: 'Reset to saved values' })).toBeTruthy()

    fireEvent.click(ui.getByRole('button', { name: 'Reset to saved values' }))
    expect(ui.getByTestId('cells').textContent).toBe('A1=5 B1=10')
  })

  it.each<['resolve' | 'reject']>([['resolve'], ['reject']])(
    'does not let an earlier cancelled run overwrite a newer completed run when it settles late (%s)',
    async outcome => {
      const older = deferred<Wire>(), newer = deferred<Wire>()
      vi.mocked(dispatchOnce).mockReturnValueOnce(older.promise).mockReturnValueOnce(newer.promise)
      const ui = await mount()

      await startRun(ui, 'sub', 'Book.Total')
      fireEvent.click(ui.getByRole('button', { name: 'Cancel' }))
      expect(vi.mocked(dispatchOnce).mock.calls[0][3].aborted).toBe(true)

      await startRun(ui, 'sub', 'Book.Clear')
      await act(async () => { newer.resolve(reply(null, [[0, 0, 0, 9]], ['newer run'])); await newer.promise })
      expect(ui.getByTestId('cells').textContent).toBe('A1=9 B1=10')
      expect(ui.getByText('Macro message: newer run')).toBeTruthy()
      expect(ui.getByRole('status').textContent).toBe('Run complete.')

      if (outcome === 'resolve') {
        await act(async () => { older.resolve(reply(null, [[0, 0, 0, 7]], ['older run'])); await older.promise })
      } else {
        older.reject(new Error('MacroLimitError (work budget)'))
        await settle()
      }

      expect(ui.getByTestId('cells').textContent).toBe('A1=9 B1=10')
      expect(ui.getByText('Macro message: newer run')).toBeTruthy()
      expect(ui.queryByText(/Macro message: older run/)).toBeNull()
      expect(ui.getByRole('status').textContent).toBe('Run complete.')
    },
  )
})

describe('reviewed batch', () => {
  it.each(['navigate', 'cancel', 'reset'])('discards the entire late result after %s', async action => {
    const pending = deferred<Wire>()
    vi.mocked(dispatchOnce).mockResolvedValueOnce(reply(null, [[0, 0, 0, 7]])).mockReturnValueOnce(pending.promise)
    const ui = await mount(true)
    await startRun(ui, 'sub')
    await settle()
    const button = (name: string) => ui.getByRole('button', { name })
    fireEvent.change(ui.getByRole('textbox', { name: 'Dependent formulas on this sheet' }), { target: { value: 'B1:C1' } })
    fireEvent.click(button('Review batch'))
    expect(vi.mocked(dispatchOnce)).toHaveBeenCalledTimes(1)
    fireEvent.click(button('Recalculate once'))
    const [, , , signal, encode] = vi.mocked(dispatchOnce).mock.calls[1]
    const request = new Wire(new Uint8Array(4096))
    encode(request)
    request.finish()
    const r = new Wire(request.bytes, true)
    // Request kind, epoch, no modules, cell count, outputs and indexes.
    expect(Array.from({ length: 7 }, () => r.uint())).toEqual([BATCH, 0, 0, 2, 2, 0, 1])
    fireEvent.click(button(action === 'navigate' ? 'Select Orders' : action === 'cancel' ? 'Cancel' : 'Reset to saved values'))
    expect(signal.aborted).toBe(true)
    const w = new Wire(new Uint8Array(64))
    w.write(2); w.scalar(14); w.scalar(10); w.finish()
    await act(async () => { pending.resolve(new Wire(w.bytes, true)); await pending.promise })
    expect(ui.getByTestId('cells').textContent).toBe(action === 'reset' ? 'A1=5 B1=10' : 'A1=7 B1=10')
    expect(ui.queryByRole('button', { name: 'Recalculate once' })).toBeNull()
  })
})

describe('reviewed filtered formula', () => {
  it.each(['navigate', 'cancel', 'reset', 'return to source'])('discards late totals after %s', async action => {
    const pending = deferred<Wire>()
    vi.mocked(dispatchOnce).mockResolvedValueOnce(reply(null, [], [], [0, 0, 0, 1, 0, 0])).mockReturnValueOnce(pending.promise)
    const ui = await mount('filtered')
    await startRun(ui, 'sub')
    await settle()
    const button = (name: string) => ui.getByRole('button', { name })
    const remote = action === 'return to source'
    fireEvent.click(button(remote ? 'Select dashboard' : 'Select B1'))
    fireEvent.click(button('Review filtered formula'))
    if (remote) {
      expect(ui.container.textContent).toContain("Output 'Orders'!B1")
      expect(ui.container.textContent).toContain("Read-only inputs: 'Data'!A2")
    }
    expect(dispatchOnce).toHaveBeenCalledTimes(1)
    fireEvent.click(button('Recalculate once'))
    const [, , , signal, encode] = vi.mocked(dispatchOnce).mock.calls[1]
    const request = new Wire(new Uint8Array(4096))
    encode(request)
    request.finish()
    const r = new Wire(request.bytes, true)
    expect(Array.from({ length: 4 }, () => r.uint())).toEqual([DEPENDENT, 0, 0, 1])
    fireEvent.click(button(remote ? 'Select A1' : action === 'navigate' ? 'Select Orders' :
      action === 'cancel' ? 'Cancel' : 'Reset to saved values'))
    expect(signal.aborted).toBe(true)
    const w = new Wire(new Uint8Array(64))
    w.write(1); w.scalar(9); w.finish()
    await act(async () => { pending.resolve(new Wire(w.bytes, true)); await pending.promise })
    expect(ui.getByTestId('cells').textContent).toBe('A1=5 B1=10')
    expect(ui.queryByRole('button', { name: 'Recalculate once' })).toBeNull()
    expect(ui.getByTestId('dashboard').textContent).toBe('11')
    expect(!!ui.queryByRole('button', { name: 'Clear filter' })).toBe(action !== 'reset')
  })
})
