import { act, cleanup, fireEvent, render, screen, waitFor, within } from '@testing-library/react'
import { afterEach, describe, expect, it, vi } from 'vitest'
import { SlicerController } from '../src/xlsx/pivots/slicers/controller'
import { SlicerLayer } from '../src/components/xlsx/pivot/SlicerLayer'
import { PX_PER_PT } from '../src/xlsx/pivots/buttons'
import { slicerLayout } from '../src/xlsx/pivots/slicers/paint'
import { focusRing } from '../src/components/ui/kit'
import InteractiveSheetDoc from '../src/components/xlsx/InteractiveSheetDoc'
import { OfficePackage } from '../src/core/zip'
import { parseXlsx } from '../src/xlsx/parse'
import { readFileSync } from 'node:fs'
import type { SlicerModel } from '../src/xlsx/pivots/slicers/model'
import type { ScrollWindow } from '../src/xlsx/view/contracts'

function cellText(container: HTMLElement, row: number, col: number): string | undefined {
  return container.querySelector(`[role=row][aria-rowindex="${row + 2}"]`)?.querySelector(`[role=gridcell][aria-colindex="${col + 2}"]`)?.textContent ?? undefined
}

const model: SlicerModel = {
  name: 'Slicer_Product', cacheName: 'Slicer_Product', cacheId: 1, sourceFieldIndex: 2, revision: 0, allItemIds: [0, 1, 2], selectedItemIds: [0, 1, 2],
  caption: 'Product', showCaption: true, columnCount: 1, rowHeightEmu: 209550, style: 'SlicerStyleLight1', startItem: 0,
  items: [{ id: 0, label: 'Apples', selected: true, noData: false }, { id: 1, label: 'Bananas', selected: true, noData: false }, { id: 2, label: 'Cherries', selected: true, noData: true }],
  drives: [{ pivotTable: 'Pivot1' }],
}
const window: ScrollWindow = { logicalOrigin: { x: 0, y: 0 }, physicalPosition: { x: 0, y: 0 }, physicalExtent: { width: 500, height: 500 }, zoom: 1, deviceScale: 1 }
const box = { x: 0, y: 0, width: 140, height: 140 }
afterEach(cleanup)

describe('interactive slicer layer', () => {
  it('exposes selected/no-data state, keeps the grid as the only tab stop, and refuses unmeasured modifiers', () => {
    const announce = vi.fn(), apply = vi.fn(async () => ({ kind: 'committed' as const, revision: 1 }))
    const controller = new SlicerController([model], { apply, announce })
    render(<SlicerLayer model={model} box={box} window={window} viewport={{ width: 400, height: 300 }} controller={controller} />)
    const apples = screen.getByRole('button', { name: 'Apples, selected' })
    expect(apples.getAttribute('tabindex')).toBe('-1')
    expect(screen.getByRole('button', { name: 'Cherries, selected, no data' })).toBeTruthy()
    fireEvent.click(apples, { metaKey: true })
    expect(apply).not.toHaveBeenCalled()
    expect(announce).toHaveBeenCalled()
    expect(screen.getByRole('button', { name: 'Multi-Select unavailable' }).getAttribute('aria-pressed')).toBe('false')
  })

  it('draws the header buttons with the slicer border, the item radius and the focus ring, over the paper (S3-R2)', () => {
    const restricted = { ...model, allItemIds: [0, 1, 2, 3] }
    const controller = new SlicerController([restricted], { apply: vi.fn(), announce: vi.fn() })
    render(<SlicerLayer model={restricted} box={box} window={window} viewport={{ width: 400, height: 300 }} controller={controller} />)
    for (const name of ['Multi-Select unavailable', 'Clear Filter']) {
      const button = screen.getByRole('button', { name })
      expect(button.style.border, name).toBe('1px solid rgb(138, 136, 134)')
      expect(button.style.borderRadius, name).toBe('var(--ov-radius-item)')
      expect(button.style.background, name).toContain('rgb(243, 242, 241)')
      expect(button.className, name).toBe(focusRing)
      expect(button.getAttribute('style'), name).not.toMatch(/--ov-color-(?!icon)|var\(--ov-color/)
    }
  })

  it('gives every item button an inside focus ring on the paper ring colour and keeps its workbook-drawn border and fill', () => {
    const controller = new SlicerController([model], { apply: vi.fn(), announce: vi.fn() })
    render(<SlicerLayer model={model} box={box} window={window} viewport={{ width: 400, height: 300 }} controller={controller} />)
    const items = [...document.querySelectorAll<HTMLButtonElement>('[data-slicer-item]')]
    expect(items).toHaveLength(3)
    for (const item of items) {
      const classes = item.className.split(' ')
      expect(classes).toContain('ov:focus-visible:-outline-offset-2')
      expect(classes).not.toContain('ov:focus-visible:outline-offset-2')
      expect(classes).toEqual(expect.arrayContaining(focusRing.split(' ').filter(name => !name.endsWith('outline-offset-2'))))
      expect(item.style.borderRadius).toBe('3px')
    }
    expect((document.querySelector('[data-officeview-ui="slicer-layer"]') as HTMLElement).style.getPropertyValue('--ov-color-ring')).toBe('#71717a')
  })

  it('maps Arrow navigation and Enter to the measured single-item action, and Escape restores the grid focus', async () => {
    const apply = vi.fn(async (_model: SlicerModel, _action: { kind: string; selectedItemIds?: readonly number[] }, _signal: AbortSignal) => ({ kind: 'committed' as const, revision: 1 }))
    const controller = new SlicerController([model], { apply, announce: vi.fn() })
    const invoker = document.createElement('div'); invoker.tabIndex = 0; document.body.append(invoker); invoker.focus()
    render(<SlicerLayer model={model} box={box} window={window} viewport={{ width: 400, height: 300 }} controller={controller} invoker={invoker} />)
    const apples = screen.getByRole('button', { name: 'Apples, selected' })
    apples.focus()
    fireEvent.keyDown(apples, { key: 'ArrowDown' })
    expect(document.activeElement).toBe(screen.getByRole('button', { name: 'Bananas, selected' }))
    await act(async () => { fireEvent.keyDown(document.activeElement!, { key: 'Enter' }); await Promise.resolve() })
    expect(apply.mock.calls[0]?.[0].name).toBe('Slicer_Product')
    expect(apply.mock.calls[0]?.[1]).toEqual({ kind: 'selection', selectedItemIds: [1] })
    fireEvent.keyDown(document.activeElement!, { key: 'Escape' })
    expect(document.activeElement).toBe(invoker)
    invoker.remove()
  })

  it('keeps selection only after a committed reply and the measured Clear Filter restores All', async () => {
    const apply = vi.fn(async (_model: SlicerModel, action: { kind: string }) => ({ kind: 'committed' as const, revision: action.kind === 'clear' ? 2 : 1 }))
    const controller = new SlicerController([model], { apply, announce: vi.fn() })
    render(<SlicerLayer model={model} box={box} window={window} viewport={{ width: 400, height: 300 }} controller={controller} />)
    fireEvent.click(screen.getByRole('button', { name: 'Bananas, selected' }))
    await waitFor(() => expect(screen.getByRole('button', { name: 'Apples, not selected' }).getAttribute('aria-pressed')).toBe('false'))
    fireEvent.click(screen.getByRole('button', { name: 'Clear Filter' }))
    await waitFor(() => expect(screen.getByRole('button', { name: 'Apples, selected' }).getAttribute('aria-pressed')).toBe('true'))
  })

  it('covers the painted items at 200% zoom without double scaling', () => {
    const controller = new SlicerController([model], { apply: vi.fn(), announce: vi.fn() })
    const zoomed: ScrollWindow = { ...window, zoom: 2 }
    render(<SlicerLayer model={model} box={box} window={zoomed} viewport={{ width: 800, height: 600 }} controller={controller} />)
    // the layout is worksheet-logical; the viewport applies zoom exactly once
    const logical = slicerLayout(model, box, PX_PER_PT).items[0]!
    const apples = screen.getByRole('button', { name: 'Apples, selected' }) as HTMLElement
    expect(parseFloat(apples.style.left)).toBeCloseTo(2 * logical.rect.x, 5)
    expect(parseFloat(apples.style.width)).toBeCloseTo(2 * logical.rect.width, 5)
  })

  it('hides body controls scrolled under a frozen strip instead of covering pinned cells', () => {
    const controller = new SlicerController([model], { apply: vi.fn(), announce: vi.fn() })
    const scrolledBox = { x: 0, y: 100, width: 140, height: 140 }
    const first = slicerLayout(model, scrolledBox, PX_PER_PT).items[0]!
    const edge = (first.rect.y - scrolledBox.y) + first.rect.height / 2
    const frozenWindow: ScrollWindow = { ...window, logicalOrigin: { x: 0, y: scrolledBox.y }, frozen: { rows: 1, cols: 0, left: 0, top: edge } }
    render(<SlicerLayer model={model} box={scrolledBox} window={frozenWindow} viewport={{ width: 400, height: 300 }} controller={controller} />)
    const buttons = screen.getAllByRole('button', { name: /selected|not selected/ }) as HTMLElement[]
    expect(buttons.length).toBeGreaterThan(0)
    for (const button of buttons) expect(parseFloat(button.style.top)).toBeGreaterThanOrEqual(edge - 1e-6)
  })

  it('heals a slicer selection after its pivot is reset to the saved view', async () => {
    const doc = await parseXlsx(await OfficePackage.load(new Uint8Array(readFileSync(`${__dirname}/fixtures/xlsx-pivots/controls/controls-seed.xlsx`))))
    const ui = render(<InteractiveSheetDoc doc={doc} />)
    const group = await ui.findByRole('group', { name: /Product slicer/i })
    fireEvent.click(within(group).getByRole('button', { name: 'Apples, selected' }))
    await waitFor(() => expect(within(group).getByRole('button', { name: 'Bananas, not selected' })).toBeTruthy())
    // reset the pivot through its field menu
    let reset = false
    for (const button of ui.container.querySelectorAll<HTMLButtonElement>('button[data-officeview-ui="pivot-button"]')) {
      fireEvent.click(button)
      const menu = await ui.findByRole('dialog').catch(() => null)
      const resetButton = menu && within(menu).queryByRole('button', { name: 'Reset to saved view' })
      if (resetButton) { fireEvent.click(resetButton); reset = true; break }
      const cancelButton = menu && within(menu).queryByRole('button', { name: 'Cancel' })
      if (cancelButton) fireEvent.click(cancelButton)
    }
    expect(reset).toBe(true)
    // the pivot is restored while the slicer model still holds Apples only
    await waitFor(() => expect(cellText(ui.container, 7, 4)).toContain('150'))
    fireEvent.click(within(group).getByRole('button', { name: 'Clear Filter' }))
    await waitFor(() => expect(within(group).getByRole('button', { name: 'Apples, selected' }).getAttribute('aria-pressed')).toBe('true'))
    ui.unmount()
  }, 60_000)

  it('offers Clear Filter while hidden cache items stay unselected', async () => {
    const apply = vi.fn(async () => ({ kind: 'committed' as const, revision: 1 }))
    const restricted = {
      ...model,
      items: [{ id: 0, label: 'Apples', selected: true, noData: false }],
      allItemIds: [0, 1],
      selectedItemIds: [0],
    }
    const controller = new SlicerController([restricted], { apply, announce: vi.fn() })
    render(<SlicerLayer model={restricted} box={box} window={window} viewport={{ width: 400, height: 300 }} controller={controller} />)
    const clear = screen.getByRole('button', { name: 'Clear Filter' })
    expect(clear.hasAttribute('disabled')).toBe(false)
    fireEvent.click(clear)
    await waitFor(() => expect(apply).toHaveBeenCalledWith(expect.objectContaining({ name: 'Slicer_Product' }), { kind: 'clear' }, expect.anything()))
  })

  it('hides the header buttons when the caption is absent so first-row items stay clickable', () => {
    const captionless = { ...model, showCaption: false }
    const controller = new SlicerController([captionless], { apply: vi.fn(), announce: vi.fn() })
    render(<SlicerLayer model={captionless} box={box} window={window} viewport={{ width: 400, height: 300 }} controller={controller} />)
    // Items still render, but the header chrome (Excel's Display-header toggle) is gone.
    expect(screen.getByRole('button', { name: 'Apples, selected' })).toBeTruthy()
    expect(screen.queryByRole('button', { name: 'Multi-Select unavailable' })).toBeNull()
    expect(screen.queryByRole('button', { name: 'Clear Filter' })).toBeNull()
  })

  it('refuses a slicer change while its pivot field carries a label filter (PR #60 review 4485866932)', async () => {
    const doc = await parseXlsx(await OfficePackage.load(new Uint8Array(readFileSync(`${__dirname}/fixtures/xlsx-pivots/controls/controls-seed.xlsx`))))
    const sheet = doc.sheets.find(candidate => candidate.pivotTables?.length)!
    const def = sheet.pivotTables!.find(table => table.name === '樞紐分析表1') ?? sheet.pivotTables![0]!
    // The Product field is the column field (index 2). A label filter that
    // keeps every item still overlaps the slicer: the items delta preserves
    // filters, so clearing would report success while the pivot stays restricted.
    // captionNotEqual to an impossible value opens cleanly (no faithful mismatch).
    def.filters = [{ fld: 2, type: 'captionNotEqual', evalOrder: 0, id: 1,
      autoFilter: { columns: [{ colId: 0, hiddenButton: false, showButton: true,
        customFilters: { and: false, filters: [{ operator: 'notEqual', val: '___NO_SUCH___' }] } }] } }]
    const ui = render(<InteractiveSheetDoc doc={doc} />)
    const group = await ui.findByRole('group', { name: /Product slicer/i })
    fireEvent.click(within(group).getByRole('button', { name: 'Apples, selected' }))
    await waitFor(() => expect(ui.container.querySelector('[data-officeview-ui="viewer-status"]')?.textContent ?? '').toMatch(/overlapping filter/i))
    ui.unmount()
  }, 60_000)

  it('flags a page-axis slicer field with a specific selection as conflicting (PR #60 review 4486449655)', async () => {
    const { slicerPageSelectionConflicts } = await import('../src/components/xlsx/pivot/pivotClient')
    // A slicer items delta preserves the field's report-filter selection, so a
    // selection action on a page field holding a specific item must refuse (clear reconciles).
    expect(slicerPageSelectionConflicts({ axis: 'page', page: [0] })).toBe(true)
    expect(slicerPageSelectionConflicts({ axis: 'page', page: 'all' })).toBe(false)
    expect(slicerPageSelectionConflicts({ axis: 'col', page: undefined })).toBe(false)
    expect(slicerPageSelectionConflicts(undefined)).toBe(false)
  })
})
