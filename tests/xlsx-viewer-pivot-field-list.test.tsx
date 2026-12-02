// @vitest-environment jsdom
import { afterEach, describe, expect, it, vi } from 'vitest'
import { cleanup, fireEvent, render, screen } from '@testing-library/react'
import { PivotFieldList } from '../src/components/xlsx/pivot/PivotFieldList'
import { checkboxCls, dialogFooterCls, panelCls } from '../src/components/ui/kit'
import type { PivotMenuModel } from '../src/components/xlsx/pivot/pivotClient'

afterEach(cleanup)

const model: PivotMenuModel = {
  name: 'Sales', rows: [0], cols: [], pages: [], valuesCaption: 'Values', nextFilterId: 1,
  fields: [
    { index: 0, sourceOrder: 0, name: 'Region', axis: 'row', items: [], sort: 'manual', filters: [], values: 'text', expandable: false, defaultDataFn: 'count', permissions: { dragToRow: true, dragToCol: true, dragToPage: true, dragToData: true, dragOff: true } },
    { index: 1, sourceOrder: 1, name: 'Sales', axis: 'none', items: [], sort: 'manual', filters: [], values: 'number', expandable: false, defaultDataFn: 'sum', permissions: { dragToRow: true, dragToCol: true, dragToPage: true, dragToData: true, dragOff: true } },
  ],
  data: [{ index: 0, field: 1, name: 'Sum of Sales', fn: 'sum', showAs: 'normal', baseField: -1, baseItem: 1048832 }],
}

describe('PivotFieldList', () => {
  it('searches fields, exposes keyboard/menu moves, drag targets and reset', () => {
    const onApply = vi.fn(), onClose = vi.fn()
    render(<PivotFieldList model={model} pivot={0} pivotCount={1} onApply={onApply} onClose={onClose} />)
    expect(document.activeElement).toBe(screen.getByRole('textbox', { name: 'Search fields' }))
    fireEvent.change(screen.getByRole('textbox', { name: 'Search fields' }), { target: { value: 'sales' } })
    expect(screen.queryByRole('checkbox', { name: 'Region' })).toBeNull()
    const actions = screen.getByRole('combobox', { name: 'Move Sales' })
    fireEvent.change(actions, { target: { value: 'row' } })
    expect(onApply).toHaveBeenCalledWith({ kind: 'moveField', field: 1, axis: 'row' })
    fireEvent.click(screen.getByRole('button', { name: 'Reset to saved view' }))
    expect(onApply).toHaveBeenCalledWith('reset')
  })

  it('uses a linear number of field lookup checks while rendering a large field list', () => {
    const count = 512
    let predicates = 0
    const fields = new Proxy(Array.from({ length: count }, (_, index) => ({
      ...model.fields[0]!, index, sourceOrder: index, name: `Field ${index}`, axis: 'none' as const,
    })), {
      get(target, property, receiver) {
        if (property === 'find') return (predicate: (value: (typeof target)[number], index: number, array: typeof target) => unknown) =>
          Array.prototype.find.call(target, (value: (typeof target)[number], index: number, array: typeof target) => {
            predicates++
            return predicate(value, index, array)
          })
        return Reflect.get(target, property, receiver)
      },
    })
    render(<PivotFieldList model={{ ...model, fields }} pivot={0} onApply={vi.fn()} onClose={vi.fn()} />)
    expect(predicates).toBeLessThanOrEqual(count * 4)
    expect(screen.getAllByRole('checkbox')).toHaveLength(200)
    expect(screen.getByRole('status').textContent).toContain('512 fields')
  })

  it('sorts the field list and reorders Values chips with their existing data-field identity', () => {
    const onApply = vi.fn()
    const sortedModel: PivotMenuModel = {
      ...model, fieldListSortAscending: true, rows: [0], cols: [-2],
      fields: [
        { ...model.fields[0]!, index: 0, sourceOrder: 0, name: 'Zulu', axis: 'none' },
        { ...model.fields[1]!, index: 1, sourceOrder: 1, name: 'Alpha', axis: 'none' },
      ],
      data: [
        { index: 0, field: 0, name: 'Sum of Zulu', fn: 'sum', showAs: 'normal', baseField: -1, baseItem: 1048832 },
        { index: 1, field: 1, name: 'Sum of Alpha', fn: 'sum', showAs: 'normal', baseField: -1, baseItem: 1048832 },
      ],
    }
    render(<PivotFieldList model={sortedModel} pivot={0} onApply={onApply} onClose={vi.fn()} />)
    expect(screen.getAllByRole('checkbox').map(node => node.getAttribute('aria-label'))).toEqual(['Alpha', 'Zulu'])
    const values = screen.getByRole('group', { name: 'Values' })
    const chips = values.querySelectorAll<HTMLElement>('[draggable="true"]')
    expect(chips).toHaveLength(2)
    const dataTransfer = { setData: vi.fn(), getData: vi.fn().mockReturnValue('0'), effectAllowed: 'move' }
    fireEvent.change(screen.getByRole('combobox', { name: 'Actions for Sum of Zulu' }), { target: { value: 'down' } })
    expect(onApply).toHaveBeenCalledWith({ kind: 'moveDataField', dataIndex: 0, toIndex: 1 })
    onApply.mockClear()
    fireEvent.dragStart(chips[0]!, { dataTransfer })
    fireEvent.drop(chips[1]!, { dataTransfer })
    expect(onApply).toHaveBeenCalledWith({ kind: 'moveDataField', dataIndex: 0, toIndex: 1 })

    onApply.mockClear()
    const columns = screen.getByRole('group', { name: 'Columns' })
    const marker = columns.querySelector<HTMLElement>('[draggable="true"]')!
    fireEvent.dragStart(marker, { dataTransfer })
    fireEvent.drop(screen.getByRole('group', { name: 'Rows' }), { dataTransfer })
    expect(onApply).toHaveBeenCalledWith({ kind: 'moveField', field: -2, axis: 'row', index: 1 })

    onApply.mockClear()
    const alpha = screen.getByRole('checkbox', { name: 'Alpha' }).parentElement!.parentElement!
    fireEvent.dragStart(alpha, { dataTransfer })
    fireEvent.drop(screen.getByRole('group', { name: 'Rows' }), { dataTransfer })
    expect(onApply).toHaveBeenCalledWith({ kind: 'moveField', field: 1, axis: 'row', index: 1 })

    onApply.mockClear()
    const rowChip = screen.getByRole('group', { name: 'Rows' }).querySelector<HTMLElement>('[draggable="true"]')!
    fireEvent.dragStart(rowChip, { dataTransfer })
    fireEvent.drop(screen.getByRole('group', { name: 'Columns' }), { dataTransfer })
    expect(onApply).toHaveBeenCalledWith({ kind: 'moveField', field: 0, axis: 'col', index: 1 })
  })

  it('offers the responsive bottom-sheet dialog and Escape close', () => {
    const original = window.matchMedia
    window.matchMedia = vi.fn().mockReturnValue({ matches: true, addEventListener: vi.fn(), removeEventListener: vi.fn() }) as unknown as typeof window.matchMedia
    const onClose = vi.fn()
    render(<PivotFieldList model={model} pivot={0} onApply={vi.fn()} onClose={onClose} />)
    const dialog = screen.getByRole('dialog', { name: 'PivotTable Fields' })
    expect(dialog.getAttribute('data-pivot-field-list')).toBe('bottom-sheet')
    // The 44 px coarse floor comes from the kit's classes (restyle stage 3), not an inline minimum.
    for (const node of dialog.querySelectorAll<HTMLElement>('button,input:not([type="checkbox"]),select')) {
      const name = node.getAttribute('aria-label') ?? node.textContent ?? ''
      expect(node.className.split(' '), name).toContain('ov:coarse:min-h-11')
      expect(node.className.split(' '), name).toContain('ov:coarse:min-w-11')
      expect(node.style.minHeight, name).toBe('')
      expect(node.style.minWidth, name).toBe('')
    }
    fireEvent.keyDown(dialog, { key: 'Escape' })
    expect(onClose).toHaveBeenCalledOnce()
    window.matchMedia = original
  })

  // Restyle stage 3 (Task 2): the field list is on the kit.
  describe('on the kit (restyle stage 3)', () => {
    const LONG = 'A field name that runs on for sixty characters to test trims'
    const kitModel: PivotMenuModel = {
      ...model, rows: [0], cols: [-2],
      fields: [{ ...model.fields[0]!, name: LONG }, model.fields[1]!],
    }
    const withMedia = (matches: boolean, run: () => void) => {
      const original = window.matchMedia
      window.matchMedia = vi.fn().mockReturnValue({ matches, addEventListener: vi.fn(), removeEventListener: vi.fn() }) as unknown as typeof window.matchMedia
      try { run() } finally { window.matchMedia = original }
    }
    const classes = (node: Element) => node.className.toString().split(' ')

    it('every select and text input has the 3:1 input border; field checkboxes are the kit checkbox in row labels', () => {
      render(<PivotFieldList model={kitModel} pivot={0} pivotCount={2} onApply={vi.fn()} onClose={vi.fn()} />)
      const region = screen.getByRole('region', { name: 'PivotTable Fields' })
      const controls = region.querySelectorAll<HTMLElement>('select,input:not([type="checkbox"])')
      const names = [...controls].map(node => node.getAttribute('aria-label'))
      for (const name of ['Choose pivot', 'Search fields', `Move ${LONG}`, 'Move Sales', `Actions for ${LONG}`, 'Actions for Values', 'Actions for Sum of Sales']) expect(names, name).toContain(name)
      for (const node of controls) {
        expect(classes(node), node.getAttribute('aria-label') ?? '').toContain('ov:border-input')
        expect(node.getAttribute('style') ?? '', node.getAttribute('aria-label') ?? '').toBe('')
      }
      expect(classes(screen.getByRole('combobox', { name: 'Choose pivot' }))).toContain('ov:w-full')
      for (const checkbox of screen.getAllByRole('checkbox')) {
        expect(checkbox.className).toBe(checkboxCls)
        const row = checkbox.closest('label')!
        expect(classes(row)).toContain('ov:coarse:min-h-11')
        expect(row.getAttribute('style')).toBeNull()
      }
    })

    it('the docked panel is the surface with a start border and no inline colours; buttons carry the kit', () => {
      withMedia(false, () => {
        render(<PivotFieldList model={kitModel} pivot={0} onApply={vi.fn()} onClose={vi.fn()} />)
        const region = screen.getByRole('region', { name: 'PivotTable Fields' })
        expect(region.getAttribute('data-pivot-field-list')).toBe('docked')
        expect(region.getAttribute('data-officeview-ui')).toBe('pivot-field-list')
        for (const cls of ['ov:bg-surface', 'ov:border-l', 'ov:border-border', 'ov:w-[300px]']) expect(classes(region), cls).toContain(cls)
        expect(region.getAttribute('style')).toBeNull()
        expect(region.querySelectorAll('[style]')).toHaveLength(0)
        expect(classes(screen.getByRole('heading', { name: 'PivotTable Fields' }))).toContain('ov:font-semibold')
        const close = screen.getByRole('button', { name: 'Close field list' })
        expect(classes(close)).toContain('ov:bg-transparent')
        expect(close.querySelector('svg[data-icon="x"]')).not.toBeNull()
        const reset = screen.getByRole('button', { name: 'Reset to saved view' }), done = screen.getByRole('button', { name: 'Close' })
        expect(reset.parentElement).toBe(done.parentElement)
        expect(Boolean(reset.compareDocumentPosition(done) & Node.DOCUMENT_POSITION_FOLLOWING)).toBe(true)
        expect(classes(reset)).toContain('ov:bg-transparent')
        expect(classes(done)).toContain('ov:border-border')
        expect(screen.getByRole('textbox', { name: 'Search fields' }).parentElement!.querySelector('svg[data-icon="search"]')).not.toBeNull()
      })
    })

    it('area zones have a section legend and a dashed body; chips are outline rows whose 60-character names truncate', () => {
      render(<PivotFieldList model={kitModel} pivot={0} onApply={vi.fn()} onClose={vi.fn()} />)
      expect(LONG).toHaveLength(60)
      for (const label of ['Filters', 'Columns', 'Rows', 'Values']) {
        const zone = screen.getByRole('group', { name: label })
        expect(classes(zone.querySelector('legend')!), label).toContain('ov:text-muted')
        expect(zone.querySelector('.ov\\:border-dashed'), label).not.toBeNull()
      }
      const rowChip = screen.getByRole('group', { name: 'Rows' }).querySelector<HTMLElement>('[draggable="true"]')!
      for (const cls of ['ov:border', 'ov:border-border', 'ov:min-h-(--ov-control-height)']) expect(classes(rowChip), cls).toContain(cls)
      expect(classes(rowChip)).not.toContain('ov:h-(--ov-control-height)')
      const chipName = [...rowChip.querySelectorAll('span')].find(span => span.textContent === LONG)!
      expect(classes(chipName)).toContain('ov:truncate')
      expect(chipName.getAttribute('title')).toBe(LONG)
      expect(classes(screen.getByRole('combobox', { name: `Actions for ${LONG}` }))).toContain('ov:max-w-[130px]')
      expect(classes(screen.getByRole('combobox', { name: `Move ${LONG}` }))).toContain('ov:max-w-[130px]')
      const fieldName = [...screen.getByRole('checkbox', { name: LONG }).closest('label')!.querySelectorAll('span')].find(span => span.textContent === LONG)!
      expect(classes(fieldName)).toContain('ov:truncate')
      expect(fieldName.getAttribute('title')).toBe(LONG)
    })

    it('the bottom sheet is the kit sheet over a scrim backdrop, with the dialog footer', () => {
      withMedia(true, () => {
        render(<PivotFieldList model={kitModel} pivot={0} onApply={vi.fn()} onClose={vi.fn()} />)
        const dialog = screen.getByRole('dialog', { name: 'PivotTable Fields' })
        for (const cls of panelCls('sheet').split(' ')) expect(classes(dialog), cls).toContain(cls)
        expect(dialog.getAttribute('style')).toBeNull()
        const backdrop = document.querySelector<HTMLElement>('[data-officeview-ui="pivot-field-list-backdrop"]')!
        expect(classes(backdrop)).toContain('ov:bg-scrim')
        expect(backdrop.getAttribute('style')).toBeNull()
        const footer = screen.getByRole('button', { name: 'Reset to saved view' }).parentElement!
        expect(footer.className).toBe(dialogFooterCls)
      })
    })
  })
})
