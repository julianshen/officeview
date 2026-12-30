// @vitest-environment jsdom
import { readFileSync } from 'node:fs'
import { cleanup, fireEvent, render, screen, waitFor } from '@testing-library/react'
import type { ReactElement } from 'react'
import { afterEach, describe, expect, it, vi } from 'vitest'
import InteractiveSheetDoc from '../src/components/xlsx/InteractiveSheetDoc'
import { PIVOT_APPLIED, PivotFieldList, pivotLoadNotice, pivotNotice, SlicerController, SlicerLayer, TimelineController, TimelineLayer } from '../src/components/xlsx/pivot/PivotButtonLayer'
import type { PivotMenuModel } from '../src/components/xlsx/pivot/pivotClient'
import { PivotFieldMenu } from '../src/components/xlsx/pivot/PivotFieldMenu'
import { PivotGroupDialog } from '../src/components/xlsx/pivot/PivotGroupDialog'
import { PivotPageMenu } from '../src/components/xlsx/pivot/PivotPageMenu'
import { PivotValueSettingsDialog } from '../src/components/xlsx/pivot/PivotValueSettingsDialog'
import type { SheetNotice } from '../src/components/xlsx/sheetWords'
import { OfficePackage } from '../src/core/zip'
import { marked } from '../src/debug/marked'
import { sheet } from '../src/i18n/en/sheet'
import { fmt } from '../src/i18n/fmt'
import de from '../src/i18n/locales/de'
import { TextContext } from '../src/i18n/react'
import { EN, say } from '../src/i18n/say'
import type { TextSource } from '../src/i18n/types'
import { parseXlsx } from '../src/xlsx/parse'
import type { PivotDeltaKind } from '../src/xlsx/pivots/session/delta'
import type { SlicerModel, TimelineModel } from '../src/xlsx/pivots/slicers/model'
import type { ScrollWindow } from '../src/xlsx/view/contracts'
import { unmarked } from './helpers/unmarked'
import { FIRST_PAINT_WAIT } from './helpers/viewer-timing'

afterEach(cleanup)
const MARKED: TextSource = { tag: 'qps', table: marked, f: fmt('en-US') }
const DE: TextSource = { tag: 'de', table: de, f: fmt('de') }
const within = (source: TextSource, ui: ReactElement) => <TextContext.Provider value={source}>{ui}</TextContext.Provider>
const said = (source: TextSource, notice: SheetNotice) => notice.line(say(source, sheet), source)

const free = { dragToRow: true, dragToCol: true, dragToPage: true, dragToData: true, dragOff: true }
const base = { sort: 'manual', filters: [], expandable: true, defaultDataFn: 'sum', permissions: free } as const
/** Names of the file are single letters, which the marks do not catch; a blank item is named by the viewer. */
const items = [{ index: 0, label: 'a', hidden: false }, { index: 1, label: '', hidden: false }]
const model: PivotMenuModel = {
  name: 'P', rows: [0, 1], cols: [-2], pages: [2], valuesCaption: 'V', nextFilterId: 1,
  fields: [
    { ...base, index: 0, sourceOrder: 0, name: 'R', axis: 'row', items, values: 'text', group: { kind: 'date', grouped: true, baseField: 0, bounds: { min: 45000, max: 45100 } } },
    { ...base, index: 1, sourceOrder: 1, name: 'D', axis: 'row', items, values: 'date' },
    { ...base, index: 2, sourceOrder: 2, name: 'F', axis: 'page', items, values: 'text', page: 'all' },
  ] as unknown as PivotMenuModel['fields'],
  data: [{ index: 0, field: 0, name: 'S', fn: 'sum', showAs: 'normal', baseField: -1, baseItem: 1048832 }, { index: 1, field: 1, name: 'T', fn: 'sum', showAs: 'normal', baseField: -1, baseItem: 1048832 }],
}
const ALL = new Set<PivotDeltaKind>(['sort', 'collapse', 'collapseField', 'collapseAll', 'filter', 'clearFilters', 'items', 'page', 'groupDate', 'groupNumber', 'ungroup', 'valueSettings'] as PivotDeltaKind[])
const menu = { owner: { documentId: 'd', sheetId: 's' } as never, model, verified: ALL, onApply: vi.fn(), onClose: vi.fn(), onNotice: vi.fn(), onShowFieldList: vi.fn() }

describe('pivot menus and dialogs show only text from messages', () => {
  it.each([
    ['field menu', <PivotFieldMenu key="a" {...menu} field={0} />],
    ['date field menu', <PivotFieldMenu key="b" {...menu} field={1} />],
    ['values menu', <PivotFieldMenu key="c" {...menu} field={-2} />],
    ['menu of a field that left', <PivotFieldMenu key="d" {...menu} field={9} />],
    ['page menu', <PivotPageMenu key="e" {...menu} field={2} />],
    ['page menu of a field that left', <PivotPageMenu key="f" {...menu} field={9} />],
    ['field list', <PivotFieldList key="g" model={model} pivot={0} pivotCount={2} verified={ALL} onApply={vi.fn()} onClose={vi.fn()} />],
    ['group dialog', <PivotGroupDialog key="h" field={model.fields[0]!} date1904={false} onApply={async () => false} onClose={vi.fn()} />],
  ])('%s', (_, ui) => {
    const { container } = render(within(MARKED, ui))
    // The placeholder of a date is its format, the same in every language.
    for (const input of container.querySelectorAll('[placeholder="YYYY-MM-DD"]')) input.removeAttribute('placeholder')
    expect(unmarked(container)).toEqual([])
    expect(container.querySelector('[lang="qps"]')).not.toBeNull()
  })

  it('value field settings, on both tabs and with an error', async () => {
    const { container } = render(within(MARKED, <PivotValueSettingsDialog model={{ ...model, data: [{ ...model.data[0]!, numFmtId: 170 }, model.data[1]!] }} dataIndex={0} onApply={async () => false} onClose={vi.fn()} />))
    // A format code and its sample read the same in every language.
    const own = () => { for (const option of container.querySelectorAll('option')) if (/[#0]|yyyy/.test(option.value) || /yyyy|\[Red\]|E\+/.test(option.textContent!)) option.textContent = option.textContent!.replace(/yyyy-mm-dd|\[Red\]|0\.00E\+00/g, ''); return unmarked(container) }
    expect(own()).toEqual([])
    fireEvent.click(container.querySelector('[data-tab="showAs"]')!)
    fireEvent.change(container.querySelector('[role=tabpanel] select')!, { target: { value: 'difference' } })
    expect(container.querySelector('#ov-pivot-base-item-search')).not.toBeNull()
    expect(own()).toEqual([])
    const buttons = container.querySelectorAll('button')
    fireEvent.click(buttons[buttons.length - 1]!)
    await waitFor(() => expect(container.querySelector('[role=alert]')?.textContent).toMatch(/^⟦The value field settings could not be applied\./))
  })

  it('rewords an open error when the language changes', async () => {
    const dialog = <PivotGroupDialog field={{ ...model.fields[0]!, group: { kind: 'number', grouped: false, baseField: 0, bounds: { min: 1, max: 9 } } } as never} date1904={false} onApply={vi.fn()} onClose={vi.fn()} />
    const ui = render(within(EN, dialog))
    fireEvent.change(screen.getByLabelText('By'), { target: { value: '0' } })
    fireEvent.click(screen.getByRole('button', { name: 'OK' }))
    await waitFor(() => expect(screen.getByRole('alert').textContent).toBe('By must be greater than zero.'))
    ui.rerender(within(DE, dialog))
    expect(screen.getByRole('alert').textContent).toBe('Das Intervall muss größer als null sein.')
  })
})

describe('slicers and timelines', () => {
  const window: ScrollWindow = { logicalOrigin: { x: 0, y: 0 }, physicalPosition: { x: 0, y: 0 }, physicalExtent: { width: 1000, height: 400 }, zoom: 1, deviceScale: 1 }
  const viewport = { width: 1000, height: 400 }
  it('names a slicer, its items and its buttons', () => {
    const slicer: SlicerModel = { name: 'S', cacheName: 'S', cacheId: 1, sourceFieldIndex: 2, revision: 0, allItemIds: [0, 1], selectedItemIds: [0], caption: 'P', showCaption: true, columnCount: 1, rowHeightEmu: 209550, style: 'SlicerStyleLight1', startItem: 0,
      items: [{ id: 0, label: 'a', selected: true, noData: false }, { id: 1, label: '', selected: false, noData: true }], drives: [{ pivotTable: 'P' }] }
    const { container } = render(within(MARKED, <SlicerLayer model={slicer} box={{ x: 0, y: 0, width: 200, height: 140 }} window={window} viewport={viewport} controller={new SlicerController([slicer], { apply: vi.fn(), announce: vi.fn() })} />))
    expect(unmarked(container)).toEqual([])
    expect([...container.querySelectorAll('button')]).toHaveLength(4)
  })
  it('names a timeline, its periods and its buttons, and words the range being chosen', () => {
    const timeline: TimelineModel = { name: 'T', cacheId: 1, drives: [{ pivotTable: 'P' }], caption: 'D', style: 'TimeSlicerStyleLight1', level: 'months', range: { start: Date.UTC(2024, 0, 1), end: Date.UTC(2025, 0, 1) }, show: { header: true, selectionLabel: true, timeLevel: true, scrollbar: true } }
    const announce = vi.fn()
    const { container } = render(within(MARKED, <TimelineLayer model={timeline} box={{ x: 0, y: 0, width: 900, height: 120 }} window={window} viewport={viewport} controller={new TimelineController([timeline], { apply: vi.fn(), announce })} />))
    const period = container.querySelector<HTMLElement>('[data-timeline-index="0"]')!
    expect(unmarked(container)).toEqual([])
    fireEvent.keyDown(period, { key: 'Enter' })
    expect(container.querySelector('[role=status]')!.textContent).toMatch(/^⟦Range starts at /)
    fireEvent.keyDown(period, { key: 'Escape' })
    expect(container.querySelector('[role=status]')!.textContent).toMatch(/^⟦Range canceled; /)
    fireEvent.pointerCancel(period)
    expect(announce).toHaveBeenCalledWith('Timeline drag has not been measured and is unavailable.')
    expect(unmarked(container)).toEqual([])
  })
})

describe('what the engine reports', () => {
  it.each([
    ['This change would overlap cell B2 on Data.', 'Durch diese Änderung würde die PivotTable andere Zellen überdecken.'],
    ["Pivot table P1 can't fit: #SPILL!. Cell B2 on Data is in the way.", 'Für die PivotTable P1 ist kein Platz: #SPILL!. Zelle B2 auf dem Blatt Data ist im Weg.'],
    ['The pivot operation exceeds the main-thread memory budget.', 'Für diese Änderung ist nicht genügend Arbeitsspeicher verfügbar.'],
    ['Not available: Pivot table P1 is shown as saved: its pivot cache is not in the file.', 'Nicht verfügbar: Diese PivotTable wird wie gespeichert angezeigt und kann nicht geändert werden.'],
    [`Pivot table P1 was refreshed from the workbook's data, as Excel does when it opens this file. ${PIVOT_APPLIED}`, 'Die PivotTable P1 wurde aus den Daten der Arbeitsmappe aktualisiert, wie es Excel beim Öffnen dieser Datei tut. PivotTable geändert. Nur in dieser Ansicht; die Datei bleibt unverändert.'],
    ['Enter a finite number.', 'Geben Sie eine Zahl ein.'],
    ['data field 3 does not exist', 'Diese PivotTable kann nicht geändert werden. (data field 3 does not exist)'],
  ])('%s', (message, german) => {
    const notice = pivotNotice(message)
    expect(said(EN, notice)).toBe(message)
    expect(said(DE, notice)).toBe(german)
  })
  it('lets a refusal wrap, and keeps a change that went through on one line', () => {
    expect(pivotNotice('This change would overlap cell B2 on Data.').failed).toBe(true)
    expect(pivotNotice(PIVOT_APPLIED).failed).toBeUndefined()
  })
  it('does not call what was left out while loading a failed change', () => {
    const message = 'Pivot table "P" has 2 conditional format(s); they are not shown.'
    expect(said(EN, pivotLoadNotice(message))).toBe(message)
    expect(said(DE, pivotLoadNotice(message))).toBe(say(DE, sheet)('sheet.notice', { detail: message }))
  })
})

it('a workbook with pivots has no English beside the sheet', async () => {
  const doc = await parseXlsx(await OfficePackage.load(new Uint8Array(readFileSync(`${__dirname}/fixtures/xlsx-pivots/controls/controls-seed.xlsx`))))
  const at = doc.sheets.findIndex((s) => s.pivotTables?.length)
  if (at > 0) doc.sheets.unshift(...doc.sheets.splice(at, 1))
  const { container } = render(within(MARKED, <InteractiveSheetDoc doc={doc} />))
  await waitFor(() => expect(container.querySelector('[data-officeview-ui="pivot-button"]')).not.toBeNull(), FIRST_PAINT_WAIT)
  const button = container.querySelector('[data-officeview-ui="pivot-button"]')!
  expect(button.getAttribute('aria-label')).toMatch(/^⟦/)
  const fields = [...container.querySelectorAll<HTMLButtonElement>('[data-officeview-ui="sheet-toolbar"] button')].find((b) => b.textContent!.includes('Pivot fields'))!
  expect(fields.textContent).toMatch(/^⟦Pivot fields/)
  fireEvent.click(fields)
  await waitFor(() => expect(container.querySelector('[data-pivot-field-list]') ?? container.querySelector('[role=status]')!.textContent!.match(/⟦Not available/)).toBeTruthy(), FIRST_PAINT_WAIT)
}, 30_000)
