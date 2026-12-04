/**
 * Task 8 fix round 1 (jsdom half; computed styles in
 * tests/browser/ui-control-polish.spec.ts): selects carry the drawn chevron
 * and room for it, a disabled primary drops the accent fill, dialog buttons
 * keep a gap, and dialog controls use the accent focus ring.
 */
import { describe, expect, it, vi } from 'vitest'
import { render } from '@testing-library/react'
import { CHECKBOX_CLS, CONTROL_BTN_CLS, CONTROL_CLS, CONTROL_PRIMARY_BTN_CLS, SELECT_CLS } from '../src/components/xlsx/controlUi'
import { SheetNavigator } from '../src/components/xlsx/SheetNavigator'
import { GridHeaders } from '../src/components/xlsx/GridHeaders'
import { GridSemantics } from '../src/components/xlsx/GridSemantics'
import { gridFixture } from './helpers/xlsx-grid-fixture'

const has = (cls: string, ...want: string[]) => want.filter(w => !cls.split(/\s+/).includes(w))
const FOCUS = ['ov:focus-visible:outline-2', 'ov:focus-visible:outline-solid', 'ov:focus-visible:outline-ring']

describe('sheet control polish classes', () => {
  it('selects draw a chevron and reserve room for it', () => {
    expect(has(SELECT_CLS, 'ov:select-chevron', 'ov:px-2', 'ov:pr-6', ...FOCUS)).toEqual([])
  })
  it('the disabled primary button has no accent fill', () => {
    expect(has(CONTROL_PRIMARY_BTN_CLS, 'ov:disabled:bg-hover', 'ov:disabled:text-muted', ...FOCUS)).toEqual([])
  })
  it('dialog buttons and checkboxes keep a gap; inputs use the accent ring', () => {
    expect(has(CONTROL_BTN_CLS, 'ov:mr-1', ...FOCUS)).toEqual([])
    expect(has(CONTROL_PRIMARY_BTN_CLS, 'ov:mr-1')).toEqual([])
    expect(has(CHECKBOX_CLS, 'ov:mr-2')).toEqual([])
    expect(has(CONTROL_CLS, ...FOCUS)).toEqual([])
  })
  it('the sheet navigator has no select left: Address space is a radio group in the More sheet actions menu', () => {
    const ui = render(<SheetNavigator activeSheetId="s1" documentId="d" activeCell="" space="display" onNavigate={vi.fn()} />)
    expect(ui.queryByRole('combobox', { name: 'Address space' })).toBeNull()
  })
  it('the sheet navigator name box keeps its aria-label without visible label text', () => {
    const ui = render(<SheetNavigator activeSheetId="s1" documentId="d" activeCell="" space="display" onNavigate={vi.fn()} />)
    expect(ui.getByLabelText('Go To cell', { selector: 'input' })).toBeTruthy()
    expect(ui.container.querySelector('label > span')).toBeNull()
  })
  it('desktop header actions are quiet unless active; the header is the hover group', () => {
    const p = gridFixture()
    const ui = render(<div role="grid"><GridHeaders projection={p.projection} window={p.window} viewport={p.viewport} columns={[0, 2]} selection={p.selection} sort={null} controlMode
      filter={{ range: { r0: 0, r1: 3, c0: 0, c1: 2, headerRows: 1, totalsRows: 0 }, columns: new Map([[0, { kind: 'number', op: 'gt', first: 0 }]]) }}
      onSelect={vi.fn()} onSelectAll={vi.fn()} onSortCycle={vi.fn()} onFilter={vi.fn()} onSortDialog={vi.fn()} /></div>)
    const cls = (name: string | RegExp) => ui.getByRole('button', { name }).className
    expect(ui.getByRole('columnheader', { name: /^Column C/ }).className).toContain('ov:group')
    for (const name of ['Cycle sort column C', /^Filter column C/, 'More sort options for C']) {
      expect(has(cls(name), 'ov:opacity-0', 'ov:group-hover:opacity-100', 'ov:group-focus-within:opacity-100', 'ov:focus-visible:opacity-100'), String(name)).toEqual([])
    }
    // Column A has an applied filter: its funnel is never quiet.
    expect(cls(/^Filter column A/)).not.toContain('ov:opacity-0')
  })
  it('the grid draws its focus ring on the ring token above its own layers (Ruling S5-C1)', () => {
    const ui = render(<GridSemantics {...gridFixture()} />)
    const grid = ui.container.querySelector<HTMLElement>('[role="grid"]')!
    expect(has(grid.className, 'ov:focus-visible:outline-none', "ov:focus-visible:after:content-['']", 'ov:focus-visible:after:absolute', 'ov:focus-visible:after:inset-0',
      'ov:focus-visible:after:z-4', 'ov:focus-visible:after:pointer-events-none', 'ov:focus-visible:after:border-2', 'ov:focus-visible:after:border-solid', 'ov:focus-visible:after:border-ring')).toEqual([])
    expect(grid.className).not.toMatch(/outline-offset/)
  })
})
