/**
 * A pivot page field's (report filter's) menu (plan Task 28, spec §6.7): (All), one item, or several items when
 * "Select multiple items" is on; clearing the field's filter; Reset to saved view. The same shell, lifetime and 44 px
 * targets as the field menu. Entries follow the session's verified kinds (`page`, `clearFilters`).
 */
import { useState, type ReactElement } from 'react'
import { checkboxCls, dialogFooterCls, footnoteCls, menuItemCls, radioCls, sectionLabelCls } from '../../ui/kit'
import { MENU_GROUP_CLS, MenuButton, MenuFooter, PivotMenuShell, usePivotMenuLifetime, type PivotMenuProps } from './PivotFieldMenu'

export function PivotPageMenu(props: PivotMenuProps): ReactElement {
  usePivotMenuLifetime(props)
  const { model, verified, onApply } = props
  const field = model.fields.find(entry => entry.index === props.field)
  // The effective selection (a saved multi-item filter is (All) with hidden items: the model lists the shown ones).
  const initial = field?.page ?? 'all'
  const [multiple, setMultiple] = useState(Boolean(field?.multiple) || (initial !== 'all' && initial.length > 1))
  const [selected, setSelected] = useState<'all' | number[]>(initial === 'all' ? 'all' : [...initial])
  if (!field) return <PivotMenuShell title="Pivot table" onClose={props.onClose}><p className={`${footnoteCls} ov:m-0 ov:px-2`}>This field is no longer a report filter.</p>
    <div className={`${dialogFooterCls} ov:mt-1`}><MenuButton variant="outline" onClick={props.onClose}>Close</MenuButton></div></PivotMenuShell>
  const isOn = (item: number) => selected !== 'all' && selected.includes(item)
  const toggle = (item: number, on: boolean) => setSelected(current => {
    const list = current === 'all' ? [] : current.filter(entry => entry !== item)
    return on ? [...list, item].sort((a, b) => a - b) : list
  })
  const text = (label: string) => <span className="ov:truncate ov:min-w-0 ov:flex-1">{label}</span>
  const empty = selected !== 'all' && selected.length === 0
  return <PivotMenuShell title={field.name} onClose={props.onClose}>
    {verified.has('page') && <fieldset className={MENU_GROUP_CLS}><legend className={sectionLabelCls}>Show</legend>
      <label className={menuItemCls}><input type="checkbox" className={checkboxCls} checked={multiple} aria-label="Select multiple items"
        onChange={event => { setMultiple(event.target.checked); if (!event.target.checked && selected !== 'all' && selected.length > 1) setSelected([selected[0]!]) }} />{text('Select multiple items')}</label>
      {multiple ? <>
        <label className={menuItemCls}><input type="checkbox" className={checkboxCls} aria-label="(All)" checked={selected === 'all'} onChange={event => setSelected(event.target.checked ? 'all' : [])} />{text('(All)')}</label>
        {field.items.map(item => <label key={item.index} className={menuItemCls}><input type="checkbox" className={checkboxCls} aria-label={item.label || '(blank)'} checked={selected === 'all' || isOn(item.index)}
          onChange={event => { if (selected === 'all') setSelected(field.items.map(entry => entry.index).filter(entry => entry !== item.index)); else toggle(item.index, event.target.checked) }} />{text(item.label || '(blank)')}</label>)}
      </> : <div role="radiogroup" aria-label={`${field.name} item`} className={MENU_GROUP_CLS}>
        <label className={menuItemCls}><input type="radio" className={radioCls} name={`pivot-page-${field.index}`} aria-label="(All)" checked={selected === 'all'} onChange={() => setSelected('all')} />{text('(All)')}</label>
        {field.items.map(item => <label key={item.index} className={menuItemCls}><input type="radio" className={radioCls} name={`pivot-page-${field.index}`} aria-label={item.label || '(blank)'} checked={isOn(item.index)} onChange={() => setSelected([item.index])} />{text(item.label || '(blank)')}</label>)}
      </div>}
      {empty && <p className={`${footnoteCls} ov:m-0 ov:px-2`}>Select at least one item.</p>}
    </fieldset>}
    {verified.has('clearFilters') && <MenuButton onClick={() => onApply({ kind: 'clearFilters', field: field.index })}>{`Clear filter from ${field.name}`}</MenuButton>}
    <MenuButton onClick={() => onApply('reset')}>Reset to saved view</MenuButton>
    {!model.disableFieldList && <MenuButton onClick={() => { props.onClose(); props.onShowFieldList?.() }}>Show field list</MenuButton>}
    <MenuFooter onCancel={props.onClose}>
      {verified.has('page') && <MenuButton variant="default" disabled={empty} onClick={() => unchanged(initial, selected) ? props.onClose() : onApply({ kind: 'page', field: field.index, selected })}>OK</MenuButton>}
    </MenuFooter>
  </PivotMenuShell>
}
/** An untouched OK is no change (PR #57 review): the same selection, whatever its order. */
function unchanged(initial: readonly number[] | 'all', selected: readonly number[] | 'all'): boolean {
  if (initial === 'all' || selected === 'all') return initial === selected
  return initial.length === selected.length && [...initial].sort((a, b) => a - b).every((item, k) => item === [...selected].sort((a, b) => a - b)[k])
}
