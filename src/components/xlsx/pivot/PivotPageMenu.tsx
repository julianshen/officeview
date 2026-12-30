/**
 * A pivot page field's (report filter's) menu (plan Task 28, spec §6.7): (All), one item, or several items when
 * "Select multiple items" is on; clearing the field's filter; Reset to saved view. The same shell, lifetime and 44 px
 * targets as the field menu. Entries follow the session's verified kinds (`page`, `clearFilters`).
 */
import { useState, type ReactElement } from 'react'
import { checkboxCls, dialogFooterCls, footnoteCls, menuItemCls, radioCls, sectionLabelCls } from '../../ui/kit'
import { usePivotText } from './usePivotText'
import { MENU_GROUP_CLS, MenuButton, MenuFooter, PivotMenuShell, usePivotMenuLifetime, type PivotMenuProps } from './PivotFieldMenu'

export function PivotPageMenu(props: PivotMenuProps): ReactElement {
  usePivotMenuLifetime(props)
  const { t, s, tag } = usePivotText()
  const { model, verified, onApply } = props
  const field = model.fields.find(entry => entry.index === props.field)
  // The effective selection (a saved multi-item filter is (All) with hidden items: the model lists the shown ones).
  const initial = field?.page ?? 'all'
  const [multiple, setMultiple] = useState(Boolean(field?.multiple) || (initial !== 'all' && initial.length > 1))
  const [selected, setSelected] = useState<'all' | number[]>(initial === 'all' ? 'all' : [...initial])
  if (!field) return <PivotMenuShell title={t('pivot.table')} own onClose={props.onClose}><p className={`${footnoteCls} ov:m-0 ov:px-2`}>{t('pivot.pageGone')}</p>
    <div className={`${dialogFooterCls} ov:mt-1`}><MenuButton variant="outline" onClick={props.onClose}>{s('sheet.close')}</MenuButton></div></PivotMenuShell>
  const isOn = (item: number) => selected !== 'all' && selected.includes(item)
  const toggle = (item: number, on: boolean) => setSelected(current => {
    const list = current === 'all' ? [] : current.filter(entry => entry !== item)
    return on ? [...list, item].sort((a, b) => a - b) : list
  })
  const text = (label: string, own = true) => <span lang={own ? undefined : tag && ''} className="ov:truncate ov:min-w-0 ov:flex-1">{label}</span>
  const empty = selected !== 'all' && selected.length === 0
  return <PivotMenuShell title={field.name} onClose={props.onClose}>
    {verified.has('page') && <fieldset className={MENU_GROUP_CLS}><legend className={sectionLabelCls}>{t('pivot.show')}</legend>
      <label className={menuItemCls}><input type="checkbox" className={checkboxCls} checked={multiple} aria-label={t('pivot.multiple')}
        onChange={event => { setMultiple(event.target.checked); if (!event.target.checked && selected !== 'all' && selected.length > 1) setSelected([selected[0]!]) }} />{text(t('pivot.multiple'))}</label>
      {multiple ? <>
        <label className={menuItemCls}><input type="checkbox" className={checkboxCls} aria-label={t('pivot.all')} checked={selected === 'all'} onChange={event => setSelected(event.target.checked ? 'all' : [])} />{text(t('pivot.all'))}</label>
        {field.items.map(item => <label key={item.index} className={menuItemCls}><input type="checkbox" className={checkboxCls} aria-label={item.label || t('pivot.blank')} checked={selected === 'all' || isOn(item.index)}
          onChange={event => { if (selected === 'all') setSelected(field.items.map(entry => entry.index).filter(entry => entry !== item.index)); else toggle(item.index, event.target.checked) }} />{text(item.label || t('pivot.blank'), !item.label)}</label>)}
      </> : <div role="radiogroup" aria-label={t('pivot.itemOf', { name: field.name })} className={MENU_GROUP_CLS}>
        <label className={menuItemCls}><input type="radio" className={radioCls} name={`pivot-page-${field.index}`} aria-label={t('pivot.all')} checked={selected === 'all'} onChange={() => setSelected('all')} />{text(t('pivot.all'))}</label>
        {field.items.map(item => <label key={item.index} className={menuItemCls}><input type="radio" className={radioCls} name={`pivot-page-${field.index}`} aria-label={item.label || t('pivot.blank')} checked={isOn(item.index)} onChange={() => setSelected([item.index])} />{text(item.label || t('pivot.blank'), !item.label)}</label>)}
      </div>}
      {empty && <p className={`${footnoteCls} ov:m-0 ov:px-2`}>{t('pivot.selectOne')}</p>}
    </fieldset>}
    {verified.has('clearFilters') && <MenuButton onClick={() => onApply({ kind: 'clearFilters', field: field.index })}>{t('pivot.clearFrom', { name: field.name })}</MenuButton>}
    <MenuButton onClick={() => onApply('reset')}>{t('pivot.reset')}</MenuButton>
    {!model.disableFieldList && <MenuButton onClick={() => { props.onClose(); props.onShowFieldList?.() }}>{t('pivot.showFields')}</MenuButton>}
    <MenuFooter onCancel={props.onClose}>
      {verified.has('page') && <MenuButton variant="default" disabled={empty} onClick={() => unchanged(initial, selected) ? props.onClose() : onApply({ kind: 'page', field: field.index, selected })}>{s('sheet.ok')}</MenuButton>}
    </MenuFooter>
  </PivotMenuShell>
}
/** An untouched OK is no change (PR #57 review): the same selection, whatever its order. */
function unchanged(initial: readonly number[] | 'all', selected: readonly number[] | 'all'): boolean {
  if (initial === 'all' || selected === 'all') return initial === selected
  return initial.length === selected.length && [...initial].sort((a, b) => a - b).every((item, k) => item === [...selected].sort((a, b) => a - b)[k])
}
