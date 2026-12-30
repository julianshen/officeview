/**
 * A pivot row or column field's menu (plan Task 28, spec §6.7): sort by label or by a value column, expand and
 * collapse, label/date, value and top-10 filters, clearing the field's filters, the item checklist (search, select
 * all, clear) and Reset to saved view. A sibling of `FilterDropdown` (which is bound to the sheet `ControlsClient`):
 * the same shell (desktop dropdown, bottom sheet on a coarse pointer or a narrow pane), 44 px targets, the owner
 * lifetime rule, and `ConditionEditor` for the conditions.
 *
 * The menu builds a `PivotDelta` and hands it to `onApply`; the host closes the menu before it applies (the caller
 * commits), so a commit's new owner never reads as "changed under an open menu". An entry exists only for an
 * interaction kind in the session's verified set (spec §9: absent, not greyed); Reset is the session's own reset and
 * always present. Bottom-N is not offered: it refuses until Excel's behaviour is measured.
 */
import { useEffect, useMemo, useRef, useState, type CSSProperties, type KeyboardEvent, type ReactElement, type ReactNode } from 'react'
import type { CacheIdentity } from '../../../xlsx/view/contracts'
import type { ColumnClassification } from '../../../xlsx/view/filter'
import { encodeCivil } from '../../../xlsx/formula/serial'
import { ConditionEditor, conditionInput, fieldLabelCls, typedCondition, type ConditionInput } from '../ConditionEditor'
import { useControlMedia } from '../controlMedia'
import { buttonCls, checkboxCls, dialogFooterCls, dialogTitleCls, errorAlertCls, footnoteCls, inputCls, menuItemCls, panelCls, sectionLabelCls, selectCls, sheetScrimCls, type ButtonVariant } from '../../ui/kit'
import { dateFilter, labelFilter, top10Filter, valueFilter, type DateOp, type LabelOp, type PivotDelta, type PivotDeltaKind, type PivotMenuField, type PivotMenuModel, type ValueOp } from './pivotClient'
import { PivotGroupDialog } from './PivotGroupDialog'
import { PivotValueSettingsDialog } from './PivotValueSettingsDialog'
import { plain, type SheetNotice } from '../sheetWords'
import { pivotError } from './pivotWords'
import { usePivotText } from './usePivotText'

export interface PivotMenuProps {
  /** The sheet's owner: a change while the menu is open closes it (FilterDropdown's lifetime rule). */
  owner: CacheIdentity
  model: PivotMenuModel
  verified: ReadonlySet<PivotDeltaKind>
  field: number
  onApply(delta: PivotDelta | 'reset'): Promise<boolean> | void
  onClose(): void
  onNotice(notice: SheetNotice): void
  onShowFieldList?(): void
}

/** The owner lifetime: an owner change while open closes the menu with FilterDropdown's notice. */
export function usePivotMenuLifetime(props: Pick<PivotMenuProps, 'owner' | 'onClose' | 'onNotice'>): void {
  const key = JSON.stringify(props.owner), previous = useRef(key), latest = useRef(props)
  latest.current = props
  useEffect(() => {
    if (previous.current === key) return
    previous.current = key
    latest.current.onNotice(plain('sheet.stale'))
    latest.current.onClose()
  }, [key])
}

/** The menu's shell: a dropdown under its button, or a bottom sheet on a coarse pointer or a narrow pane. */
/** `own` marks a title from the messages; any other is a name from the file. */
export function PivotMenuShell({ title, own, onClose, children }: { title: string; own?: boolean; onClose(): void; children: ReactNode }): ReactElement {
  const { tag } = usePivotText()
  const bottomSheet = useControlMedia('(pointer: coarse), (max-width: 640px)')
  const root = useRef<HTMLDivElement>(null)
  useEffect(() => { root.current?.querySelector<HTMLElement>('button, input, select')?.focus() }, [])
  const onKeyDown = (event: KeyboardEvent) => {
    if ((event.ctrlKey || event.metaKey) && event.key.toLowerCase() === 'f') return
    event.stopPropagation()
    if (event.key === 'Escape') { event.preventDefault(); onClose() }
  }
  // Desktop: the host grid-popup is the panel (ruling S3-R3); the bottom sheet is its own panel. Every menu ends in
  // the footer, which carries the safe-area inset.
  const style: CSSProperties = bottomSheet
    ? { position: 'fixed', bottom: 0, left: 0, zIndex: 4, width: '100%', maxHeight: '85dvh', overflowY: 'auto', boxSizing: 'border-box' }
    : { position: 'relative', width: 'min(420px, calc(100vw - 16px))', boxSizing: 'border-box' }
  const menu = <div ref={root} data-pivot-menu={bottomSheet ? 'bottom-sheet' : 'dropdown'} data-officeview-ui="pivot-menu" lang={tag} onKeyDown={onKeyDown}
    onPointerDown={event => event.stopPropagation()} onDoubleClick={event => event.stopPropagation()}
    className={bottomSheet ? panelCls('sheet') : 'ov:p-2'} style={style}>
    {/* The root scrolls; the column is an inner box, so a tall menu scrolls instead of shrinking its rows. */}
    <div className="ov:flex ov:flex-col ov:gap-1">
      <h2 className={`${dialogTitleCls} ov:truncate ov:px-2 ov:py-1`} lang={own ? undefined : tag && ''} title={title}>{title}</h2>
      {children}
    </div>
  </div>
  // The bottom sheet sits over a scrim (S5-R2): a press on it reaches nothing beneath, and its click cancels the menu
  // (S5-P2: on click, so the release cannot land on a cell once the scrim is gone).
  return bottomSheet ? <>
    <div aria-hidden="true" data-officeview-ui="pivot-menu-backdrop" className={sheetScrimCls}
      onPointerDown={event => { event.stopPropagation(); event.preventDefault() }} onClick={onClose} />
    {menu}
  </> : menu
}

/** Pivot menu fieldsets and groups: a column of controls, with no native fieldset frame. */
export const MENU_GROUP_CLS = 'ov:m-0 ov:p-0 ov:border-0 ov:min-w-0 ov:flex ov:flex-col ov:gap-1'
/** A label stacked over its input or select. Its box meets the menu's padding edge, as the condition editors' fields
 * and the outline buttons do, so every control in the menu shares one inset. */
export const MENU_FIELD_CLS = fieldLabelCls
/** An error line: the kit alert in the error colour. */
export const MENU_ERROR_CLS = `${errorAlertCls} ov:m-0`

/** A menu button: `ghost` for list actions (left, at its own width), `outline` for Cancel and section actions,
 * `default` for the primary. A long label truncates inside the panel. */
export const MenuButton = ({ children, onClick, variant = 'ghost', disabled, label }: { children: ReactNode; onClick(): void; variant?: ButtonVariant; disabled?: boolean; label?: string }) =>
  <button type="button" className={`${buttonCls(variant)}${variant === 'ghost' ? ' ov:self-start' : ''} ov:max-w-full`} disabled={disabled} aria-label={label} onClick={onClick}>
    <span className="ov:truncate ov:min-w-0">{children}</span>
  </button>

/** The footer: Cancel, then the primary action when there is one (Stage 1 ruling R5). */
export function MenuFooter({ onCancel, children }: { onCancel(): void; children?: ReactNode }): ReactElement {
  const { s } = usePivotText()
  return <div className={`${dialogFooterCls} ov:mt-1`}><MenuButton variant="outline" onClick={onCancel}>{s('sheet.cancel')}</MenuButton>{children}</div>
}

/** The item checklist (FilterDropdown's values list): search, Select all and Clear act on the matching items. */
export function ItemChecklist({ field, onApply, onCancel, trailing }: { field: PivotMenuField; onApply(hidden: number[]): void; onCancel(): void; trailing?: ReactNode }): ReactElement {
  const { t, s, tag } = usePivotText()
  const [text, setText] = useState('')
  const [shown, setShown] = useState(() => new Set(field.items.filter(item => !item.hidden).map(item => item.index)))
  const matching = useMemo(() => { const needle = text.trim().toLowerCase(); return field.items.filter(item => !needle || item.label.toLowerCase().includes(needle)) }, [field, text])
  const setAll = (selected: boolean) => setShown(current => { const next = new Set(current); for (const item of matching) if (selected) next.add(item.index); else next.delete(item.index); return next })
  const none = shown.size === 0
  return <>
    <fieldset className={MENU_GROUP_CLS}><legend className={sectionLabelCls}>{t('pivot.items')}</legend>
      <label className={MENU_FIELD_CLS}>{t('pivot.search')} <input aria-label={t('pivot.searchItems')} className={inputCls} value={text} onChange={event => setText(event.target.value)} /></label>
      <div className="ov:flex ov:gap-1"><MenuButton onClick={() => setAll(true)}>{t('pivot.selectAll')}</MenuButton><MenuButton onClick={() => setAll(false)}>{t('pivot.clear')}</MenuButton></div>
      {/* Bounded DOM: at most 200 matching items are listed; search narrows a longer field. */}
      <div className="ov:max-h-(--ov-menu-list-height) ov:overflow-y-auto ov:rounded-control ov:border ov:border-border ov:p-1">{matching.slice(0, 200).map(item => <label key={item.index} className={menuItemCls}>
        <input type="checkbox" className={checkboxCls} aria-label={item.label || t('pivot.blank')} checked={shown.has(item.index)}
          onChange={event => setShown(current => { const next = new Set(current); if (event.target.checked) next.add(item.index); else next.delete(item.index); return next })} />
        <span className="ov:truncate ov:min-w-0 ov:flex-1" lang={item.label ? tag && '' : undefined}>{item.label || t('pivot.blank')}</span>
      </label>)}</div>
      {matching.length > 200 && <p className={`${footnoteCls} ov:m-0 ov:px-2`}>{t('pivot.firstItems', { n: 200, total: matching.length })}</p>}
      {none && <p className={`${footnoteCls} ov:m-0 ov:px-2`}>{t('pivot.selectOne')}</p>}
    </fieldset>
    {trailing}
    <MenuFooter onCancel={onCancel}>
      <MenuButton variant="default" disabled={none} onClick={() => onApply(field.items.filter(item => !shown.has(item.index)).map(item => item.index))}>{s('sheet.ok')}</MenuButton>
    </MenuFooter>
  </>
}

const TEXT: ColumnClassification = { kind: 'text', hasNumeric: false }
const NUMBER: ColumnClassification = { kind: 'number', hasNumeric: true }
const DATE: ColumnClassification = { kind: 'date', hasNumeric: true }
const serialOf = (text: string): number => {
  const match = /^(\d{4})-(\d{2})-(\d{2})$/.exec(text)
  if (!match) throw new RangeError('Enter a calendar date as YYYY-MM-DD.')
  const serial = encodeCivil({ year: Number(match[1]), month: Number(match[2]), day: Number(match[3]) }, '1900')
  if (typeof serial !== 'number') throw new RangeError('Enter a valid calendar date.')
  return serial
}

export function PivotFieldMenu(props: PivotMenuProps): ReactElement {
  usePivotMenuLifetime(props)
  const { t, s, tag, said } = usePivotText()
  const { model, verified, onApply } = props
  // A compact label column holds several fields: the menu can switch between the fields of the button's axis.
  const start = model.fields.find(entry => entry.index === props.field)
  const siblings = model.fields.filter(entry => entry.axis === start?.axis && (entry.axis === 'row' || entry.axis === 'col'))
  const [chosen, setChosen] = useState(props.field)
  const field = model.fields.find(entry => entry.index === chosen) ?? start
  const [label, setLabel] = useState<ConditionInput>(() => conditionInput(undefined, 'text'))
  const [date, setDate] = useState<ConditionInput>(() => conditionInput(undefined, 'date'))
  const [value, setValue] = useState<ConditionInput>(() => conditionInput(undefined, 'number'))
  const [valueData, setValueData] = useState(0), [sortData, setSortData] = useState(field?.byData ?? 0)
  const [top, setTop] = useState({ count: '10', kind: 'count' as 'count' | 'percent' | 'sum', data: 0 })
  const [error, setError] = useState<SheetNotice | null>(null)
  const [groupOpen, setGroupOpen] = useState(false)
  const [valueSettingsIndex, setValueSettingsIndex] = useState<number | null>(null)
  const has = (kind: PivotDeltaKind) => verified.has(kind)
  if (props.field === -2) {
    return <PivotMenuShell title={model.valuesCaption || t('pivot.values')} own={!model.valuesCaption} onClose={props.onClose}>
      {has('valueSettings') && model.data.map(entry => (
        <MenuButton key={entry.index} onClick={() => setValueSettingsIndex(entry.index)}>
          {model.data.length > 1 ? t('pivot.valueSettingsOf', { name: entry.name }) : t('pivot.valueSettings')}
        </MenuButton>
      ))}
      <MenuButton onClick={() => onApply('reset')}>{t('pivot.reset')}</MenuButton>
      {!model.disableFieldList && <MenuButton onClick={() => { props.onClose(); props.onShowFieldList?.() }}>{t('pivot.showFields')}</MenuButton>}
      <MenuFooter onCancel={props.onClose} />
      {valueSettingsIndex !== null && model.data[valueSettingsIndex] && <PivotValueSettingsDialog model={model} dataIndex={valueSettingsIndex}
        onApply={delta => Promise.resolve(props.onApply(delta)).then(result => result !== false)} onClose={() => setValueSettingsIndex(null)} />}
    </PivotMenuShell>
  }
  if (!field) return <PivotMenuShell title={t('pivot.table')} own onClose={props.onClose}><p className={`${footnoteCls} ov:m-0 ov:px-2`}>{t('pivot.fieldGone')}</p>
    <div className={`${dialogFooterCls} ov:mt-1`}><MenuButton variant="outline" onClick={props.onClose}>{s('sheet.close')}</MenuButton></div></PivotMenuShell>
  const id = model.nextFilterId
  const attempt = (build: () => PivotDelta) => { try { setError(null); onApply(build()) } catch (cause) { setError(pivotError(cause, 'pivot.badCondition')) } }
  const dataSelect = (value: number, onChange: (next: number) => void, name: string) => <label className={MENU_FIELD_CLS}>{name} <select aria-label={name} className={selectCls} value={value} onChange={event => onChange(Number(event.target.value))}>
    {model.data.map(entry => <option key={entry.index} lang={tag && ''} value={entry.index}>{entry.name}</option>)}</select></label>
  const onAxis = field.axis === 'row' || field.axis === 'col'
  const listActions = <>
    <MenuButton onClick={() => onApply('reset')}>{t('pivot.reset')}</MenuButton>
    {!model.disableFieldList && <MenuButton onClick={() => { props.onClose(); props.onShowFieldList?.() }}>{t('pivot.showFields')}</MenuButton>}
  </>
  return <PivotMenuShell title={field.name} onClose={props.onClose}>
    {siblings.length > 1 && <label className={MENU_FIELD_CLS}>{t('pivot.selectField')} <select aria-label={t('pivot.selectField')} className={selectCls} value={field.index} onChange={event => setChosen(Number(event.target.value))}>
      {siblings.map(entry => <option key={entry.index} lang={tag && ''} value={entry.index}>{entry.name}</option>)}</select></label>}
    {has('sort') && onAxis && <div role="group" aria-label={t('pivot.sort')} className={MENU_GROUP_CLS}>
      <span aria-hidden="true" className={sectionLabelCls}>{t('pivot.sort')}</span>
      <MenuButton onClick={() => onApply({ kind: 'sort', field: field.index, order: 'ascending' })}>{t('pivot.sortAsc')}</MenuButton>
      <MenuButton onClick={() => onApply({ kind: 'sort', field: field.index, order: 'descending' })}>{t('pivot.sortDesc')}</MenuButton>
      {model.data.length > 0 && <div className={MENU_GROUP_CLS}>{dataSelect(sortData, setSortData, t('pivot.sortBy'))}
        <MenuButton onClick={() => onApply({ kind: 'sort', field: field.index, order: 'ascending', byData: sortData })}>{t('pivot.sortAscBy')}</MenuButton>
        <MenuButton onClick={() => onApply({ kind: 'sort', field: field.index, order: 'descending', byData: sortData })}>{t('pivot.sortDescBy')}</MenuButton></div>}
    </div>}
    {has('collapseField') && field.expandable && <div role="group" aria-label={t('pivot.drill')} className={MENU_GROUP_CLS}>
      <span aria-hidden="true" className={sectionLabelCls}>{t('pivot.drill')}</span>
      <MenuButton onClick={() => onApply({ kind: 'collapseField', field: field.index, collapsed: false })}>{t('pivot.expandField')}</MenuButton>
      <MenuButton onClick={() => onApply({ kind: 'collapseField', field: field.index, collapsed: true })}>{t('pivot.collapseField')}</MenuButton>
    </div>}
    {has('collapseAll') && <div role="group" aria-label={t('pivot.everyField')} className={MENU_GROUP_CLS}>
      <span aria-hidden="true" className={sectionLabelCls}>{t('pivot.everyField')}</span>
      <MenuButton onClick={() => onApply({ kind: 'collapseAll', collapsed: false })}>{t('pivot.expandAll')}</MenuButton>
      <MenuButton onClick={() => onApply({ kind: 'collapseAll', collapsed: true })}>{t('pivot.collapseAll')}</MenuButton>
    </div>}
    {field.group?.kind && (field.group.kind === 'date' ? has('groupDate') : has('groupNumber')) && onAxis && <MenuButton onClick={() => setGroupOpen(true)}>{t('pivot.group')}</MenuButton>}
    {field.group?.grouped && has('ungroup') && onAxis && <MenuButton onClick={() => attempt(() => ({ kind: 'ungroup', field: field.index }))}>{t('pivot.ungroup')}</MenuButton>}
    {has('valueSettings') && model.data.some(d => d.field === field.index) && (
      <MenuButton onClick={() => {
        const idx = model.data.findIndex(d => d.field === field.index)
        setValueSettingsIndex(idx >= 0 ? idx : 0)
      }}>
        {t('pivot.valueSettings')}
      </MenuButton>
    )}
    {has('filter') && <>
      {field.values === 'date' ? <div className={MENU_GROUP_CLS}>
        <ConditionEditor value={date} onChange={setDate} classification={DATE} kinds={['date']} index={1} invalid={false} label={t('pivot.dateFilter')} />
        <MenuButton variant="outline" onClick={() => attempt(() => { const rule = typedCondition(date); if (rule.kind !== 'date') throw new RangeError('Enter a calendar date.')
          const day = (d: { year: number; month: number; day: number }) => serialOf(`${String(d.year).padStart(4, '0')}-${String(d.month).padStart(2, '0')}-${String(d.day).padStart(2, '0')}`)
          return { kind: 'filter', field: field.index, filter: dateFilter(field.index, id, rule.op as DateOp, day(rule.first), rule.second ? day(rule.second) : undefined) } })}>{t('pivot.applyDate')}</MenuButton>
      </div> : <div className={MENU_GROUP_CLS}>
        <ConditionEditor value={label} onChange={setLabel} classification={TEXT} kinds={['text']} index={1} invalid={false} label={t('pivot.labelFilter')} />
        <MenuButton variant="outline" onClick={() => attempt(() => { const rule = typedCondition(label); if (rule.kind !== 'text') throw new RangeError('Enter a label.')
          if (!rule.first) throw new RangeError('Enter a label to compare with.')
          return { kind: 'filter', field: field.index, filter: labelFilter(field.index, id, rule.op as LabelOp, rule.first, undefined, rule.wildcards) } })}>{t('pivot.applyLabel')}</MenuButton>
      </div>}
      {model.data.length > 0 && <div className={MENU_GROUP_CLS}>
        {dataSelect(valueData, setValueData, t('pivot.valueOn'))}
        <ConditionEditor value={value} onChange={setValue} classification={NUMBER} kinds={['number']} index={2} invalid={false} label={t('pivot.valueFilter')} />
        <MenuButton variant="outline" onClick={() => attempt(() => { const rule = typedCondition(value); if (rule.kind !== 'number') throw new RangeError('Enter a number.')
          return { kind: 'filter', field: field.index, filter: valueFilter(field.index, id, valueData, rule.op as ValueOp, rule.first, rule.second) } })}>{t('pivot.applyValue')}</MenuButton>
      </div>}
      {model.data.length > 0 && <fieldset className={MENU_GROUP_CLS}><legend className={sectionLabelCls}>{t('pivot.top')}</legend>
        {/* Bottom refuses until measured, so Excel's Top/Bottom choice is shown as text: Top only. */}
        <p className={`${footnoteCls} ov:m-0 ov:px-2`}>{t('pivot.showTop')}</p>
        <label className={MENU_FIELD_CLS}>{t('pivot.topCount')} <input aria-label={t('pivot.topCountOf')} inputMode="decimal" className={inputCls} value={top.count} onChange={event => setTop({ ...top, count: event.target.value })} /></label>
        <label className={MENU_FIELD_CLS}>{t('pivot.topOf')} <select aria-label={t('pivot.topKind')} className={selectCls} value={top.kind} onChange={event => setTop({ ...top, kind: event.target.value as typeof top.kind })}>
          <option value="count">{t('pivot.items')}</option><option value="percent">{t('pivot.topPercent')}</option><option value="sum">{t('pivot.fnSum')}</option></select></label>
        {dataSelect(top.data, data => setTop({ ...top, data }), t('pivot.topBy'))}
        <MenuButton variant="outline" onClick={() => attempt(() => { const count = Number(top.count); if (!top.count.trim() || !Number.isFinite(count) || count <= 0) throw new RangeError('Enter a positive number.')
          return { kind: 'filter', field: field.index, filter: top10Filter(field.index, id, top.data, top.kind, count) } })}>{t('pivot.applyTop')}</MenuButton>
      </fieldset>}
    </>}
    {has('clearFilters') && <MenuButton onClick={() => onApply({ kind: 'clearFilters', field: field.index })}>{t('pivot.clearFrom', { name: field.name })}</MenuButton>}
    {error && <p role="alert" className={MENU_ERROR_CLS}>{said(error)}</p>}
    {has('items')
      ? <ItemChecklist key={field.index} field={field} onApply={hidden => onApply({ kind: 'items', field: field.index, hidden })} onCancel={props.onClose} trailing={listActions} />
      : <>{listActions}<MenuFooter onCancel={props.onClose} /></>}
    {groupOpen && field.group?.kind && <PivotGroupDialog field={field} date1904={model.date1904 ?? false}
      onApply={delta => Promise.resolve(props.onApply(delta)).then(result => result !== false)} onClose={() => setGroupOpen(false)} />}
    {valueSettingsIndex !== null && model.data[valueSettingsIndex] && <PivotValueSettingsDialog model={model} dataIndex={valueSettingsIndex}
      onApply={delta => Promise.resolve(props.onApply(delta)).then(result => result !== false)} onClose={() => setValueSettingsIndex(null)} />}
  </PivotMenuShell>
}
