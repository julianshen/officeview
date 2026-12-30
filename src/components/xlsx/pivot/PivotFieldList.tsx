/** Lazy Stage 4 field list. It keeps the sheet grid's single Tab stop and offers every move through buttons as well as drag. */
import { useEffect, useMemo, useRef, useState, type DragEvent, type KeyboardEvent, type ReactElement } from 'react'
import { Search, X } from 'lucide-react'
import { useControlMedia } from '../controlMedia'
import { Icon } from '../../Icon'
import { buttonCls, checkboxCls, dialogFooterCls, dialogTitleCls, footnoteCls, inputCls, menuItemCls, panelCls, sectionLabelCls, selectCls } from '../../ui/kit'
import { fieldLabelCls } from '../ConditionEditor'
import type { PivotDelta, PivotMenuModel } from './pivotClient'
import type { PivotDeltaKind } from './pivotClient'
import { PivotGroupDialog } from './PivotGroupDialog'
import { PivotValueSettingsDialog } from './PivotValueSettingsDialog'
import { buildPivotFieldListIndex } from './fieldListIndex'
import { usePivotText } from './usePivotText'

export interface PivotFieldListProps {
  model: PivotMenuModel
  pivot: number
  pivotCount?: number
  onPivot?(pivot: number): void
  onApply(delta: PivotDelta | 'reset'): Promise<boolean> | void
  verified?: ReadonlySet<PivotDeltaKind>
  onClose(): void
  invoker?: HTMLElement | null
}

type Area = 'page' | 'col' | 'row' | 'data'
type DragSource = { kind: 'field'; field: number } | { kind: 'chip'; field: number; area: Area; index: number }
const areas = [
  { id: 'page', text: 'pivot.filters' }, { id: 'col', text: 'pivot.columns' }, { id: 'row', text: 'pivot.rows' }, { id: 'data', text: 'pivot.values' },
] as const satisfies readonly { id: Area; text: string }[]
const FIELD_LIST_RENDER_LIMIT = 200

/** A fieldset with no native frame: margin, padding and border reset, and free to shrink in a grid cell. */
const GROUP_CLS = 'ov:m-0 ov:p-0 ov:border-0 ov:min-w-0'
/** The Move and Actions selects: the kit select, at most 130 px wide. */
const ROW_SELECT_CLS = `${selectCls} ov:max-w-[130px]`
/** A chip: an outline button row that grows to fit its name and its Actions select, which wraps under the name in a narrow zone. */
const CHIP_CLS = `${buttonCls('outline', 'sm')
  .replace('ov:h-(--ov-control-height)', 'ov:min-h-(--ov-control-height)')
  .replace('ov:justify-center', 'ov:justify-between')
  .replace('ov:py-0', 'ov:py-1')
  .replace('ov:cursor-pointer', 'ov:cursor-grab')
  .replace('ov:gap-2', 'ov:gap-1')} ov:w-full ov:flex-wrap`
/** The chip's name: it takes the room beside the select, and truncates. */
const CHIP_NAME_CLS = 'ov:min-w-0 ov:flex-[1_1_60px] ov:truncate ov:text-left'
/** The chip's Actions select: it keeps at least 88 px, so it wraps under the name rather than squeezing it. */
const CHIP_SELECT_CLS = `${ROW_SELECT_CLS} ov:flex-[1_1_88px]`

export function PivotFieldList({ model, pivot, pivotCount = 1, onPivot, onApply, onClose, invoker, verified }: PivotFieldListProps): ReactElement {
  const mobile = useControlMedia('(pointer: coarse), (max-width: 640px)')
  const root = useRef<HTMLElement>(null), searchBox = useRef<HTMLInputElement>(null)
  const { t, s, tag } = usePivotText()
  const [search, setSearch] = useState('')
  const [dragging, setDragging] = useState<DragSource | null>(null)
  const [groupField, setGroupField] = useState<number | null>(null)
  const [valueSettingsDataIndex, setValueSettingsDataIndex] = useState<number | null>(null)
  const fieldIndex = useMemo(() => buildPivotFieldListIndex(model), [model.fields, model.data])
  const orderedFields = useMemo(() => {
    return [...model.fields].sort(model.fieldListSortAscending ? (a, b) => a.name.localeCompare(b.name) || a.sourceOrder - b.sourceOrder : (a, b) => a.sourceOrder - b.sourceOrder)
  }, [model.fields, model.fieldListSortAscending])
  const fields = useMemo(() => {
    const query = search.trim().toLocaleLowerCase()
    return orderedFields.filter(field => !query || field.name.toLocaleLowerCase().includes(query))
  }, [orderedFields, search])
  const shownFields = fields.slice(0, FIELD_LIST_RENDER_LIMIT)
  const dataFor = (field: number) => fieldIndex.dataIndicesByField.get(field) ?? []
  const isPlaced = (field: number) => fieldIndex.placedFields.has(field)
  const move = (field: number, area: Area, index?: number) => {
    if (field === -2) {
      if (area === 'row' || area === 'col') onApply({ kind: 'moveField', field, axis: area, ...(index === undefined ? {} : { index }) })
      return
    }
    const entry = fieldIndex.fieldsByIndex.get(field)
    if (!entry) return
    if (area === 'data') {
      if (entry.permissions.dragToData) onApply({ kind: 'addDataField', field, ...(index === undefined ? {} : { index }) })
      return
    }
    const axis = area === 'page' ? 'page' : area === 'col' ? 'col' : 'row'
    const allowed = axis === 'page' ? entry.permissions.dragToPage : axis === 'col' ? entry.permissions.dragToCol : entry.permissions.dragToRow
    if (allowed) onApply({ kind: 'moveField', field, axis, ...(index === undefined ? {} : { index }) })
  }
  const removeEverywhere = (field: number) => {
    const entry = fieldIndex.fieldsByIndex.get(field)
    if (!entry?.permissions.dragOff) return
    for (const index of [...dataFor(field)].reverse()) onApply({ kind: 'removeDataField', dataIndex: index })
    if (entry.axis !== 'none') onApply({ kind: 'moveField', field, axis: 'none' })
  }
  const chips = (area: Area) => area === 'page' ? model.pages : area === 'row' ? model.rows : area === 'col' ? model.cols : model.data.map((_, index) => index)
  const fieldOf = (area: Area, chip: number) => area === 'data' ? model.data[chip]?.field : chip
  const drop = (event: DragEvent, area: Area, index: number) => {
    event.preventDefault()
    event.stopPropagation()
    const source = dragging ?? { kind: 'field' as const, field: Number(event.dataTransfer.getData('text/plain')) }
    if (source.kind === 'chip' && source.area === 'data' && area === 'data') {
      const toIndex = Math.max(0, Math.min(model.data.length - 1, index))
      onApply({ kind: 'moveDataField', dataIndex: source.index, toIndex })
    } else if (Number.isInteger(source.field) && (source.field >= 0 || source.field === -2)) {
      const targetLength = chips(area).length
      const targetIndex = source.kind === 'chip' && source.area === area
        ? Math.max(0, Math.min(targetLength - 1, index)) : index
      move(source.field, area, targetIndex)
    }
    setDragging(null)
  }
  const close = () => { onClose(); requestAnimationFrame(() => invoker?.focus()) }
  useEffect(() => { searchBox.current?.focus() }, [])
  const keyDown = (event: KeyboardEvent<HTMLElement>) => {
    event.stopPropagation()
    if (event.key === 'Escape') { event.preventDefault(); close(); return }
    if (mobile && event.key === 'Tab') {
      const nodes = [...(root.current?.querySelectorAll<HTMLElement>('button:not(:disabled),input:not(:disabled),select:not(:disabled)') ?? [])]
      if (!nodes.length) return
      const first = nodes[0]!, last = nodes[nodes.length - 1]!
      if (event.shiftKey && document.activeElement === first) { event.preventDefault(); last.focus() }
      else if (!event.shiftKey && document.activeElement === last) { event.preventDefault(); first.focus() }
    }
  }
  return <>
    {/* A sibling of the sheet, not its parent: the backdrop is aria-hidden. It and the sheet stay under the z-20 dialogs the list opens. */}
    {mobile && <div aria-hidden="true" data-officeview-ui="pivot-field-list-backdrop" onPointerDown={event => { if (event.target === event.currentTarget) close() }} className="ov:fixed ov:inset-0 ov:z-9 ov:bg-scrim" />}
    <section ref={root} role={mobile ? 'dialog' : 'region'} aria-label={t('pivot.fields')} aria-modal={mobile || undefined}
    data-pivot-field-list={mobile ? 'bottom-sheet' : 'docked'} data-officeview-ui="pivot-field-list" lang={tag}
    onKeyDown={keyDown}
    className={mobile
      ? `${panelCls('sheet')} ov:fixed ov:inset-x-0 ov:bottom-0 ov:z-10 ov:max-h-[85dvh] ov:overflow-y-auto`
      : 'ov:w-[300px] ov:flex-[0_0_300px] ov:overflow-y-auto ov:bg-surface ov:text-text ov:border-l ov:border-border'}>
    {/* The section scrolls; the column is an inner box, so a tall list scrolls instead of shrinking its rows. */}
    {/* Docked, the column fills the panel and the footer sits at its bottom, below the sheet's floating zoom controls. */}
    {/* On the sheet the column has no bottom padding: the footer ends it and bleeds through the sheet's own padding. */}
    {/* A control scrolled into view (by focus) stops clear of the sticky heading row and footer (at most 63 px) with its 4 px focus ring. */}
    <div className={`ov:flex ov:flex-col ov:gap-3 ov:[&>:not(header,footer)_:is(button,input,select)]:scroll-mt-17 ov:[&>:not(header,footer)_:is(button,input,select)]:scroll-mb-[calc(68px+env(safe-area-inset-bottom,0px))] ${mobile ? 'ov:px-1.5 ov:pt-1.5' : 'ov:p-3 ov:min-h-full'}`}>
    {/* The heading row stays at the top while the list scrolls. Like the footer (S3-R6) it covers its scroller's padding
        (--ov-footer-bleed, 6 px on the sheet, none docked) and the column's 12 px inset (6 + 6 on the sheet) with
        negative margins, so it meets the scroller's top and side edges (a control scrolled under it, focus ring
        included, never shows beside it) and draws as before at rest. */}
    <header className="ov:sticky ov:top-[calc(-1*var(--ov-footer-bleed,0px))] ov:z-1 ov:-mx-3 ov:-mt-3 ov:px-3 ov:pt-3 ov:bg-surface ov:border-b ov:border-border ov:flex ov:items-center ov:justify-between ov:gap-2">
      <h2 className={dialogTitleCls}>{t('pivot.fields')}</h2>
      <button type="button" className={buttonCls('ghost', 'icon')} aria-label={t('pivot.closeFields')} onClick={close}><Icon icon={X} name="x" /></button>
    </header>
    {pivotCount > 1 && <label className={fieldLabelCls}>{t('pivot.pivot')} <select aria-label={t('pivot.choosePivot')} className={selectCls} value={pivot} onChange={event => onPivot?.(Number(event.target.value))}>{Array.from({ length: pivotCount }, (_, i) => <option key={i} value={i}>{i + 1}</option>)}</select></label>}
    <div className="ov:relative">
      <span className="ov:absolute ov:inset-y-0 ov:left-2 ov:flex ov:items-center ov:pointer-events-none ov:text-muted"><Icon icon={Search} name="search" size={14} /></span>
      <input ref={searchBox} aria-label={t('pivot.searchFields')} placeholder={t('pivot.searchFields')} className={`${inputCls} ov:pl-7`} value={search} onChange={event => setSearch(event.target.value)} />
    </div>
    <fieldset className={GROUP_CLS}><legend className={sectionLabelCls}>{t('pivot.chooseFields')}</legend>
      {shownFields.map(field => <div key={field.index} draggable={field.permissions.dragOff || field.permissions.dragToData || field.permissions.dragToRow || field.permissions.dragToCol || field.permissions.dragToPage}
        onDragStart={event => { setDragging({ kind: 'field', field: field.index }); event.dataTransfer.setData('text/plain', String(field.index)) }} onDragEnd={() => setDragging(null)}
        className="ov:flex ov:items-center ov:gap-1">
        <label className={`${menuItemCls} ov:min-w-0 ov:flex-1`}><input type="checkbox" className={checkboxCls} aria-label={field.name} checked={isPlaced(field.index)} disabled={isPlaced(field.index) ? !field.permissions.dragOff : !field.permissions.dragToData && !field.permissions.dragToRow}
          onChange={event => { if (event.target.checked) field.defaultDataFn === 'sum' && field.permissions.dragToData ? move(field.index, 'data') : move(field.index, 'row'); else removeEverywhere(field.index) }} /><span className="ov:min-w-0 ov:truncate" lang={tag && ''} title={field.name}>{field.name}</span></label>
        <select aria-label={t('pivot.moveField', { name: field.name })} className={`${ROW_SELECT_CLS} ov:shrink-0`} value="" onChange={event => { const value = event.target.value as Area | ''; if (value) move(field.index, value); event.currentTarget.value = '' }}>
          <option value="">{t('pivot.moveTo')}</option>
          {field.permissions.dragToPage && !field.calculated && <option value="page">{t('pivot.toFilters')}</option>}{field.permissions.dragToCol && !field.calculated && <option value="col">{t('pivot.toColumns')}</option>}{field.permissions.dragToRow && !field.calculated && <option value="row">{t('pivot.toRows')}</option>}{field.permissions.dragToData && <option value="data">{t('pivot.toValues')}</option>}
        </select>
      </div>)}
      {fields.length > shownFields.length && <p role="status" className={`${footnoteCls} ov:m-0 ov:px-2`}>{t('pivot.shownFields', { n: shownFields.length, total: fields.length })}</p>}
    </fieldset>
    <div className="ov:grid ov:grid-cols-2 ov:gap-2">
      {areas.map(area => <fieldset key={area.id} aria-label={t(area.text)} onDragOver={event => event.preventDefault()} onDrop={event => drop(event, area.id, chips(area.id).length)} className={GROUP_CLS}>
        <legend className={sectionLabelCls}>{t(area.text)}</legend>
        <div className="ov:flex ov:flex-col ov:gap-1 ov:min-h-[60px] ov:rounded-control ov:border ov:border-dashed ov:border-border ov:p-1">
        {chips(area.id).map((chip, index) => {
          const field = fieldOf(area.id, chip), meta = field === undefined ? undefined : fieldIndex.fieldsByIndex.get(field), label = area.id === 'data' ? model.data[chip]?.name : meta?.name
          if (field === undefined) return null
          if (field === -2) {
            const axis = area.id === 'row' ? 'row' : 'col'
            return <div key={`${field}:${index}`} draggable onDragStart={event => { setDragging({ kind: 'chip', field, area: area.id, index }); event.dataTransfer.setData('text/plain', String(field)) }} onDragEnd={() => setDragging(null)} onDragOver={event => event.preventDefault()} onDrop={event => drop(event, area.id, index)} className={CHIP_CLS}><span className={CHIP_NAME_CLS} lang={tag && ''} title={model.valuesCaption}>{model.valuesCaption}</span><select aria-label={t('pivot.actionsFor', { name: model.valuesCaption })} className={CHIP_SELECT_CLS} value="" onChange={event => { const action = event.target.value; if (action === 'up' || action === 'down' || action === 'begin' || action === 'end') {
              const list = chips(area.id), target = action === 'up' ? Math.max(0, index - 1) : action === 'down' ? Math.min(list.length - 1, index + 1) : action === 'begin' ? 0 : list.length - 1; move(-2, area.id, target)
            } else if (action === 'other') move(-2, area.id === 'row' ? 'col' : 'row'); event.currentTarget.value = '' }}>
              <option value="">{t('pivot.actions')}</option><option value="up">{t('pivot.up')}</option><option value="down">{t('pivot.down')}</option><option value="begin">{t('pivot.toStart')}</option><option value="end">{t('pivot.toEnd')}</option><option value="other">{t(axis === 'row' ? 'pivot.toColumns' : 'pivot.toRows')}</option>
            </select></div>
          }
          if (!meta) return null
          return <div key={`${field}:${index}`} draggable onDragStart={event => { setDragging({ kind: 'chip', field, area: area.id, index }); event.dataTransfer.setData('text/plain', String(field)) }} onDragEnd={() => setDragging(null)} onDragOver={event => event.preventDefault()} onDrop={event => drop(event, area.id, index)} className={CHIP_CLS}>
            <span className={CHIP_NAME_CLS} lang={tag && ''} title={label}>{label}</span>
            <select aria-label={t('pivot.actionsFor', { name: label ?? '' })} className={CHIP_SELECT_CLS} value="" onChange={event => { const action = event.target.value; if (action === 'up' || action === 'down' || action === 'begin' || action === 'end') {
              if (area.id === 'data') { const toIndex = action === 'up' ? Math.max(0, index - 1) : action === 'down' ? Math.min(model.data.length - 1, index + 1) : action === 'begin' ? 0 : model.data.length - 1; onApply({ kind: 'moveDataField', dataIndex: index, toIndex }) }
              else { const list = chips(area.id), nextIndex = action === 'up' ? Math.max(0, index - 1) : action === 'down' ? Math.min(list.length - 1, index + 1) : action === 'begin' ? 0 : list.length - 1; move(field, area.id, nextIndex) }
            } else if (action === 'remove') area.id === 'data' ? onApply({ kind: 'removeDataField', dataIndex: index }) : onApply({ kind: 'moveField', field, axis: 'none' }); else if (action === 'valueSettings') setValueSettingsDataIndex(index); else if (action === 'group') setGroupField(field); else if (action === 'ungroup') onApply({ kind: 'ungroup', field }); else if (action) move(field, action as Area) ; event.currentTarget.value = '' }}>
              <option value="">{t('pivot.actions')}</option>
              {area.id === 'data' && (!verified || verified.has('valueSettings')) && <option value="valueSettings">{t('pivot.valueSettings')}</option>}
              {(area.id === 'row' || area.id === 'col') && meta.group?.kind === 'date' && verified?.has('groupDate') && <option value="group">{t('pivot.group')}</option>}{(area.id === 'row' || area.id === 'col') && meta.group?.kind === 'number' && verified?.has('groupNumber') && <option value="group">{t('pivot.group')}</option>}{(area.id === 'row' || area.id === 'col') && meta.group?.grouped && verified?.has('ungroup') && <option value="ungroup">{t('pivot.ungroup')}</option>}
              {meta.permissions.dragToPage && !meta.calculated && <option value="page">{t('pivot.toFilters')}</option>}{meta.permissions.dragToCol && !meta.calculated && <option value="col">{t('pivot.toColumns')}</option>}{meta.permissions.dragToRow && !meta.calculated && <option value="row">{t('pivot.toRows')}</option>}{meta.permissions.dragToData && <option value="data">{t('pivot.toValues')}</option>}
              <option value="up">{t('pivot.up')}</option><option value="down">{t('pivot.down')}</option><option value="begin">{t('pivot.toStart')}</option><option value="end">{t('pivot.toEnd')}</option>{meta.permissions.dragOff && <option value="remove">{t('pivot.remove')}</option>}
            </select>
          </div>
        })}
        </div>
      </fieldset>)}
    </div>
    <footer className={mobile ? dialogFooterCls : 'ov:mt-auto ov:flex ov:justify-end ov:gap-2'}><button type="button" className={buttonCls('ghost')} onClick={() => onApply('reset')}>{t('pivot.reset')}</button><button type="button" className={buttonCls('outline')} onClick={close}>{s('sheet.close')}</button></footer>
    </div>
    </section>
    {groupField !== null && fieldIndex.fieldsByIndex.get(groupField)?.group?.kind && <PivotGroupDialog field={fieldIndex.fieldsByIndex.get(groupField)!} date1904={model.date1904 ?? false}
      onApply={delta => Promise.resolve(onApply(delta)).then(result => result !== false)} onClose={() => setGroupField(null)} />}
    {valueSettingsDataIndex !== null && model.data[valueSettingsDataIndex] && <PivotValueSettingsDialog model={model} dataIndex={valueSettingsDataIndex}
      onApply={delta => Promise.resolve(onApply(delta)).then(result => result !== false)} onClose={() => setValueSettingsDataIndex(null)} />}
  </>
}
