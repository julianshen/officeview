/** Accessible, bounded Group dialog for Task 37 (lazy pivots chunk). */
import { useEffect, useRef, useState, type ReactElement, type KeyboardEvent } from 'react'
import type { PivotDelta } from './pivotClient'
import type { PivotDateGroupPeriod } from '../../../xlsx/pivots/session/delta'
import type { PivotMenuField } from './pivotClient'
import type { SheetNotice } from '../sheetWords'
import { pivotError, pivotPlain } from './pivotWords'
import { usePivotText } from './usePivotText'
import { fieldLabelCls } from '../ConditionEditor'
import { buttonCls, checkboxCls, dialogBackdropCls, dialogFooterCls, dialogPanelCls, dialogTitleCls, errorAlertCls, inputCls, menuItemCls, sectionLabelCls } from '../../ui/kit'
import { decodeSerial, encodeCivil } from '../../../xlsx/formula/serial'

export interface PivotGroupDialogProps {
  field: PivotMenuField
  date1904: boolean
  onApply: (delta: Extract<PivotDelta, { kind: 'groupDate' | 'groupNumber' }>) => Promise<boolean>
  onClose: () => void
}
const PERIODS: readonly PivotDateGroupPeriod[] = ['seconds', 'minutes', 'hours', 'days', 'months', 'quarters', 'years']
/** The Tab trap's stops: every enabled control, the checkboxes included (restyle stage 3). */
const FOCUSABLE = 'button, input, select, [tabindex]:not([tabindex="-1"])'
/** A fieldset: a column under its section label, with no native frame. */
const GROUP_CLS = 'ov:m-0 ov:p-0 ov:border-0 ov:min-w-0 ov:flex ov:flex-col ov:gap-1'
const FIELD_CLS = fieldLabelCls
const ERROR_CLS = `${errorAlertCls} ov:m-0`
const dateInput = (serial: number | undefined, date1904: boolean): string => {
  if (serial === undefined || !Number.isFinite(serial)) return ''
  const decoded = decodeSerial(serial, date1904 ? '1904' : '1900')
  return 'civil' in decoded ? `${String(decoded.civil.year).padStart(4, '0')}-${String(decoded.civil.month).padStart(2, '0')}-${String(decoded.civil.day).padStart(2, '0')}` : ''
}
const dateSerial = (text: string, date1904: boolean): number => {
  const match = /^(\d{4})-(\d{2})-(\d{2})$/.exec(text)
  if (!match) throw new RangeError('Enter a date in YYYY-MM-DD format.')
  const date = new Date(Date.UTC(Number(match[1]), Number(match[2]) - 1, Number(match[3])))
  if (date.toISOString().slice(0, 10) !== text) throw new RangeError('Enter a valid calendar date.')
  const serial = encodeCivil({ year: Number(match[1]), month: Number(match[2]), day: Number(match[3]) }, date1904 ? '1904' : '1900')
  if (typeof serial !== 'number') throw new RangeError('Enter a valid calendar date.')
  return serial
}
export function PivotGroupDialog({ field, date1904, onApply, onClose }: PivotGroupDialogProps): ReactElement {
  const root = useRef<HTMLDivElement>(null), opener = useRef<HTMLElement | null>(null)
  const { t, s, tag, said } = usePivotText()
  const info = field.group!
  const isDate = info.kind === 'date'
  const [periods, setPeriods] = useState<PivotDateGroupPeriod[]>(() => [...(info.date?.periods ?? [])])
  const [autoStart, setAutoStart] = useState(info.date?.autoStart ?? info.number?.autoStart ?? true)
  const [autoEnd, setAutoEnd] = useState(info.date?.autoEnd ?? info.number?.autoEnd ?? true)
  const [startDate, setStartDate] = useState(dateInput(info.date?.startDate ?? info.bounds?.min, date1904))
  const [endDate, setEndDate] = useState(dateInput(info.date?.endDate ?? info.bounds?.max, date1904))
  const [startNumber, setStartNumber] = useState(String(info.number?.start ?? info.bounds?.min ?? ''))
  const [endNumber, setEndNumber] = useState(String(info.number?.end ?? info.bounds?.max ?? ''))
  const [by, setBy] = useState(String(info.number?.by ?? 1)), [days, setDays] = useState(String(info.date?.daysInterval ?? 1))
  const [error, setError] = useState<SheetNotice | null>(null), [busy, setBusy] = useState(false)
  useEffect(() => {
    opener.current = document.activeElement instanceof HTMLElement ? document.activeElement : null
    root.current?.querySelector<HTMLElement>('input,button')?.focus()
    return () => opener.current?.focus()
  }, [])
  const onKeyDown = (event: KeyboardEvent<HTMLDivElement>) => {
    event.stopPropagation()
    if (event.key === 'Escape') { event.preventDefault(); onClose(); return }
    if (event.key === 'Tab') {
      const nodes = [...(root.current?.querySelectorAll<HTMLElement>(FOCUSABLE) ?? [])].filter(node => !(node as HTMLInputElement).disabled)
      if (!nodes.length) return
      const first = nodes[0]!, last = nodes[nodes.length - 1]!
      if (event.shiftKey && document.activeElement === first) { event.preventDefault(); last.focus() }
      else if (!event.shiftKey && document.activeElement === last) { event.preventDefault(); first.focus() }
    }
  }
  const apply = async () => {
    try {
      setError(null); setBusy(true)
      if (isDate) {
        const selected = PERIODS.filter(period => periods.includes(period))
        if (!selected.length) throw new RangeError('Choose at least one date period.')
        if (selected.includes('days') && selected.length > 1 && Number(days) !== 1) throw new RangeError('Number of days must be 1 when Days is combined with another period.')
        const daysInterval = selected.includes('days') ? Number(days) : 1
        const start = autoStart ? undefined : dateSerial(startDate, date1904), end = autoEnd ? undefined : dateSerial(endDate, date1904)
        if (start !== undefined && end !== undefined && start > end) throw new RangeError('Starting at must not be after Ending at.')
        if (selected.includes('days') && (!Number.isInteger(daysInterval) || daysInterval < 1 || daysInterval > 32767)) throw new RangeError('Number of days must be between 1 and 32767.')
        const result = await onApply({ kind: 'groupDate', field: info.baseField, periods: selected, ...(start !== undefined ? { startDate: start } : {}), ...(end !== undefined ? { endDate: end } : {}), daysInterval })
        if (result) onClose()
        else setError(pivotPlain('pivot.groupFailed'))
      } else {
        const start = autoStart ? undefined : Number(startNumber), end = autoEnd ? undefined : Number(endNumber), interval = Number(by)
        if (start !== undefined && !Number.isFinite(start) || end !== undefined && !Number.isFinite(end)) throw new RangeError('Enter finite numeric bounds.')
        if (start !== undefined && end !== undefined && start > end) throw new RangeError('Starting at must not be greater than Ending at.')
        if (!Number.isFinite(interval) || interval <= 0) throw new RangeError('By must be greater than zero.')
        const result = await onApply({ kind: 'groupNumber', field: info.baseField, ...(start !== undefined ? { start } : {}), ...(end !== undefined ? { end } : {}), by: interval })
        if (result) onClose()
        else setError(pivotPlain('pivot.groupFailed'))
      }
    } catch (cause) { setError(pivotError(cause, 'pivot.badGroup')) }
    finally { setBusy(false) }
  }
  return <div ref={root} role="dialog" aria-modal="true" aria-labelledby="pivot-group-title" data-officeview-ui="pivot-group-dialog" lang={tag} onKeyDown={onKeyDown}
    onPointerDown={event => event.stopPropagation()} className={dialogBackdropCls}>
    <section className={dialogPanelCls}>
      {/* The panel scrolls; the column is an inner box, so the sticky footer meets the panel's bottom edge. */}
      <div className="ov:flex ov:flex-col ov:gap-3">
        <h2 id="pivot-group-title" className={`${dialogTitleCls} ov:truncate`} title={t('pivot.groupTitle', { name: field.name })}>{t('pivot.groupTitle', { name: field.name })}</h2>
        <fieldset className={GROUP_CLS}><legend className={sectionLabelCls}>{t('pivot.startAt')}</legend><label className={menuItemCls}><input type="checkbox" className={checkboxCls} checked={autoStart} onChange={event => setAutoStart(event.target.checked)} /> {t('pivot.auto')}</label><input aria-label={t('pivot.startAt')} type={isDate ? 'date' : 'number'} className={inputCls} disabled={autoStart} value={isDate ? startDate : startNumber} onChange={event => isDate ? setStartDate(event.target.value) : setStartNumber(event.target.value)} /></fieldset>
        <fieldset className={GROUP_CLS}><legend className={sectionLabelCls}>{t('pivot.endAt')}</legend><label className={menuItemCls}><input type="checkbox" className={checkboxCls} checked={autoEnd} onChange={event => setAutoEnd(event.target.checked)} /> {t('pivot.auto')}</label><input aria-label={t('pivot.endAt')} type={isDate ? 'date' : 'number'} className={inputCls} disabled={autoEnd} value={isDate ? endDate : endNumber} onChange={event => isDate ? setEndDate(event.target.value) : setEndNumber(event.target.value)} /></fieldset>
        {isDate ? <fieldset className={GROUP_CLS}><legend className={sectionLabelCls}>{t('pivot.by')}</legend>{PERIODS.map(period => <label key={period} className={menuItemCls}><input type="checkbox" className={checkboxCls} checked={periods.includes(period)} onChange={event => setPeriods(old => event.target.checked ? [...old, period] : old.filter(item => item !== period))} /> {t(`pivot.${period}`)}</label>)}
          <label className={FIELD_CLS}>{t('pivot.dayCount')} <input aria-label={t('pivot.dayCount')} type="number" min="1" max="32767" disabled={periods.length !== 1 || periods[0] !== 'days'} className={inputCls} value={days} onChange={event => setDays(event.target.value)} /></label></fieldset>
          : <label className={FIELD_CLS}>{t('pivot.by')} <input aria-label={t('pivot.by')} type="number" min="0.000000000001" className={inputCls} value={by} onChange={event => setBy(event.target.value)} /></label>}
        {error && <p role="alert" className={ERROR_CLS}>{said(error)}</p>}
        <div className={dialogFooterCls}><button type="button" className={buttonCls('outline')} onClick={onClose}>{s('sheet.cancel')}</button><button type="button" className={buttonCls('default')} disabled={busy} onClick={() => void apply()}>{s('sheet.ok')}</button></div>
      </div>
    </section>
  </div>
}
