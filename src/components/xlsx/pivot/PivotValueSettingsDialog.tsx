/** Accessible, bounded Value Field Settings dialog (Task 36, spec §6.7, Ruling S4-H, S4-I). */
import { useEffect, useMemo, useRef, useState, type KeyboardEvent, type ReactElement } from 'react'
import type { PivotDelta, PivotMenuModel } from './pivotClient'
import type { PivotDataFunction, PivotValueShowAs } from '../../../xlsx/pivots/session/delta'
import { ZH_TW_CAPTIONS } from '../../../xlsx/pivots/session/captions'
import { PIVOT_FUNCTION_NAMES } from '../../../xlsx/pivots/session/functionNames'
import { fieldLabelCls } from '../ConditionEditor'
import { buttonCls, dialogBackdropCls, dialogFooterCls, dialogPanelCls, dialogTitleCls, errorAlertCls, inputCls, menuItemCls, radioCls, sectionLabelCls, selectCls, tabCls } from '../../ui/kit'
import { useRovingFocus } from '../../ui/menu'
import type { SheetNotice } from '../sheetWords'
import { pivotError, pivotNotice, pivotPlain } from './pivotWords'
import { usePivotText } from './usePivotText'

type SettingsTab = 'summary' | 'showAs'
const TABS = [['summary', 'pivot.summarize'], ['showAs', 'pivot.showAs']] as const satisfies readonly (readonly [SettingsTab, string])[]
const FIELD_CLS = fieldLabelCls
const ERROR_CLS = `${errorAlertCls} ov:m-0`
/** The read-only Source Name: the kit input on the hover fill in place of the field fill (ruling S3-R1). */
const SOURCE_NAME_CLS = inputCls.replace('ov:bg-field', 'ov:bg-hover')

// Built-in number-format presets offered in Value Field Settings (Ruling S4-I):
/** A format code names itself; the formats with a name of their own take it from the messages (`FORMAT_NAMES`). */
export const PIVOT_VALUE_NUMFMT_PRESETS: ReadonlyArray<{ readonly numFmtId: number; readonly label: string; readonly sample: string }> = [
  { numFmtId: 0, label: 'General', sample: '1234.5' },
  { numFmtId: 1, label: '0', sample: '1235' },
  { numFmtId: 2, label: '0.00', sample: '1234.50' },
  { numFmtId: 3, label: '#,##0', sample: '1,235' },
  { numFmtId: 4, label: '#,##0.00', sample: '1,234.50' },
  { numFmtId: 9, label: '0%', sample: '12%' },
  { numFmtId: 10, label: '0.00%', sample: '12.35%' },
  { numFmtId: 11, label: '0.00E+00', sample: '1.23E+03' },
  { numFmtId: 14, label: 'yyyy-mm-dd', sample: '2024-03-15' },
  { numFmtId: 37, label: '#,##0;(#,##0)', sample: '(1,235)' },
  { numFmtId: 38, label: '#,##0;[Red](#,##0)', sample: '(1,235)' },
  { numFmtId: 39, label: '#,##0.00;(#,##0.00)', sample: '(1,234.50)' },
  { numFmtId: 40, label: '#,##0.00;[Red](#,##0.00)', sample: '(1,234.50)' },
  { numFmtId: 44, label: 'Accounting', sample: '$ 1,234.50' },
  { numFmtId: 49, label: 'Text (@)', sample: '1234.5' },
]
const FORMAT_NAMES = new Map([[0, 'pivot.formatGeneral'], [44, 'pivot.formatAccounting'], [49, 'pivot.formatText']] as const)

export interface PivotValueSettingsDialogProps {
  model: PivotMenuModel
  dataIndex: number
  onApply: (delta: Extract<PivotDelta, { kind: 'valueSettings' }>) => Promise<boolean>
  onClose: () => void
}

const FUNCTIONS = [
  { fn: 'sum', text: 'pivot.fnSum' },
  { fn: 'count', text: 'pivot.fnCount' },
  { fn: 'average', text: 'pivot.fnAverage' },
  { fn: 'max', text: 'pivot.fnMax' },
  { fn: 'min', text: 'pivot.fnMin' },
  { fn: 'product', text: 'pivot.fnProduct' },
  { fn: 'countNums', text: 'pivot.fnCountNums' },
  { fn: 'stdDev', text: 'pivot.fnStdDev' },
  { fn: 'stdDevp', text: 'pivot.fnStdDevp' },
  { fn: 'var', text: 'pivot.fnVar' },
  { fn: 'varp', text: 'pivot.fnVarp' },
] as const satisfies readonly { fn: PivotDataFunction; text: string }[]

const SHOW_AS_MODES = [
  { mode: 'normal', text: 'pivot.asNormal' },
  { mode: 'difference', text: 'pivot.asDifference' },
  { mode: 'percent', text: 'pivot.asPercent' },
  { mode: 'percentDiff', text: 'pivot.asPercentDiff' },
  { mode: 'runTotal', text: 'pivot.asRunTotal' },
  { mode: 'percentOfRow', text: 'pivot.asOfRow' },
  { mode: 'percentOfCol', text: 'pivot.asOfCol' },
  { mode: 'percentOfTotal', text: 'pivot.asOfTotal' },
  { mode: 'index', text: 'pivot.asIndex' },
  { mode: 'percentOfParent', text: 'pivot.asOfParent' },
  { mode: 'percentOfParentRow', text: 'pivot.asOfParentRow' },
  { mode: 'percentOfParentCol', text: 'pivot.asOfParentCol' },
  { mode: 'percentOfRunningTotal', text: 'pivot.asRunPercent' },
  { mode: 'rankAscending', text: 'pivot.asRankAsc' },
  { mode: 'rankDescending', text: 'pivot.asRankDesc' },
] as const satisfies readonly { mode: PivotValueShowAs; text: string }[]

export const requiresBaseField = (mode: PivotValueShowAs): boolean =>
  ['percentOfParent', 'difference', 'percent', 'percentDiff', 'runTotal', 'percentOfRunningTotal', 'rankAscending', 'rankDescending'].includes(mode)

export const requiresBaseItem = (mode: PivotValueShowAs): boolean =>
  ['difference', 'percent', 'percentDiff'].includes(mode)

export function isZhTwLocale(model: PivotMenuModel): boolean {
  const hasZhTwDataField = model.data.some(d => {
    const fieldMeta = model.fields.find(f => f.index === d.field)
    const fieldName = fieldMeta?.name ?? ''
    const pattern = ZH_TW_CAPTIONS[`dataField:${d.fn}`]
    const expected = pattern?.replace('{field}', fieldName)
    return d.name && expected && (d.name === expected || d.name.startsWith(expected))
  })
  if (hasZhTwDataField) return true
  if (/^樞紐分析表\d*$/.test(model.name)) return true
  const isCustomZhTwName = /[\u4e00-\u9fa5]/.test(model.name)
  if (isCustomZhTwName) {
    const hasContradictoryDataField = model.data.some(d => {
      if (!d.name) return false
      if (/^(Sum|Count|Average|Max|Min|Product|StdDev|StdDevp|Var|Varp) of /i.test(d.name)) return true
      return !/[\u4e00-\u9fa5]/.test(d.name)
    })
    return !hasContradictoryDataField
  }
  return false
}

export function isAutoCaption(name: string, fn: PivotDataFunction, fieldName: string, isZhTw: boolean): boolean {
  if (!name) return false
  if (isZhTw) {
    const pattern = ZH_TW_CAPTIONS[`dataField:${fn}`]
    if (pattern) {
      const base = pattern.replace('{field}', fieldName)
      const escaped = base.replace(/[.*+?^${}()|[\]\\]/g, '\\$&')
      return new RegExp(`^${escaped}(\\d+)?$`).test(name)
    }
  }
  return false
}

export function defaultCaptionFor(model: PivotMenuModel, _currentName: string, fieldName: string, fn: PivotDataFunction): string {
  const isZhTw = isZhTwLocale(model)
  if (isZhTw) {
    const pattern = ZH_TW_CAPTIONS[`dataField:${fn}`]
    if (pattern) return pattern.replace('{field}', fieldName)
  }
  return `${PIVOT_FUNCTION_NAMES[fn] ?? fn} of ${fieldName}`
}

export function PivotValueSettingsDialog({ model, dataIndex, onApply, onClose }: PivotValueSettingsDialogProps): ReactElement {
  const { t, s, tag, said } = usePivotText()
  const root = useRef<HTMLDivElement>(null)
  const opener = useRef<HTMLElement | null>(null)

  const currentData = model.data[dataIndex]
  const sourceFieldMeta = model.fields.find(f => f.index === currentData?.field)
  const isCalculated = Boolean(sourceFieldMeta?.calculated)

  const isZhTw = isZhTwLocale(model)
  const isAuto = isAutoCaption(currentData?.name ?? '', currentData?.fn ?? 'sum', sourceFieldMeta?.name ?? '', isZhTw)

  const [activeTab, setActiveTab] = useState<SettingsTab>('summary')
  const tablist = useRef<HTMLDivElement>(null)
  const roveTabs = useRovingFocus(tablist, { orientation: 'horizontal', selector: '[role=tab]' })
  // Automatic activation (restyle stage 3, change c): an arrow, Home or End moves focus to a tab and selects it.
  const onTabsKeyDown = (event: KeyboardEvent<HTMLDivElement>) => {
    roveTabs(event)
    if (!event.defaultPrevented) return
    const next = TABS.find(([id]) => id === (document.activeElement as HTMLElement | null)?.dataset.tab)
    if (next) setActiveTab(next[0])
  }
  const [customName, setCustomName] = useState(currentData?.name ?? '')
  const [nameTouched, setNameTouched] = useState(!isAuto)
  const [fn, setFn] = useState<PivotDataFunction>(isCalculated ? 'sum' : (currentData?.fn ?? 'sum'))
  const [showAs, setShowAs] = useState<PivotValueShowAs>(currentData?.showAs ?? 'normal')

  const availableBaseFields = useMemo(() => {
    if (showAs === 'percentOfParent') {
      return model.fields.filter(f => model.rows.includes(f.index) && f.index !== -2)
    }
    return model.fields.filter(f => (model.rows.includes(f.index) || model.cols.includes(f.index)) && f.index !== -2)
  }, [model.fields, model.rows, model.cols, showAs])

  const initialBaseField = currentData?.baseField !== undefined && currentData.baseField !== -1
    ? currentData.baseField
    : (availableBaseFields[0]?.index ?? 0)
  const [baseField, setBaseField] = useState<number>(initialBaseField)

  const chosenBaseFieldMeta = model.fields.find(f => f.index === baseField)
  const [baseItem, setBaseItem] = useState<number>(currentData?.baseItem ?? 1048828)
  const [baseItemSearch, setBaseItemSearch] = useState('')
  const baseItemChoices = useMemo(() => {
    const items = chosenBaseFieldMeta?.items ?? []
    const query = baseItemSearch.trim().toLocaleLowerCase()
    const choices: typeof items = []
    if (!query) choices.push(...items.slice(0, 100))
    else {
      for (const item of items) {
        if (item.label.toLocaleLowerCase().includes(query)) choices.push(item)
        if (choices.length === 100) break
      }
    }
    if (baseItem >= 0 && !choices.some(item => item.index === baseItem)) {
      const selected = items.find(item => item.index === baseItem)
      if (selected) choices.length < 100 ? choices.push(selected) : choices.splice(99, 1, selected)
    }
    return choices
  }, [chosenBaseFieldMeta?.items, baseItemSearch, baseItem])

  const [numFmtId, setNumFmtId] = useState<string>(
    currentData?.numFmtId !== undefined ? String(currentData.numFmtId) : ''
  )
  const [error, setError] = useState<SheetNotice | null>(null)
  const [busy, setBusy] = useState(false)

  useEffect(() => {
    opener.current = document.activeElement instanceof HTMLElement ? document.activeElement : null
    root.current?.querySelector<HTMLElement>('button:not(:disabled),input:not(:disabled),select:not(:disabled)')?.focus()
    return () => opener.current?.focus()
  }, [])

  const onKeyDown = (event: KeyboardEvent<HTMLDivElement>) => {
    event.stopPropagation()
    if (event.key === 'Escape') {
      event.preventDefault()
      onClose()
      return
    }
    if (event.key === 'Tab') {
      const nodes = [...(root.current?.querySelectorAll<HTMLElement>('button:not(:disabled),input:not(:disabled),select:not(:disabled)') ?? [])]
      if (!nodes.length) return
      const first = nodes[0]!
      const last = nodes[nodes.length - 1]!
      if (event.shiftKey && document.activeElement === first) {
        event.preventDefault()
        last.focus()
      } else if (!event.shiftKey && document.activeElement === last) {
        event.preventDefault()
        first.focus()
      }
    }
  }

  const onSelectFunction = (nextFn: PivotDataFunction) => {
    setFn(nextFn)
    if (!nameTouched) {
      setCustomName(defaultCaptionFor(model, currentData?.name ?? '', sourceFieldMeta?.name ?? '', nextFn))
    }
  }

  const apply = async () => {
    try {
      setError(null)
      const trimmed = customName.trim()
      const canOmitName = isZhTw && !nameTouched
      if (!canOmitName && !trimmed) {
        setError(pivotPlain('pivot.noName'))
        return
      }
      if (!canOmitName) {
        const otherNames = model.data.filter((_, i) => i !== dataIndex).map(d => d.name).filter(Boolean)
        if (otherNames.some(n => n.toLowerCase() === trimmed.toLowerCase())) {
          setError(pivotNotice(`A data field named "${trimmed}" already exists.`))
          return
        }
      }

      setBusy(true)
      const currentFn = currentData?.fn ?? 'sum'
      const fnChanged = fn !== currentFn
      const delta: Extract<PivotDelta, { kind: 'valueSettings' }> = {
        kind: 'valueSettings',
        dataIndex,
        ...(fnChanged ? { fn } : {}),
        showAs,
        ...(!canOmitName ? { name: trimmed } : {}),
        numFmtId: numFmtId === '' ? null : Number(numFmtId),
        ...(requiresBaseField(showAs) ? { baseField } : {}),
        ...(requiresBaseItem(showAs) ? { baseItem } : {}),
      }

      const success = await onApply(delta)
      if (success) {
        onClose()
      } else {
        setError(pivotPlain('pivot.settingsFailed'))
      }
    } catch (cause) {
      setError(pivotError(cause, 'pivot.badSettings'))
    } finally {
      setBusy(false)
    }
  }

  const allowedFunctions = isCalculated ? FUNCTIONS.filter(f => f.fn === 'sum') : FUNCTIONS
  const allowedShowAs = isCalculated ? SHOW_AS_MODES.filter(m => m.mode === 'normal' || m.mode === 'percentOfTotal') : SHOW_AS_MODES

  return (
    <div
      ref={root}
      role="dialog"
      aria-modal="true"
      aria-labelledby="pivot-value-settings-title"
      data-officeview-ui="pivot-value-settings-dialog"
      lang={tag}
      onKeyDown={onKeyDown}
      onPointerDown={event => event.stopPropagation()}
      className={dialogBackdropCls}
    >
      <section className={dialogPanelCls}>
        {/* The panel scrolls; the column is an inner box, so the sticky footer meets the panel's bottom edge. */}
        <div className="ov:flex ov:flex-col ov:gap-3">
          <h2 id="pivot-value-settings-title" className={dialogTitleCls}>{t('pivot.valueTitle')}</h2>

          <label className={FIELD_CLS}>
            {t('pivot.sourceName')}
            <input type="text" readOnly disabled value={sourceFieldMeta?.name ?? ''} className={SOURCE_NAME_CLS} />
          </label>

          <label className={FIELD_CLS}>
            {t('pivot.customName')}
            <input
              aria-label={t('pivot.customName')}
              type="text"
              value={customName}
              onChange={event => {
                setNameTouched(true)
                setCustomName(event.target.value)
              }}
              className={inputCls}
            />
          </label>

          <div ref={tablist} role="tablist" aria-label={t('pivot.settingsTabs')} onKeyDown={onTabsKeyDown} className="ov:flex ov:gap-1 ov:border-b ov:border-border">
            {TABS.map(([id, title]) => (
              <button
                key={id}
                type="button"
                role="tab"
                data-tab={id}
                aria-selected={activeTab === id}
                tabIndex={activeTab === id ? 0 : -1}
                onClick={() => setActiveTab(id)}
                className={tabCls(activeTab === id)}
              >
                {t(title)}
              </button>
            ))}
          </div>

          {activeTab === 'summary' && (
            <div role="tabpanel" aria-label={t('pivot.summarize')}>
              <fieldset className="ov:m-0 ov:p-0 ov:border-0 ov:min-w-0 ov:flex ov:flex-col">
                <legend className={sectionLabelCls}>{t('pivot.summarizeBy')}</legend>
                <div className="ov:max-h-(--ov-menu-list-height) ov:overflow-y-auto ov:rounded-control ov:border ov:border-border ov:p-1">
                  {allowedFunctions.map(item => (
                    <label key={item.fn} className={menuItemCls}>
                      <input
                        type="radio"
                        name="summaryFunction"
                        value={item.fn}
                        checked={fn === item.fn}
                        onChange={() => onSelectFunction(item.fn)}
                        className={radioCls}
                      />
                      {t(item.text)}
                    </label>
                  ))}
                </div>
              </fieldset>
            </div>
          )}

          {activeTab === 'showAs' && (
            <div role="tabpanel" aria-label={t('pivot.showAs')} className="ov:flex ov:flex-col ov:gap-3">
              <label className={FIELD_CLS}>
                {t('pivot.showValuesAs')}
                <select
                  aria-label={t('pivot.showValuesAs')}
                  value={showAs}
                  onChange={event => setShowAs(event.target.value as PivotValueShowAs)}
                  className={selectCls}
                >
                  {allowedShowAs.map(item => (
                    <option key={item.mode} value={item.mode}>{t(item.text)}</option>
                  ))}
                </select>
              </label>

              {requiresBaseField(showAs) && (
                <label className={FIELD_CLS}>
                  {t('pivot.baseField')}
                  <select
                    aria-label={t('pivot.baseField')}
                    value={baseField}
                    onChange={event => setBaseField(Number(event.target.value))}
                    className={selectCls}
                  >
                    {availableBaseFields.map(field => (
                      <option key={field.index} lang={tag && ''} value={field.index}>{field.name}</option>
                    ))}
                  </select>
                </label>
              )}

              {requiresBaseItem(showAs) && (
                <div className={FIELD_CLS}>
                  <label htmlFor="ov-pivot-base-item-search">{t('pivot.searchBase')}</label>
                  <input
                    id="ov-pivot-base-item-search"
                    aria-label={t('pivot.searchBase')}
                    type="search"
                    value={baseItemSearch}
                    onChange={event => setBaseItemSearch(event.target.value)}
                    className={inputCls}
                  />
                  <select
                    aria-label={t('pivot.baseItem')}
                    value={baseItem}
                    onChange={event => setBaseItem(Number(event.target.value))}
                    onKeyDown={event => {
                      if (event.key !== 'ArrowDown' && event.key !== 'ArrowUp') return
                      const choices = [1048828, 1048829, ...baseItemChoices.map(item => item.index)]
                      const current = choices.indexOf(baseItem)
                      const direction = event.key === 'ArrowDown' ? 1 : -1
                      const next = (current + direction + choices.length) % choices.length
                      event.preventDefault()
                      setBaseItem(choices[next]!)
                    }}
                    className={selectCls}
                  >
                    <option value={1048828}>{t('pivot.previous')}</option>
                    <option value={1048829}>{t('pivot.next')}</option>
                    {baseItemChoices.map(item => (
                      <option key={item.index} lang={item.label ? tag && '' : undefined} value={item.index}>{item.label || t('pivot.blank')}</option>
                    ))}
                  </select>
                </div>
              )}
            </div>
          )}

          <label className={FIELD_CLS}>
            {t('pivot.numberFormat')}
            <select
              aria-label={t('pivot.numberFormat')}
              value={numFmtId}
              onChange={event => setNumFmtId(event.target.value)}
              className={selectCls}
            >
              <option value="">{t('pivot.noFormat')}</option>
              {PIVOT_VALUE_NUMFMT_PRESETS.map(preset => {
                const named = FORMAT_NAMES.get(preset.numFmtId as 0)
                return <option key={preset.numFmtId} value={preset.numFmtId}>
                  {named ? t(named) : preset.label} ({preset.sample})
                </option>
              })}
              {currentData?.numFmtId !== undefined && currentData.numFmtId >= 164 && (
                <option value={currentData.numFmtId}>
                  {t('pivot.savedFormat', { id: currentData.numFmtId })}
                </option>
              )}
            </select>
          </label>

          {error && <p role="alert" className={ERROR_CLS}>{said(error)}</p>}

          <div className={dialogFooterCls}>
            <button type="button" className={buttonCls('outline')} onClick={onClose}>
              {s('sheet.cancel')}
            </button>
            <button type="button" className={buttonCls('default')} disabled={busy} onClick={() => void apply()}>
              {s('sheet.ok')}
            </button>
          </div>
        </div>
      </section>
    </div>
  )
}
