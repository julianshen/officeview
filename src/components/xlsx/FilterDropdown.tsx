import { useEffect, useId, useRef, useState, type ReactElement, type CSSProperties } from 'react'
import { ArrowDownWideNarrow, ArrowUpNarrowWide, FilterX, ListX, Maximize2, Search, X } from 'lucide-react'
import type { ColumnRule, FilterSpec, SortSpec } from '../../xlsx/view/contracts'
import { FilterEngine, type ColumnClassification } from '../../xlsx/view/filter'
import { lowerDateCondition } from '../../xlsx/view/datePredicates'
import { decodeSerial } from '../../xlsx/formula/serial'
import { columnToLetters } from '../../xlsx/view/coordinates'
import type { DetectedRange } from '../../xlsx/view/rangeDetection'
import { filterWithColumn, sameFilterRange, type DraftPage, type DraftQuery, type ValueDraftAction, type ValuesDraftPort } from './controlsClient'
import { failureText, useControlLifetime, type ControlProps } from './controlUi'
import { alertCls, buttonCls, checkboxCls, footnoteCls, inputCls, progressTrackCls, inspectorPanelCls, menuItemCls, panelCls, sectionLabelCls, selectCls, separatorCls, sheetScrimCls } from '../ui/kit'
import { Icon } from '../Icon'
import { useControlMedia } from './controlMedia'
import { m } from 'motion/react'
import { popover, sheet, useMotionProps } from '../motion/presets'
import { ConditionEditor, checkLabelCls, conditionInput, fieldLabelCls, typedCondition } from './ConditionEditor'
/** `typedConditions: false` (P16, a stream without `typedFilters`): number and date conditions are not offered.
 * `headerText` returns a cell's displayed text when the viewer already holds it (the menu's title), else undefined. */
export interface FilterDropdownProps extends ControlProps { col: number; applied: FilterSpec | null; snapshotHidden?: boolean; appliedSort?: SortSpec | null; typedConditions?: boolean; headerText?: (row: number, col: number) => string | undefined }
/** P16: the title of the number or date filter choice a viewing mode does not serve. */
export const TYPED_CONDITIONS_UNAVAILABLE = "This filter isn't available in this viewing mode."
const TEXT_CONDITIONS = Object.freeze(['text'] as const)
/** Reserved height of the loaded page's controls (Previous/Next values and the
 * selected-count line) so their arrival moves nothing below them. */
const PAGE_BLOCK_CLS = 'ov:min-h-[56px] ov:coarse:min-h-[70px]'
/** Inspect is always in the tab order; it shows on row hover or focus, and always under a coarse pointer. */
const INSPECT_CLS = `${buttonCls('ghost', 'icon')} ov:shrink-0 ov:opacity-0 ov:group-hover:opacity-100 ov:group-focus-within:opacity-100 ov:coarse:opacity-100`
const ICON_CLS = 'ov:text-icon ov:shrink-0'
export function FilterDropdown(props: FilterDropdownProps): ReactElement | null {
  const bottomSheet = useControlMedia('(pointer: coarse), (max-width: 640px)')
  // The mobile sheet slides up; the desktop dropdown drops from its column.
  const motion = useMotionProps(bottomSheet ? sheet : popover)
  const methodId = useId()
  const life = useControlLifetime(props), session = useRef<ValuesDraftPort | null>(null), searchInput = useRef<HTMLInputElement>(null), changingRef = useRef(false)
  const [range, setRange] = useState<DetectedRange | null>(null), [page, setPage] = useState<DraftPage | null>(null), [query, setQuery] = useState<DraftQuery>({ text: '', offset: 0 })
  const [changing, setChanging] = useState(false), [domainClass, setDomainClass] = useState<ColumnClassification | null>(null)
  const [busy, setBusy] = useState(true), [progress, setProgress] = useState('Loading values'), [error, setError] = useState(''), [inspection, setInspection] = useState(''), [includeBlanks, setIncludeBlanks] = useState(false)
  const appliedRule = props.applied?.columns.get(props.col)
  const initial = appliedRule?.kind === 'compound' ? appliedRule.first : appliedRule && appliedRule.kind !== 'values' ? appliedRule : undefined
  const [method, setMethod] = useState<'values' | 'custom'>(initial ? 'custom' : 'values'), [first, setFirst] = useState(() => conditionInput(initial)), [second, setSecond] = useState(() => conditionInput(appliedRule?.kind === 'compound' ? appliedRule.second : undefined))
  const [compound, setCompound] = useState(appliedRule?.kind === 'compound'), [connective, setConnective] = useState<'and' | 'or'>(appliedRule?.kind === 'compound' ? appliedRule.connective : 'and')
  // Typed rules need only the domain identity, so a failed value universe
  // (quota, storage) must not hide the custom builder.
  const classification: ColumnClassification = session.current?.identity.classification ?? domainClass ?? { kind: 'loading', hasNumeric: false }
  life.dispose.current = () => { session.current?.cancel(); session.current = null }
  const noticeError = (message: string) => { setError(message); props.onNotice(message) }
  const initialize = () => {
    const job = life.begin(); changingRef.current = false; setChanging(false); setBusy(true); setError(''); setPage(null); setRange(null); setDomainClass(null)
    setMethod(initial ? 'custom' : 'values'); setFirst(conditionInput(initial)); setSecond(conditionInput(appliedRule?.kind === 'compound' ? appliedRule.second : undefined))
    setCompound(appliedRule?.kind === 'compound'); setConnective(appliedRule?.kind === 'compound' ? appliedRule.connective : 'and'); setInspection(''); setIncludeBlanks(false)
    session.current?.cancel(); session.current = null
    void (async () => {
      const resolved = await props.client.resolve(job.owner, 'filter', job.signal, undefined, props.col)
      if (!job.current()) return
      if (resolved.kind !== 'complete') { noticeError(resolved.kind === 'refused' ? failureText(resolved) : 'Source range is incomplete; retry.'); setBusy(false); return }
      if (props.col < resolved.range.c0 || props.col > resolved.range.c1) throw new RangeError('Column is outside the resolved filter range.')
      setRange(resolved)
      const domain = props.client.classify(job.owner, resolved.range, props.col, job.signal)
      setDomainClass(domain)
      if (!initial) { const kind = domain.kind === 'number' ? 'number' : domain.kind === 'date' ? 'date' : 'text'; setFirst(conditionInput(undefined, kind)); setSecond(conditionInput(undefined, kind)) }
      const rule = props.applied && sameFilterRange(props.applied.range, resolved.range) && appliedRule?.kind === 'values' ? appliedRule : null
      const port = await props.client.values(job.owner, resolved.range, props.col, rule, job.signal)
      if (!job.current()) { port.cancel(); return }
      session.current = port
      const result = await port.read({ text: '', offset: 0 }, job.signal, p => { if (job.current()) setProgress(`${p.message}: ${p.completed} / ${p.total}`) })
      if (job.current()) { setQuery({ text: '', offset: 0 }); setPage(result); setBusy(false) }
    })().catch(error => { if (job.current()) { noticeError(life.error(error)); setBusy(false) } })
  }
  useEffect(() => { if (props.open !== false) { initialize(); searchInput.current?.focus() } }, [props.open, life.ownerKey, props.col])
  const refresh = (next: DraftQuery, action?: ValueDraftAction) => {
    const port = session.current
    if (!port || changingRef.current) return
    if (action) { changingRef.current = true; setChanging(true) }
    const job = life.begin(); setBusy(true); setError(''); setQuery(next)
    void (action ? port.change(action, next, job.signal) : port.read(next, job.signal, p => { if (job.current()) setProgress(`${p.message}: ${p.completed} / ${p.total}`) }))
      .then(result => { if (job.current()) { changingRef.current = false; setChanging(false); setPage(result); setBusy(false) } }).catch(error => { if (job.current()) { changingRef.current = false; setChanging(false); noticeError(life.error(error)); setBusy(false) } })
  }
  let custom: ColumnRule | undefined, validation = method === 'custom' && classification.kind === 'loading' ? 'Column classification is pending; wait and retry.' : ''
  if (method === 'custom' && classification.kind !== 'loading') {
    try {
      const one = typedCondition(first), two = compound ? typedCondition(second) : undefined
      custom = two ? { kind: 'compound', connective, first: one, second: two } : one
      new FilterEngine(props.client.context()).compileRule(custom, classification)
    } catch (error) { validation = life.error(error) }
  }
  const periods: string[] = []
  if (method === 'custom' && custom && !validation) {
    for (const rule of custom.kind === 'compound' ? [custom.first, custom.second] : [custom]) if (rule.kind === 'datePreset') {
      const context = props.client.context(), interval = lowerDateCondition(rule, context)
      const day = (serial: number) => { const decoded = decodeSerial(serial, context.dateSystem); if ('kind' in decoded) return 'unavailable'; const { year, month, day } = decoded.civil; return `${String(year).padStart(4, '0')}-${String(month).padStart(2, '0')}-${String(day).padStart(2, '0')}` }
      periods.push(`${rule.preset}: ${day(interval.start)} through ${day(interval.end - 1)} (${context.timeZone}); re-resolved when applied.`)
    }
  }
  const typedOff = props.typedConditions === false && (classification.kind === 'number' || classification.kind === 'date')
  const conditionKinds = props.typedConditions === false ? { kinds: TEXT_CONDITIONS } : {}
  const canApply = Boolean(range) && (method === 'values' ? Boolean(page?.complete) : Boolean(custom) && !validation)
  const apply = (shortcut?: 'clear' | 'clearAll' | 'asc' | 'desc') => {
    if (busy || life.invalid || (!shortcut && !canApply)) return
    const job = life.begin(); setBusy(true); setError('')
    void (async () => {
      let outcome
      if (shortcut === 'asc' || shortcut === 'desc') {
        const detected = await props.client.resolve(job.owner, 'sort', job.signal, undefined, props.col)
        if (!job.current()) return
        if (detected.kind !== 'complete') { noticeError(detected.kind === 'refused' ? failureText(detected) : 'Source range is incomplete; retry.'); setBusy(false); return }
        outcome = await props.client.sort(job.owner, { range: detected.range, keys: [{ col: props.col, order: shortcut }], caseSensitive: props.appliedSort?.caseSensitive ?? false }, job.signal)
      } else {
        let next: FilterSpec | null
        if (shortcut === 'clearAll') next = null
        else if (shortcut === 'clear') next = props.applied ? filterWithColumn(props.applied, props.applied.range, props.col, null) : null
        else {
          const rule = method === 'values' ? await session.current!.candidate(job.signal) : custom!
          if (!job.current()) return
          next = filterWithColumn(props.applied, range!.range, props.col, rule)
        }
        outcome = await props.client.filter(job.owner, next, job.signal, p => { if (job.current()) setProgress(`${p.message}: ${p.completed} / ${p.total}`) }, !shortcut && method === 'values' ? session.current! : undefined)
      }
      if (!job.accepts(outcome)) return
      const replacement = !shortcut && props.applied && range && !sameFilterRange(props.applied.range, range.range)
      const text = shortcut === 'asc' || shortcut === 'desc' ? 'View-only sort applied; formulas unchanged.' : shortcut ? `Filter cleared.${props.snapshotHidden ? " File's saved hidden rows remain hidden." : ''}` : `${outcome.kind === 'unchanged' ? 'Filter unchanged.' : 'Filter applied.'}${replacement ? ' Previous filter range replaced.' : ''}`
      if (!life.result(outcome, text)) {
        setError(failureText(outcome as Parameters<typeof failureText>[0])); setBusy(false)
        // A stream draft whose list the server re-listed shows the new list.
        const fresh = session.current?.relisted?.()
        if (fresh) { setQuery({ text: '', offset: 0 }); setPage(fresh) }
      }
    })().catch(error => { if (job.current()) { noticeError(life.error(error)); setBusy(false) } })
  }
  if (props.open === false) return null
  const letters = columnToLetters(props.col)
  const header = range && range.range.headerRows >= 1 ? props.headerText?.(range.range.r0, props.col) : undefined
  const replacing = Boolean(range && props.applied && !sameFilterRange(props.applied.range, range.range))
  const menu = <m.div {...motion} role={props.embedded ? undefined : 'dialog'} aria-label={`Filter column ${letters}`} data-officeview-ui="filter-dropdown"
    className={bottomSheet ? panelCls('sheet') : inspectorPanelCls}
    onPointerDown={event => event.stopPropagation()} onDoubleClick={event => event.stopPropagation()}
    onKeyDown={event => {
      if ((event.ctrlKey || event.metaKey) && event.key.toLowerCase() === 'f') return
      event.stopPropagation()
      if (event.key === 'Escape') { event.preventDefault(); life.cancel() }
      else if (event.key === 'Enter' && event.target === searchInput.current) { event.preventDefault(); refresh({ ...query, offset: 0 }) }
    }} style={{ position: bottomSheet ? 'fixed' : 'relative', bottom: bottomSheet ? 0 : undefined, left: bottomSheet ? 0 : undefined, zIndex: bottomSheet ? 4 : undefined, width: bottomSheet ? '100%' : 'min(420px, calc(100vw - 16px))',
      // Embedded on desktop, the bounded grid popup is the one scroll container (no nested scroller taller than the pane).
      maxHeight: bottomSheet ? '85dvh' : props.embedded ? undefined : '80vh', overflowY: bottomSheet || !props.embedded ? 'auto' : undefined, paddingBottom: 'calc(6px + var(--officeview-safe-bottom))', '--officeview-safe-bottom': 'env(safe-area-inset-bottom, 0px)', boxSizing: 'border-box' } as CSSProperties}>
    <form className="ov:flex ov:flex-col ov:gap-1" onSubmit={event => { event.preventDefault(); apply() }}>
      <div className="ov:flex ov:items-center ov:gap-2 ov:px-2">
        <h2 className="ov:m-0 ov:flex-1 ov:min-w-0 ov:truncate ov:text-base ov:font-semibold">{header || `Column ${letters}`}</h2>
        <button type="button" aria-label="Close" className={buttonCls('ghost', 'icon')} onClick={() => life.cancel()}><Icon icon={X} name="x" /></button>
      </div>
      <div>
        <button type="button" className={menuItemCls} disabled={busy || !range || life.invalid} onClick={() => apply('asc')}><Icon icon={ArrowUpNarrowWide} name="sort-asc" className={ICON_CLS} />Sort ascending</button>
        <button type="button" className={menuItemCls} disabled={busy || !range || life.invalid} onClick={() => apply('desc')}><Icon icon={ArrowDownWideNarrow} name="sort-desc" className={ICON_CLS} />Sort descending</button>
        <div aria-hidden="true" className={separatorCls} />
        <button type="button" className={menuItemCls} disabled={busy || life.invalid} onClick={() => apply('clear')}><Icon icon={FilterX} name="filter-x" className={ICON_CLS} />Clear column</button>
        <button type="button" className={menuItemCls} disabled={busy || life.invalid} onClick={() => apply('clearAll')}><Icon icon={ListX} name="list-x" className={ICON_CLS} />Clear all filters</button>
        <div aria-hidden="true" className={separatorCls} />
      </div>
      <div>
        <label htmlFor={methodId} className={`${sectionLabelCls} ov:block`}>Filter method</label>
        <select id={methodId} aria-label="Filter method" className={selectCls} value={method} onChange={event => setMethod(event.target.value as 'values' | 'custom')}><option value="values">Values and blanks</option>{(method === 'custom' || !['loading', 'empty'].includes(classification.kind)) && <option value="custom" {...(typedOff ? { disabled: true, title: TYPED_CONDITIONS_UNAVAILABLE } : {})}>{classification.kind === 'loading' ? 'Custom filters (classification pending)' : classification.kind === 'date' ? 'Date filters' : classification.kind === 'number' ? 'Number filters' : 'Text / mixed filters'}</option>}</select>
      </div>
      {method === 'values' ? <>
        <div className="ov:relative">
          <span className="ov:absolute ov:inset-y-0 ov:left-2 ov:flex ov:items-center ov:pointer-events-none ov:text-muted"><Icon icon={Search} name="search" size={14} /></span>
          <input ref={searchInput} aria-label="Search all values" placeholder="Search values" className={`${inputCls} ov:pl-7`} disabled={changing || life.invalid} value={query.text} onChange={event => refresh({ text: event.target.value, offset: 0, wildcards: query.wildcards })} />
        </div>
        <label className={checkLabelCls}><input type="checkbox" className={checkboxCls} disabled={changing || life.invalid} checked={Boolean(query.wildcards)} onChange={event => refresh({ ...query, offset: 0, wildcards: event.target.checked })} />Search with wildcards</label>
        <p className={`${footnoteCls} ov:m-0 ov:px-2 ov:min-h-[1.3em]`}>{page?.truncated ? 'Showing first 10,000; search all values.' : ''}</p>
        <div className="ov:flex ov:gap-1">
          <button type="button" className={buttonCls('ghost', 'sm')} disabled={busy || !page || life.invalid} onClick={() => refresh(query, { kind: 'all', selected: true, includeBlanks })}>Select All</button>
          <button type="button" className={buttonCls('ghost', 'sm')} disabled={busy || !page || life.invalid} onClick={() => refresh(query, { kind: 'all', selected: false, includeBlanks })}>Deselect All</button>
        </div>
        {query.text && <label className={checkLabelCls}><input type="checkbox" className={checkboxCls} disabled={changing || life.invalid} checked={includeBlanks} onChange={event => setIncludeBlanks(event.target.checked)} />Include blanks in searched Select All</label>}
        <div className="ov:h-(--ov-menu-list-height) ov:overflow-y-auto ov:rounded-control ov:border ov:border-border ov:p-1">{page?.entries.map(entry => {
          const text = `${entry.label}${entry.kind === 'error' ? ' (error)' : ''}${entry.selected === 'pending' ? ' — selection pending' : ''}`
          return <label key={entry.ordinal} data-value-ordinal={entry.ordinal} className={`${menuItemCls} ov:group`}>
            <input type="checkbox" className={checkboxCls} aria-label={`${entry.label}${entry.kind === 'error' ? ' (error)' : ''}`} checked={entry.selected === true} disabled={busy || entry.selected === 'pending' || life.invalid}
              ref={input => { if (input) input.indeterminate = entry.selected === 'pending' }} onChange={event => refresh(query, { kind: 'toggle', ordinal: entry.ordinal, selected: event.target.checked })} />
            <span className="ov:truncate ov:min-w-0 ov:flex-1" title={text}>{text}</span>
            <button type="button" aria-label={`Inspect value ${entry.ordinal + 1}`} className={INSPECT_CLS} disabled={busy || life.invalid} onClick={() => { if (busy || life.invalid) return; const job = life.begin(); void session.current!.inspect(entry.ordinal, job.signal).then(value => { if (job.current()) setInspection(value) }).catch(error => { if (job.current()) noticeError(life.error(error)) }) }}><Icon icon={Maximize2} name="maximize" size={14} /></button>
          </label>
        })}
          {page && <label className={menuItemCls}><input type="checkbox" className={checkboxCls} aria-label="(Blanks)" checked={page.blanks} disabled={busy || life.invalid} onChange={event => refresh(query, { kind: 'blanks', selected: event.target.checked })} /><span className="ov:truncate ov:min-w-0 ov:flex-1">(Blanks)</span></label>}
        </div>
        <div className={PAGE_BLOCK_CLS}>{page && <>
          <div className="ov:flex ov:gap-1">
            <button type="button" className={buttonCls('ghost', 'sm')} disabled={busy || query.offset === 0} onClick={() => refresh({ ...query, offset: Math.max(0, query.offset - 200) })}>Previous values</button>
            <button type="button" className={buttonCls('ghost', 'sm')} disabled={busy || query.offset + 200 >= page.displayed} onClick={() => refresh({ ...query, offset: query.offset + 200 })}>Next values</button>
          </div>
          <p className={`${footnoteCls} ov:m-0 ov:px-2`}>{`${page.count.count} selected${page.count.pending ? ` · ${page.count.pending} pending` : ''}${page.count.complete ? '' : ' · list incomplete'}`}</p>
        </>}</div>
      </> : <>
        <ConditionEditor value={first} onChange={setFirst} classification={classification} index={1} invalid={Boolean(validation)} {...conditionKinds} />
        <label className={checkLabelCls}><input type="checkbox" className={checkboxCls} aria-label="Use two conditions" checked={compound} onChange={event => setCompound(event.target.checked)} />Use two conditions</label>
        {compound && <><label className={fieldLabelCls}>Combine<select aria-label="Combine conditions" className={selectCls} value={connective} onChange={event => setConnective(event.target.value as 'and' | 'or')}><option value="and">All (AND)</option><option value="or">Either (OR)</option></select></label><ConditionEditor value={second} onChange={setSecond} classification={classification} index={2} invalid={Boolean(validation)} {...conditionKinds} /></>}
        {classification.kind === 'date' && <p className={`${footnoteCls} ov:m-0 ov:px-2`}>Calendar dates in {props.client.context().timeZone}; periods include times and resolve at apply time.</p>}
      </>}
      {replacing && <p className={`${footnoteCls} ov:m-0 ov:px-2`}>OK will replace the previous filter range.</p>}
      {periods.map(period => <p key={period} className={`${footnoteCls} ov:m-0 ov:px-2`}>{period}</p>)}
      {inspection && <pre className="ov:m-0 ov:px-2 ov:text-sm ov:whitespace-pre-wrap ov:break-all">{inspection}</pre>}
      {validation && <p role="alert" className={`${alertCls} ov:m-0`}>{validation}</p>}{error && <p role="alert" className={`${alertCls} ov:m-0`}>{error}</p>}
      <div className="ov:flex ov:items-center ov:gap-2 ov:min-h-(--ov-control-height) ov:coarse:min-h-11">
        {busy && <div role="progressbar" aria-label={progress} className={`${footnoteCls} ov:px-2`}>{progress}<span aria-hidden="true" className={progressTrackCls} /></div>}
        {!busy && (!page?.complete || error) && <button type="button" className={buttonCls('outline', 'sm')} onClick={initialize}>Retry values</button>}
      </div>
      {/* OK/Cancel stay in view at the bottom of the scrolling popup. */}
      <div className="ov:flex ov:justify-end ov:gap-2 ov:px-2 ov:pt-1.5 ov:border-t ov:border-border ov:bg-surface" style={{ position: 'sticky', bottom: 'calc(-6px - var(--officeview-safe-bottom))', margin: '0 -6px calc(-6px - var(--officeview-safe-bottom))', paddingBottom: 'calc(6px + var(--officeview-safe-bottom))' }}>
        <button type="button" className={buttonCls('outline')} onClick={() => life.cancel()}>Cancel</button>
        <button type="submit" className={buttonCls('default')} disabled={busy || !canApply || life.invalid}>OK</button>
      </div>
    </form>
  </m.div>
  // The bottom sheet sits over a scrim (S5-R2): a press on it reaches nothing beneath, and its click cancels the sheet
  // as Escape does (S5-P2: on click, so the release cannot land on a cell once the scrim is gone).
  return bottomSheet ? <>
    <div aria-hidden="true" data-officeview-ui="filter-backdrop" className={sheetScrimCls}
      onPointerDown={event => { event.stopPropagation(); event.preventDefault() }} onClick={() => life.cancel()} />
    {menu}
  </> : menu
}
