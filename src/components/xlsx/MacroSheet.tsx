import { Fragment, useCallback, useContext, useLayoutEffect, useMemo, useRef, useState, type CSSProperties, type MouseEvent, type ReactElement, type ReactNode } from 'react'
import { controlBox, controlsFor, type Binding } from '../../xlsx/vba/bindings'
import type { ViewportSize } from '../../xlsx/view/scrollWindow'
import { paneRegions, type PaneRect, type PaneRegion } from '../../xlsx/view/frozenPanes'
import type { GridSelectionPart, ScrollWindow } from '../../xlsx/view/contracts'
import { MAX_PROJECT } from '../../core/vba/compound'
import { readProject, type VbaModule } from '../../core/vba/source'
import type { ProjectReader } from '../../core/vba/access'
import { BATCH, CHAIN, DEPENDENT, chainLimits, rowLimits, type GridPick, validPick } from '../../worker/vba/wire'
import { dispatchOnce } from '../../worker/vba/host'
import { WorkbookSnapshot, type Address, type Invocation, type Overlay, type ProcedureChoice } from '../../xlsx/vba/overlay'
import { columnToLetters } from '../../xlsx/view/coordinates'
import type { XlsxDocument, XlsxDrawing } from '../../xlsx/types'
import { macroRun } from '../../i18n/en/macroRun'
import { TextContext, useText } from '../../i18n/react'

/** Holds the place of a list of cells or a sheet name in a message. The panel puts the marked-up names there. */
const AT = '\uE000'
type CellsKey = { [K in keyof typeof macroRun]: (typeof macroRun)[K] extends (args: { cells: string }) => string ? K : never }[keyof typeof macroRun]
/** What the status line says: a message, or the technical name of a fault. */
type Status = '' | { [K in keyof typeof macroRun]: (typeof macroRun)[K] extends string ? K : never }[keyof typeof macroRun] | { detail: string }

function addressList(addresses: readonly string[]) {
  // Local A1 references contain only ASCII letters, digits and colons.
  if (!addresses.some(address => /[!\[]/.test(address))) return addresses.join(', ')
  return addresses.map((address, index) => <span key={index}>
    {index > 0 && ', '}<bdi dir="ltr" style={{ whiteSpace: 'pre-wrap' }}>{address}</bdi>
  </span>)
}

interface Source { modules: VbaModule[]; choices: ProcedureChoice[]; snapshot: WorkbookSnapshot }
interface Cursor { sheet: number; cell?: Address; pick?: GridPick }

// Copy the source coordinates. No selection or UI object crosses into a worker.
export function gridPick(row?: number, col?: number, part?: GridSelectionPart): GridPick | undefined {
  if (row === undefined || col === undefined || !part || part.rows.kind !== 'intervals' ||
    part.rows.intervals.length !== 1 || part.cols.length !== 1) return
  const { r0, r1 } = part.rows.intervals[0], { c0, c1 } = part.cols[0]
  const pick: GridPick = [row + 1, col + 1, r0 + 1, c0 + 1, r1 + 1, c1 + 1]
  return validPick(pick) ? pick : undefined
}

function selectionSummary([r, c, top, left, bottom, right]: GridPick) {
  const cell = (row: number, col: number) => columnToLetters(col - 1) + row
  const first = cell(top, left), last = cell(bottom, right)
  return { cell: cell(r, c), range: first + (first === last ? '' : ':' + last) }
}

export type MacroLayer = (sheet: number, scroll: ScrollWindow, viewport: ViewportSize, sized?: readonly XlsxDrawing[]) => ReactElement | null
interface Props {
  doc: XlsxDocument
  title?: string
  read: ProjectReader
  children: (model: XlsxDocument, cursor: (sheet: number, row?: number, col?: number, part?: GridSelectionPart) => void, layer: MacroLayer) => ReactElement
}

// Textual discovery is just a menu hint. Each click starts a fresh worker
// which must parse, bind and validate the target and every reachable dependency.
async function discover(doc: XlsxDocument, read: ProjectReader): Promise<Source> {
  const snapshot = new WorkbookSnapshot(doc)
  const project = readProject(await read(MAX_PROJECT), true)
  if (project.protected) throw new Error('Project locked or protection unknown.')
  const modules = project.modules.filter(m => m.kind === 'standard')
  const choices: ProcedureChoice[] = []
  const names = new Set<string>()
  let bytes = 0
  for (const [index, module] of modules.entries()) {
    bytes += new TextEncoder().encode(module.text).length
    const unit = module.name.toLowerCase()
    if (names.has(unit) || !/^[a-z][a-z0-9_]{0,254}$/.test(unit) || bytes > 1048576) throw new Error('Unsupported module inventory.')
    names.add(unit)
    const declarations = /^[ \t]*(?:public[ \t]+)?(sub|function)[ \t]+([a-z][a-z0-9_]{0,254})[ \t]*(?:\(([^()\r\n]*)\))?[ \t]*(?:as[ \t]+(?:integer|long|double|currency|boolean|string|variant|date)[ \t]*)?(?:'[^\r\n]*)?$/gim
    // Mask quoted defaults for discovery only. Parentheses within a string
    // do not close the parameter list. The worker still receives the original.
    const headers = module.text.replace(/"[^"\r\n]*"/g, '""')
    for (const m of headers.matchAll(declarations)) {
      const fn = m[1].toLowerCase() === 'function'
      // Formula arguments cross the worker boundary as values. Only a
      // local helper can receive a reference, including VBA's default mode.
      if (m[3]?.trim() && (!fn || m[3].split(',').some(arg => !/^[ \t]*(?:optional[ \t]+)?byval[ \t]+/i.test(arg)))) continue
      if (/^(auto_?(?:open|close|activate|deactivate|exec|exit|new)|(?:workbook|worksheet|document|presentation|application|userform)_.*)$/i.test(m[2])) continue
      if (choices.length >= 256) throw new Error('Too many procedures.')
      // Only the worker can validate the signature. The hint ensures even a
      // one-cell Range argument goes through the explicit chain review.
      const rangeArgs = m[3]?.split(',').map(arg => /\bas[ \t]+range[ \t]*$/i.test(arg))
      choices.push({ index, name: m[2], fn, rangeArgs })
    }
  }
  if (!choices.length) throw new Error('No eligible public procedures.')
  return { snapshot, choices, modules }
}

// The canvas paints a drawing once per intersected region. Use the same
// finite clips so a scrolled control cannot cover a row or column header.
function controlFragments(box: PaneRect, regions: PaneRegion[], zoom: number) {
  const fragments = regions.flatMap(({ kind, origin, clip }) => {
    const left = Math.max(clip.x, (box.x - origin.x) * zoom)
    const top = Math.max(clip.y, (box.y - origin.y) * zoom)
    const right = Math.min(clip.x + clip.width, (box.x + box.width - origin.x) * zoom)
    const bottom = Math.min(clip.y + clip.height, (box.y + box.height - origin.y) * zoom)
    return right > left && bottom > top ? [{ kind, left, top, width: right - left, height: bottom - top }] : []
  })
  // Keep one tab stop and one VML caption, on the largest visible piece.
  return fragments.sort((a, b) => b.width * b.height - a.width * a.height)
}

let epoch = 0
const empty: Overlay = new Map()
export default function MacroSheet({ doc, title, read, children }: Props) {
  const t = useText(macroRun), text = useContext(TextContext)
  /** For names from the file, whose language is unknown. */
  const own = text?.tag && ''
  const [document] = useState(() => ++epoch)
  const [source, setSource] = useState<Source>()
  const [cursor, setCursor] = useState<Cursor>({ sheet: 0 })
  const [selection, select] = useState<number | ReturnType<WorkbookSnapshot['reviewChain']>>()
  const [batch, setBatch] = useState('')
  const [status, setStatus] = useState<Status>('')
  const [messages, setMessages] = useState<string[]>([])
  const [busy, setBusy] = useState(false)
  const [overlay, publish] = useState(empty)
  const state = useRef({ generation: 0, run: 0, current: undefined as AbortController | undefined })
  const view = useMemo(() => source?.snapshot.view(overlay) ?? doc, [source, doc, overlay])
  const controls = useMemo(() => doc.sheets.map(controlsFor), [doc])
  const stop = useCallback(() => {
    const live = state.current
    live.generation++
    live.current?.abort()
    live.current = undefined
  }, [])
  useLayoutEffect(() => stop, [stop])
  const move = useCallback((sheet: number, row?: number, col?: number, part?: GridSelectionPart) => {
    if (state.current.current) setStatus('macroRun.moved')
    stop()
    setBusy(false)
    select(undefined)
    setBatch('')
    setCursor({ sheet, pick: gridPick(row, col, part), cell: row === undefined || col === undefined ? undefined : { sheet, row, col } })
  }, [stop])
  const filter = source?.snapshot.filter(overlay)
  const direct = source && cursor.cell && source.snapshot.formula(cursor.cell, overlay)
  const formula = direct && !source?.choices.some(c =>
    c.fn && c.name.toLowerCase() === direct.name.toLowerCase() && c.rangeArgs?.includes(true)) ? direct : undefined
  const chosen = typeof selection === 'number' ? source?.choices[selection] : undefined
  const chain = typeof selection === 'object' ? selection : undefined
  const hasEdits = useMemo(() => source && [...overlay.values()].some(cell => !source.snapshot.hasFormula(cell)), [source, overlay])
  const canReviewAll = useMemo(() => source?.snapshot.canReviewAllRows(overlay), [source, overlay])
  const canCalculate = !!filter || hasEdits
  const canReview = source && cursor.cell && !formula && source.snapshot.hasFormula(cursor.cell)
  function reviewChain(mode: 'chain' | 'dependent' | 'batch' | 'allRows') {
    if (!source || busy || state.current.current) return
    select(undefined)
    setStatus('')
    try {
      if (mode === 'allRows') select(source.snapshot.reviewAllRows(cursor.sheet, batch, overlay))
      else if (mode === 'batch') select(source.snapshot.reviewBatch(cursor.sheet, batch, overlay))
      else if (cursor.cell) select(mode === 'dependent'
        ? source.snapshot.reviewDependent(cursor.cell, overlay)
        : source.snapshot.reviewChain(cursor.cell, overlay, source.choices))
    } catch (e) {
      setStatus(e instanceof Error && /^Macro(Unsupported|Limit)Error/.test(e.message) ? { detail: e.message } : { detail: 'MacroUnsupportedError (formula chain)' })
    }
  }
  const target = chosen?.fn && cursor.cell
  const saved = target && doc.sheets[target.sheet].rows.find(r => r.index === target.row)?.cells.find(c => c.col === target.col)
  const invocation: Invocation | undefined = chosen?.fn ? formula : chosen && { name: chosen.name, args: [] }
  async function prepare(binding?: Binding) {
    if (busy || state.current.current) return
    select(undefined)
    const generation = state.current.generation
    setBusy(true)
    try {
      const project = source ?? await discover(doc, read)
      if (state.current.generation !== generation) return
      setSource(project)
      setStatus('')
      if (binding) {
        const found = project.choices.filter(c => c.name.toLowerCase() === binding.name)
        const choice = found[0]
        if (found.length !== 1 || choice.fn || (binding.module && project.modules[choice.index].name.toLowerCase() !== binding.module)) {
          setStatus({ detail: 'MacroUnsupportedError (missing or ambiguous button binding)' })
          return
        }
        select(project.choices.indexOf(choice))
      }
    } catch {
      if (state.current.generation === generation) setStatus('macroRun.unavailable')
    } finally { if (state.current.generation === generation) setBusy(false) }
  }

  const layer: MacroLayer = (sheet, scroll, viewport, sized) => {
    if (filter || sheet !== cursor.sheet || !controls[sheet]?.length) return null
    const regions = paneRegions(scroll.frozen, scroll.logicalOrigin, scroll.zoom, viewport)
    return <>{controls[sheet].flatMap((control, index) => {
      const box = controlBox(control, doc.sheets[sheet], sized)
      if (!box) return null
      const { label, binding, legacy } = control
      const title = t('macroRun.buttonFor', { name: label })
      const onClick = () => void prepare(binding)
      return controlFragments(box, regions, scroll.zoom).map(({ kind, ...rect }, part) => {
        const style: CSSProperties = {
          position: 'absolute', pointerEvents: 'auto', cursor: 'pointer', ...rect,
          boxSizing: 'border-box', padding: 0, overflow: 'hidden', whiteSpace: 'nowrap',
          background: legacy ? '#f3f4f6' : 'transparent', color: '#182434',
          border: rect.width < 2 || rect.height < 2 ? 0 : '1px solid #316db0',
        }
        // Extra pieces extend the pointer area only. Keep one stable button
        // even when a different pane becomes the largest after scrolling.
        if (part) return <span key={index + kind} data-macro-fragment="" aria-hidden="true" lang={text?.tag} title={title}
          style={style} onClick={busy ? undefined : onClick} />
        return <button key={index} data-macro-fragment="" type="button" disabled={busy} lang={text?.tag}
          aria-label={title} title={title} onClick={onClick} style={style}>
          {legacy ? binding.name : null}
        </button>
      })
    })}</>
  }

  async function run(event: MouseEvent<HTMLButtonElement>) {
    const live = state.current
    if (!source || (filter && !chain?.filtered) || busy || live.current) return
    const action = chain ? { chain } : chosen && invocation && chosen.name.toLowerCase() === invocation.name.toLowerCase()
      ? { chosen, invocation } : undefined
    if (!action) return
    const controller = live.current = new AbortController()
    const version = live.generation
    setBusy(true)
    setMessages([])
    setStatus('macroRun.running')
    select(undefined)
    try {
      const result = await dispatchOnce(event.nativeEvent, true, { document, overlay: version, run: ++live.run }, controller.signal, w => {
        if (action.chain) w.write(action.chain.outputs ? BATCH : action.chain.dependent ? DEPENDENT : CHAIN)
        else w.write(Number(action.chosen.fn))
        w.write(Number(source.snapshot.date1904))
        if (!action.chain) {
          w.write(action.chosen.index)
          w.string(action.chosen.name, 255)
        }
        const modules = action.chain?.dependent ? [] : source.modules
        w.write(modules.length)
        for (const m of modules) w.string(m.text, 1048576)
        if (action.chain) return action.chain.encode(w)
        w.write(action.invocation.args.length)
        for (const value of action.invocation.args) w.scalar(value)
        if (!action.chosen.fn) source.snapshot.encode(w, overlay, cursor.sheet, cursor.pick)
      })
      if (version !== live.generation || controller.signal.aborted) return
      const accepted = action.chain ? action.chain.accept(result) : source.snapshot.accept(result, overlay, action.invocation.cell)
      publish(accepted.overlay)
      setMessages(accepted.messages)
      setStatus('macroRun.complete')
    } catch (e) {
      if (version === live.generation) setStatus(e instanceof Error && /^Macro[A-Za-z]+Error/.test(e.message) ? { detail: e.message } : { detail: 'MacroProtocolError' })
    } finally {
      if (live.current === controller) {
        live.current = undefined
        live.generation++
        setBusy(false)
      }
    }
  }
  function clearFilter() {
    if (!source || !filter || busy || state.current.current) return
    stop()
    select(undefined)
    publish(source.snapshot.clearFilter(overlay))
    setStatus('macroRun.filterCleared')
  }
  function reset() {
    stop()
    setBatch('')
    publish(empty)
    select(undefined)
    setBusy(false)
    setMessages([])
    setStatus('macroRun.restored')
  }

  /** A paragraph's sentences, apart by a space where the language writes one. */
  const gap = /^(?:zh|ja)/.test(text?.tag ?? '') ? '' : ' '
  /** A message with a list of cells, or a sheet name, in its place. */
  const place = (message: string, part: ReactNode) => message.split(/(\uE000)/).map((piece, i) =>
    i % 2 ? <Fragment key={i}>{part}</Fragment> : piece)
  const list = (key: CellsKey, addresses: readonly string[]) => place(t(key, { cells: AT }), addressList(addresses))
  const sheetName = (index: number) => <bdi dir="ltr" lang={own} style={{ whiteSpace: 'pre-wrap' }}>{doc.sheets[index].name}</bdi>
  const where = <><bdi lang={title === undefined ? undefined : own}>{title ?? t('macroRun.workbook')}</bdi> · <bdi lang={own}>{doc.sheets[cursor.sheet].name}</bdi></>

  return <>
    <section aria-label={t('macroRun.panel')} lang={text?.tag} style={{ padding: '6px 12px', maxHeight: '30vh', overflow: 'auto' }}>
      <strong>{t('macroRun.experimental')}</strong>{gap}{t(doc.macros?.[0].signed ? 'macroRun.signed' : 'macroRun.unsigned')}
      {!source && <button type="button" disabled={busy} onClick={() => void prepare()}>{t('macroRun.choose')}</button>}
      {source && <>
        {!filter && <label> {t('macroRun.procedure')} <select disabled={busy} value={typeof selection === 'number' ? selection : ''} onChange={e => select(e.target.value ? Number(e.target.value) : undefined)}>
          <option value="">{t('macroRun.pick')}</option>
          {source.choices.map((choice, i) => choice.fn && choice.name.toLowerCase() !== formula?.name.toLowerCase() ? null :
            <option key={i} value={i} lang={own}>{source.modules[choice.index].name}.{choice.name}</option>)}
        </select></label>}
        {!filter && canReview && !chain && <button type="button" disabled={busy} onClick={() => reviewChain('chain')}>{t('macroRun.reviewChain')}</button>}
        {canReview && !chain && canCalculate && <button type="button" disabled={busy}
          onClick={() => reviewChain('dependent')}>{t(filter ? 'macroRun.reviewFiltered' : 'macroRun.reviewDependent')}</button>}
        {canCalculate && selection === undefined && !busy && <div>
          <label>{t('macroRun.batch')} <input value={batch} maxLength={2048} placeholder="D2:F2, H2"
            onChange={e => setBatch(e.target.value)} /></label>
          <button type="button" disabled={!batch.trim()} onClick={() => reviewChain('batch')}>{t('macroRun.reviewBatch')}</button>
          {canReviewAll && <button type="button" disabled={!batch.trim()} onClick={() => reviewChain('allRows')}>{t('macroRun.reviewAllRows')}</button>}
        </div>}
        {chain && <div>
          <p>{where} · {chain.outputs ? list('macroRun.outputs', chain.outputs) : list('macroRun.output', chain.addresses.slice(-1))}</p>
          <p>{list('macroRun.updates', chain.updateSpans ?? chain.addresses)}</p>
          {!!chain.references.length && <p>{list('macroRun.references', chain.references)}</p>}
          {!!chain.lookups.length && <p>{t('macroRun.lookups', { names: chain.lookups })}</p>}
          {chain.hasIndex && <p>{t('macroRun.index')}</p>}
          {chain.xlookups.map(({ cell, fallback }, i) => <p key={i}>{fallback === undefined ? list('macroRun.xlookup', [cell])
            : place(t('macroRun.xlookupElse', { cells: AT, value: fallback }), addressList([cell]))}</p>)}
          {chain.summaries.length > 0 && <p>{t('macroRun.summaries', { names: chain.summaries })}</p>}
          {chain.rounding.map(({ fn, cells }) => <p key={fn}>{list(
            fn === 'ROUND' ? 'macroRun.round' : fn === 'ROUNDUP' ? 'macroRun.roundUp' : 'macroRun.roundDown', cells)}</p>)}
          {!!chain.products.length && <p>{list('macroRun.products', chain.products)}</p>}
          {!!chain.aggregates.length && <p>{t(chain.aggregates.some(fn => fn.startsWith('AVERAGE'))
            ? 'macroRun.conditionalAverage' : 'macroRun.conditional', { names: chain.aggregates })}</p>}
          {chain.hasTextLookup && <p>{t('macroRun.textRule')}
            {!!chain.textKeys.length && <>{gap}{list(chain.aggregates.length ? 'macroRun.textInputs' : 'macroRun.textKeys', chain.textKeys)}</>}</p>}
          {!!chain.calculations.length && <p>{list('macroRun.visibleRows', chain.calculations)}</p>}
          {!!chain.tableInputs.length && <p>{list('macroRun.tableColumns', chain.tableInputs)}</p>}
          {!!chain.inputs.length && <p>{place(t(chain.subtotalInputs.length ? 'macroRun.inputRanges' : 'macroRun.inputs',
            { cells: AT, n: chainLimits.rangeCells }), addressList(chain.inputs))}
            {chain.largeSubtotals.length > 0 && gap + t('macroRun.largeSubtotal')}</p>}
          {chain.largeSubtotals.map(({ range, included, total }) => <p key={range}>{
            place(t('macroRun.subtotalOf', { cells: AT, n: included, total }), addressList([range]))}</p>)}
          {!!chain.subtotalGroups.length && <div>{t('macroRun.separately')}
            {chain.subtotalGroups.map((group, i) => <p key={i}>{list('macroRun.subtotalOrder', group)}</p>)}
          </div>}
          {chain.allRows ? <p>{place(t('macroRun.allRows',
            { names: chain.allRows.operations, total: chain.allRows.total, table: chain.allRows.name, sheet: AT }), sheetName(chain.allRows.sheet))}
            {gap}{list('macroRun.edited', chain.edited)}{gap}{t('macroRun.noSource')}</p> :
          chain.filtered ? <p>{place(t('macroRun.filteredRows',
            { names: chain.filtered.operations, n: chain.filtered.visible, total: chain.filtered.total, sheet: AT }), sheetName(chain.filtered.sheet))}
            {!!chain.edited.length && <>{gap}{list('macroRun.edited', chain.edited)}</>}
            {!!chain.subtotalInputs.length && <>{gap}{list('macroRun.recalculateFirst', chain.subtotalInputs)}</>}
            {gap}{t(chain.filtered.operations.includes('COUNTA') ? 'macroRun.skippedCounta' : 'macroRun.skipped')}
            {gap}{t('macroRun.noSource')}{gap}{t('macroRun.clearing')}</p> :
          chain.dependent ? <p>{list('macroRun.dependent', chain.edited)}{gap}{t('macroRun.noSource')}</p> :
          <p>{t('macroRun.runsFor', { names: chain.functions.map(f => source.modules[f.module].name + '.' + f.name) })}</p>}
          {!!chain.tableCells && <p>{t('macroRun.tableLimits',
            { n: chain.tableCells, cells: rowLimits.cells, rounds: rowLimits.rounds, ops: rowLimits.ops, refs: rowLimits.subtotalRefs })}</p>}
          <p>{t(chain.tableCells ? 'macroRun.otherLimits' : 'macroRun.limits',
            { cells: chainLimits.cells, calls: chainLimits.calls, ops: chainLimits.ops })}</p>
          {chain.outputs && <button type="button" disabled={busy} onClick={() => select(undefined)}>{t('macroRun.editBatch')}</button>}
          <button type="button" disabled={busy} onClick={run}>{t(chain.dependent ? 'macroRun.recalculate' : 'macroRun.calculateChain')}</button>
        </div>}
        {!filter && chosen && invocation && <div>
          <p>{where} · <span lang={own}>{source.modules[chosen.index].name}.{chosen.name}</span></p>
          <p>{t('macroRun.sourceOnly')}{gap}{invocation.cell
            ? t('macroRun.updatesOnly', { cell: columnToLetters(invocation.cell.col) + (invocation.cell.row + 1) })
            : t('macroRun.mayChange')}</p>
          {!chosen.fn && <p>{cursor.pick ? t('macroRun.selection', selectionSummary(cursor.pick)) : t('macroRun.noSelection')}</p>}
          {invocation.cell && <p>{saved && saved.value != null ? t('macroRun.savedValue', { value: String(saved.value) }) : t('macroRun.noSavedValue')}</p>}
          {invocation.cell && <p>{t('macroRun.call', { call: `${invocation.name}(${invocation.args.map(v => JSON.stringify(v)).join(', ')})` })}</p>}
          <button type="button" disabled={busy} onClick={run}>{t(chosen.fn ? 'macroRun.calculateCell' : 'macroRun.runOnce')}</button>
        </div>}
      </>}
      {busy && <button type="button" onClick={() => { stop(); setBusy(false); setStatus('macroRun.stopped') }}>{t('macroRun.cancel')}</button>}
      {filter && <>
        <p>{place(t('macroRun.filtered', { sheet: AT, n: filter.hidden.length }), sheetName(filter.sheet))}</p>
        <button type="button" disabled={busy} onClick={clearFilter}>{t('macroRun.clearFilter')}</button>
      </>}
      {(overlay.size > 0 || filter) && <>
        <p>{t('macroRun.unsaved')}</p>
        <button type="button" onClick={reset}>{t('macroRun.reset')}</button>
      </>}
      <div role="status">{status && (typeof status === 'string' ? t(status) : t('macroRun.fault', status))}</div>
      {messages.map((m, i) => <p key={i}>{t('macroRun.message', { text: m })}</p>)}
    </section>
    {children(view, move, layer)}
  </>
}
