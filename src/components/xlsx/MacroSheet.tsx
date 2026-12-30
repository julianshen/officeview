import { useCallback, useLayoutEffect, useMemo, useRef, useState, type CSSProperties, type MouseEvent, type ReactElement } from 'react'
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
  return 'Active cell ' + cell(r, c) + ' · Selection ' + first + (first === last ? '' : ':' + last)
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
  const [document] = useState(() => ++epoch)
  const [source, setSource] = useState<Source>()
  const [cursor, setCursor] = useState<Cursor>({ sheet: 0 })
  const [selection, select] = useState<number | ReturnType<WorkbookSnapshot['reviewChain']>>()
  const [batch, setBatch] = useState('')
  const [status, setStatus] = useState('')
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
    if (state.current.current) setStatus('Cancelled after navigation.')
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
      setStatus(e instanceof Error && /^Macro(Unsupported|Limit)Error/.test(e.message) ? e.message : 'MacroUnsupportedError (formula chain)')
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
          setStatus('MacroUnsupportedError (missing or ambiguous button binding)')
          return
        }
        select(project.choices.indexOf(choice))
      }
    } catch {
      if (state.current.generation === generation) setStatus('Unavailable. Check workbook restrictions, project protection and supported procedures.')
    } finally { if (state.current.generation === generation) setBusy(false) }
  }

  const layer: MacroLayer = (sheet, scroll, viewport, sized) => {
    if (filter || sheet !== cursor.sheet || !controls[sheet]?.length) return null
    const regions = paneRegions(scroll.frozen, scroll.logicalOrigin, scroll.zoom, viewport)
    return <>{controls[sheet].flatMap((control, index) => {
      const box = controlBox(control, doc.sheets[sheet], sized)
      if (!box) return null
      const { label, binding, legacy } = control
      const title = 'Review macro for ' + label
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
        if (part) return <span key={index + kind} data-macro-fragment="" aria-hidden="true" title={title}
          style={style} onClick={busy ? undefined : onClick} />
        return <button key={index} data-macro-fragment="" type="button" disabled={busy}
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
    setStatus('Running once…')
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
      setStatus('Run complete.')
    } catch (e) {
      if (version === live.generation) setStatus(e instanceof Error && /^Macro[A-Za-z]+Error/.test(e.message) ? e.message : 'MacroProtocolError')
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
    setStatus('Filter cleared.')
  }
  function reset() {
    stop()
    setBatch('')
    publish(empty)
    select(undefined)
    setBusy(false)
    setMessages([])
    setStatus('Saved values restored.')
  }

  return <>
    <section aria-label="Manual Excel macros" style={{ padding: '6px 12px', maxHeight: '30vh', overflow: 'auto' }}>
      <strong>Experimental macros require confirmation.</strong> {doc.macros?.[0].signed ? 'Signature present, unverified.' : 'Unsigned.'}
      {!source && <button type="button" disabled={busy} onClick={() => void prepare()}>Choose a macro</button>}
      {source && <>
        {!filter && <label> Procedure <select disabled={busy} value={typeof selection === 'number' ? selection : ''} onChange={e => select(e.target.value ? Number(e.target.value) : undefined)}>
          <option value="">Choose a procedure or select a formula cell</option>
          {source.choices.map((choice, i) => choice.fn && choice.name.toLowerCase() !== formula?.name.toLowerCase() ? null :
            <option key={i} value={i}>{source.modules[choice.index].name}.{choice.name}</option>)}
        </select></label>}
        {!filter && canReview && !chain && <button type="button" disabled={busy} onClick={() => reviewChain('chain')}>Review formula chain</button>}
        {canReview && !chain && canCalculate && <button type="button" disabled={busy}
          onClick={() => reviewChain('dependent')}>{filter ? 'Review filtered formula' : 'Review dependent formula'}</button>}
        {canCalculate && selection === undefined && !busy && <div>
          <label>Dependent formulas on this sheet <input value={batch} maxLength={2048} placeholder="D2:F2, H2"
            onChange={e => setBatch(e.target.value)} /></label>
          <button type="button" disabled={!batch.trim()} onClick={() => reviewChain('batch')}>Review batch</button>
          {canReviewAll && <button type="button" disabled={!batch.trim()} onClick={() => reviewChain('allRows')}>Review all rows</button>}
        </div>}
        {chain && <div>
          <p><bdi>{title ?? 'Current workbook'}</bdi> · <bdi>{doc.sheets[cursor.sheet].name}</bdi> · {chain.outputs
            ? <>Outputs {addressList(chain.outputs)}</>
            : <>Output {addressList(chain.addresses.slice(-1))}</>}</p>
          <p>Updates these formula cells together in this view: {addressList(chain.updateSpans ?? chain.addresses)}.</p>
          {!!chain.references.length && <p>Cross-sheet references: {addressList(chain.references)}.</p>}
          {!!chain.lookups.length && <p>{chain.lookups.join(' and ')} use{chain.lookups.length === 1 ? 's' : ''} the first exact match. A missing key cancels the calculation.</p>}
          {chain.hasIndex && <p>INDEX selects one numeric cell by position. An invalid position cancels the calculation.</p>}
          {chain.xlookups.map(({ cell, fallback }, i) => <p key={i}>XLOOKUP in {addressList([cell])} uses the first exact match.
            {fallback === undefined ? ' A missing key cancels the calculation.' : ' A missing key returns ' + fallback + '.'}</p>)}
          {chain.summaries.length > 0 && <p>Range calculations use {chain.summaries.join(', ')}.
            Blank cells, saved text and Booleans are skipped. Numeric zero counts.
            With no numbers, AVERAGE cancels the run. MIN, MAX and COUNT return zero.</p>}
          {chain.rounding.map(({ fn, cells }) => <p key={fn}>{fn} in {addressList(cells)} rounds {
            fn === 'ROUND' ? 'to the nearest value, with ties away from zero' : fn === 'ROUNDUP' ? 'away from zero' : 'toward zero'}.</p>)}
          {!!chain.products.length && <p>SUMPRODUCT in {addressList(chain.products)} multiplies corresponding values and adds the products.
            Division by zero cancels the calculation.</p>}
          {!!chain.aggregates.length && <p>Conditional calculations use {chain.aggregates.join(', ')}.
            All conditions must match. {chain.aggregates.some(fn => fn.startsWith('AVERAGE'))
              ? 'An average with no matches cancels the calculation. Other conditional functions return zero for no matches.'
              : 'No matches return zero.'} Criteria like "007" compare as numbers, even when quoted.</p>}
          {chain.hasTextLookup && <p>Text comparisons ignore ASCII case and preserve spaces and leading zeros.
            {!!chain.textKeys.length && <> {chain.aggregates.length ? 'Text inputs' : 'Text keys'}: {addressList(chain.textKeys)}.</>}</p>}
          {!!chain.calculations.length && <p>Visible rows use {addressList(chain.calculations)}.</p>}
          {!!chain.tableInputs.length && <p>Table columns used by this calculation include {addressList(chain.tableInputs)}.</p>}
          {!!chain.inputs.length && <p>{chain.subtotalInputs.length ? 'Input ranges' : 'Read-only inputs'}: {addressList(chain.inputs)}.
            {' '}Up to {chainLimits.rangeCells.toLocaleString('en-US')} cells per range.
            {chain.largeSubtotals.length > 0 && ' A SUBTOTAL of two verified calculated columns can include up to 2,000 visible cells.'}</p>}
          {chain.largeSubtotals.map(({ range, included, total }) => <p key={range}>SUBTOTAL uses {included.toLocaleString('en-US')} visible cells
            {' '}out of {total.toLocaleString('en-US')} in {addressList([range])}.</p>)}
          {!!chain.subtotalGroups.length && <div>Each range counts separately, including overlaps.
            {chain.subtotalGroups.map((group, i) => <p key={i}>SUBTOTAL ranges in order: {addressList(group)}.</p>)}
          </div>}
          {chain.allRows ? <p>SUBTOTAL uses {chain.allRows.operations.join(', ')} over all {chain.allRows.total} data rows
            {' '}of {chain.allRows.name} on <bdi dir="ltr" style={{ whiteSpace: 'pre-wrap' }}>{doc.sheets[chain.allRows.sheet].name}</bdi>.
            No filter is applied. Edited inputs: {addressList(chain.edited)}. No VBA source is sent.</p> :
          chain.filtered ? <p>SUBTOTAL uses {chain.filtered.operations.join(', ')} over {chain.filtered.visible} of {chain.filtered.total} data rows
            {' '}on <bdi dir="ltr" style={{ whiteSpace: 'pre-wrap' }}>{doc.sheets[chain.filtered.sheet].name}</bdi>.
            {!!chain.edited.length && <> Edited inputs: {addressList(chain.edited)}.</>}
            {!!chain.subtotalInputs.length && <> Recalculate visible input formulas in {addressList(chain.subtotalInputs)} before taking the subtotal.</>}
            {' '}{chain.filtered.operations.includes('COUNTA')
              ? 'Hidden rows and blanks are skipped. COUNTA also counts saved text and Booleans.'
              : 'Hidden rows, blanks, saved text and Booleans are skipped.'} No VBA source is sent.
            Clearing the filter restores earlier formula values and keeps procedure edits.</p> :
          chain.dependent ? <p>Recalculates worksheet formulas from edited inputs {addressList(chain.edited)}. No VBA source is sent.</p> :
          <p>Runs VBA source for {chain.functions.map(f => source.modules[f.module].name + '.' + f.name).join(', ')} and any local helpers.
            Source may differ from compiled Office code.</p>}
          {!!chain.tableCells && <p>This batch includes {chain.tableCells} visible calculated cells.
            Table formulas have a separate limit of {rowLimits.cells} cells, {rowLimits.rounds} ROUND calls and {rowLimits.ops} operations.
            SUBTOTAL can use up to {rowLimits.subtotalRefs} additional references to calculated table cells.</p>}
          <p>{chain.tableCells ? 'Other formulas allow' : 'One run, up to'} {chainLimits.cells} cells, {chainLimits.calls} worksheet calls, {chainLimits.ops} operations. One run shares 100,000 steps, 16 MiB and 2 seconds.</p>
          {chain.outputs && <button type="button" disabled={busy} onClick={() => select(undefined)}>Edit batch</button>}
          <button type="button" disabled={busy} onClick={run}>{chain.dependent ? 'Recalculate once' : 'Calculate chain once'}</button>
        </div>}
        {!filter && chosen && invocation && <div>
          <p><bdi>{title ?? 'Current workbook'}</bdi> · <bdi>{doc.sheets[cursor.sheet].name}</bdi> · {source.modules[chosen.index].name}.{chosen.name}</p>
          <p>Runs source only. It may differ from compiled Office code. {invocation.cell
            ? 'Updates only ' + columnToLetters(invocation.cell.col) + (invocation.cell.row + 1) + ' in this view.'
            : 'May change cell values, sort or filter rows including table rows across this workbook and display messages.'}</p>
          {!chosen.fn && <p>{cursor.pick ? selectionSummary(cursor.pick) :
            'ActiveCell and Selection unavailable. Select a single rectangle of up to 4,096 cells on an unsorted, unfiltered sheet.'}</p>}
          {invocation.cell && <p>Saved value: {String(saved && saved.value != null ? saved.value : 'Unavailable')}</p>}
          {invocation.cell && <p>Call: {invocation.name}({invocation.args.map(v => JSON.stringify(v)).join(', ')})</p>}
          <button type="button" disabled={busy} onClick={run}>{chosen.fn ? 'Calculate this cell once' : 'Run once'}</button>
        </div>}
      </>}
      {busy && <button type="button" onClick={() => { stop(); setBusy(false); setStatus('Cancelled.') }}>Cancel</button>}
      {filter && <>
        <p>Filtered <bdi dir="ltr" style={{ whiteSpace: 'pre-wrap' }}>{doc.sheets[filter.sheet].name}</bdi>. {filter.hidden.length} rows hidden. Clear the filter to show all rows, keep procedure edits and discard filtered calculations.</p>
        <button type="button" disabled={busy} onClick={clearFilter}>Clear filter</button>
      </>}
      {(overlay.size > 0 || filter) && <>
        <p>Unsaved view only. Dependent formulas and charts may show stale values. Printing is disabled until reset.</p>
        <button type="button" onClick={reset}>Reset to saved values</button>
      </>}
      <div role="status">{status}</div>
      {messages.map((m, i) => <p key={i}>Macro message: {m}</p>)}
    </section>
    {children(view, move, layer)}
  </>
}
