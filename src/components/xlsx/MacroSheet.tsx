import { useCallback, useLayoutEffect, useMemo, useRef, useState, type MouseEvent, type ReactElement } from 'react'
import { MAX_PROJECT } from '../../core/vba/compound'
import { readProject, type VbaModule } from '../../core/vba/source'
import type { ProjectReader } from '../../core/vba/access'
import { dispatchOnce } from '../../worker/vba/host'
import { WorkbookSnapshot, type Address, type Invocation, type Overlay } from '../../xlsx/vba/overlay'
import { columnToLetters } from '../../xlsx/view/coordinates'
import type { XlsxDocument } from '../../xlsx/types'

interface Choice { index: number; name: string; fn: boolean }
interface Source { modules: VbaModule[]; choices: Choice[]; snapshot: WorkbookSnapshot }
interface Cursor { sheet: number; cell?: Address }
interface Props {
  doc: XlsxDocument
  title?: string
  read: ProjectReader
  children: (model: XlsxDocument, cursor: (sheet: number, row?: number, col?: number) => void) => ReactElement
}

// Textual discovery is just a menu hint. Each click starts a fresh worker
// which must parse, bind and validate the entire submitted standard project.
async function discover(doc: XlsxDocument, read: ProjectReader): Promise<Source> {
  const snapshot = new WorkbookSnapshot(doc)
  const project = readProject(await read(MAX_PROJECT))
  if (project.protected) throw new Error('Project locked or protection unknown.')
  const modules = project.modules.filter(m => m.kind === 'standard')
  const choices: Choice[] = []
  const names = new Set<string>()
  let bytes = 0
  for (const [index, module] of modules.entries()) {
    bytes += new TextEncoder().encode(module.text).length
    const unit = module.name.toLowerCase()
    if (names.has(unit) || !/^[a-z][a-z0-9_]{0,254}$/.test(unit) || bytes > 1048576) throw new Error('Unsupported module inventory.')
    names.add(unit)
    const declarations = /^[ \t]*(?:public[ \t]+)?(sub|function)[ \t]+([a-z][a-z0-9_]{0,254})[ \t]*(?:\(([^()\r\n]*)\))?[ \t]*(?:as[ \t]+(?:long|double|boolean|string)[ \t]*)?(?:'[^\r\n]*)?$/gim
    for (const m of module.text.matchAll(declarations)) {
      const fn = m[1].toLowerCase() === 'function'
      if ((!fn && m[3]?.trim()) || /^(auto_?(?:open|close|activate|deactivate|exec|exit|new)|(?:workbook|worksheet|document|presentation|application|userform)_.*)$/i.test(m[2])) continue
      if (choices.length >= 256) throw new Error('Too many procedures.')
      choices.push({ index, name: m[2], fn })
    }
  }
  if (!choices.length) throw new Error('No eligible public procedures.')
  return { snapshot, choices, modules }
}

let epoch = 0
const empty: Overlay = new Map()
export default function MacroSheet({ doc, title, read, children }: Props) {
  const [document] = useState(() => ++epoch)
  const [source, setSource] = useState<Source>()
  const [cursor, setCursor] = useState<Cursor>({ sheet: 0 })
  const [selection, select] = useState<number>()
  const [status, setStatus] = useState('')
  const [messages, setMessages] = useState<string[]>([])
  const [busy, setBusy] = useState(false)
  const [overlay, publish] = useState(empty)
  const state = useRef({ generation: 0, run: 0, current: undefined as AbortController | undefined })
  const view = useMemo(() => source?.snapshot.view(overlay) ?? doc, [source, doc, overlay])
  const stop = useCallback(() => {
    const live = state.current
    live.generation++
    live.current?.abort()
    live.current = undefined
  }, [])
  useLayoutEffect(() => stop, [stop])
  const move = useCallback((sheet: number, row?: number, col?: number) => {
    if (state.current.current) { stop(); setBusy(false); setStatus('Cancelled after navigation.') }
    select(undefined)
    setCursor({ sheet, cell: row === undefined || col === undefined ? undefined : { sheet, row, col } })
  }, [stop])
  const formula = source && cursor.cell && source.snapshot.formula(cursor.cell, overlay)
  const chosen = selection === undefined ? undefined : source?.choices[selection]
  const invocation: Invocation | undefined = chosen?.fn ? formula : chosen && { name: chosen.name, args: [] }
  async function prepare() {
    const generation = state.current.generation
    setBusy(true)
    try {
      const project = await discover(doc, read)
      if (state.current.generation === generation) { setSource(project); setStatus('') }
    } catch {
      if (state.current.generation === generation) setStatus('Unavailable. Check workbook restrictions, project protection and supported procedures.')
    } finally { if (state.current.generation === generation) setBusy(false) }
  }

  async function run(event: MouseEvent<HTMLButtonElement>) {
    const live = state.current
    if (!source || !chosen || !invocation || busy || live.current || chosen.name.toLowerCase() !== invocation.name.toLowerCase()) return
    const controller = live.current = new AbortController()
    const version = live.generation
    setBusy(true)
    setMessages([])
    setStatus('Running once…')
    select(undefined)
    try {
      const result = await dispatchOnce(event.nativeEvent, true, { document, overlay: version, run: ++live.run }, controller.signal, w => {
        w.write(Number(chosen.fn)); w.write(chosen.index); w.string(chosen.name, 255)
        w.write(source.modules.length)
        for (const m of source.modules) w.string(m.text, 1048576)
        w.write(invocation.args.length)
        for (const value of invocation.args) w.scalar(value)
        if (!chosen.fn) source.snapshot.encode(w, overlay, cursor.sheet)
      })
      if (version !== live.generation || controller.signal.aborted) return
      const accepted = source.snapshot.accept(result, overlay, invocation.cell)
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
  function reset() {
    stop()
    publish(empty)
    select(undefined)
    setBusy(false)
    setMessages([])
    setStatus('Saved values restored.')
  }

  return <>
    <section aria-label="Manual Excel macros" style={{ padding: '6px 12px', maxHeight: '30vh', overflow: 'auto' }}>
      <strong>Macros require confirmation.</strong> {doc.macros?.[0].signed ? 'Signature present, unverified.' : 'Unsigned.'}
      {!source && <button type="button" disabled={busy} onClick={() => void prepare()}>Choose a macro</button>}
      {source && <>
        <label> Procedure <select disabled={busy} value={selection ?? ''} onChange={e => select(e.target.value ? Number(e.target.value) : undefined)}>
          <option value="">Choose a procedure or select a formula cell</option>
          {source.choices.map((choice, i) => choice.fn && choice.name.toLowerCase() !== formula?.name.toLowerCase() ? null :
            <option key={i} value={i}>{source.modules[choice.index].name}.{choice.name}</option>)}
        </select></label>
        {chosen && invocation && <div>
          <p>{title ?? 'Current workbook'} · {doc.sheets[cursor.sheet].name} · {source.modules[chosen.index].name}.{chosen.name}</p>
          <p>Runs source only. It may differ from compiled Office code. {invocation.cell
            ? 'Updates only ' + columnToLetters(invocation.cell.col) + (invocation.cell.row + 1) + ' in this view.'
            : 'May change visible cell values across this workbook and display messages.'}</p>
          {invocation.cell && <p>Current value: {String(view.sheets[cursor.sheet].rows.find(r => r.index === invocation.cell!.row)?.cells.find(c => c.col === invocation.cell!.col)?.value ?? 'Unavailable')}</p>}
          <button type="button" disabled={busy} onClick={run}>{chosen.fn ? 'Calculate this cell once' : 'Run once'}</button>
        </div>}
      </>}
      {busy && <button type="button" onClick={() => { stop(); setBusy(false); setStatus('Cancelled.') }}>Cancel</button>}
      {!!overlay.size && <>
        <p>Unsaved view only. Dependent formulas and charts may show stale values. Printing is disabled until reset.</p>
        <button type="button" onClick={reset}>Reset to saved values</button>
      </>}
      <div role="status">{status}</div>
      {messages.map((m, i) => <p key={i}>Macro message: {m}</p>)}
    </section>
    {children(view, move)}
  </>
}
