import { useContext, useEffect, useMemo, useRef, useState } from 'react'
import type { ProjectReader } from '../core/vba/access'
import { MAX_PROJECT } from '../core/vba/compound'
import { readProject, type Project, type VbaModule } from '../core/vba/source'
import { macros } from '../i18n/en/macros'
import { TextContext, useText } from '../i18n/react'

export default function MacroSource({ read, copy }: { read: ProjectReader; copy: boolean }) {
  const t = useText(macros)
  const [result, setResult] = useState<Project | 'failed'>()
  useEffect(() => {
    let live = true
    void read(MAX_PROJECT).then(bytes => {
      if (live) setResult(readProject(bytes))
    }).catch(() => { if (live) setResult('failed') })
    return () => { live = false }
  }, [read])
  if (!result) return <p role="status">{t('macros.reading')}</p>
  if (result === 'failed') return <p role="status">{t('macros.failed')}</p>
  if (result.protected) return <p role="status">{t('macros.locked')}</p>
  if (!result.modules.length) return <p role="status">{t('macros.none')}</p>
  return <SourceModules modules={result.modules} copy={copy} />
}

// Keep offsets in the original source, including for Unicode text whose
// lowercase mapping would change its length. VBA keywords are ASCII.
const fold = (s: string) => s.replace(/[A-Z]+/g, word => word.toLowerCase())

type Match = { at: number; line: number }

export function SourceModules({ modules, copy }: { modules: readonly VbaModule[]; copy: boolean }) {
  const t = useText(macros), tag = useContext(TextContext)?.tag
  const [selected, select] = useState(0)
  const [query, setQuery] = useState('')
  const [match, setMatch] = useState<Match | null>()
  const mark = useRef<HTMLElement>(null)
  const current = modules[selected]
  const searching = !!query
  const text = useMemo(() => searching ? modules.map(m => fold(m.text)) : [], [modules, searching])
  function find(backward: boolean) {
    if (!query) return
    const term = fold(query)
    // Stop at the first hit. Even a single common character in a large
    // project needs just one highlight, with no list of matching offsets.
    for (let i = 0; i < modules.length + (match ? 1 : 0); i++) {
      const module = (selected + (backward ? -i : i) + modules.length) % modules.length
      const previous = i === 0 ? match?.at : undefined
      if (backward && previous === 0) continue
      const at = backward
        ? text[module].lastIndexOf(term, previous === undefined ? undefined : previous - 1)
        : text[module].indexOf(term, previous === undefined ? 0 : previous + 1)
      if (at < 0) continue
      let line = 1
      const source = modules[module].text
      for (let n = 0; n < at; n++)
        if (source[n] === '\r' || (source[n] === '\n' && source[n - 1] !== '\r')) line++
      select(module)
      setMatch({ at, line })
      return
    }
    setMatch(null)
  }
  useEffect(() => {
    const hit = mark.current, pane = hit?.parentElement
    if (hit && pane) {
      pane.scrollTop = hit.offsetTop - pane.clientHeight / 2
      pane.scrollLeft = Math.max(0, hit.offsetLeft - pane.clientWidth / 3)
    }
  }, [match])
  const prevent = copy ? undefined : (event: React.SyntheticEvent) => event.preventDefault()
  return (
    <section aria-label={t('macros.source')} onCopyCapture={prevent} onCutCapture={prevent} onContextMenu={prevent} onDragStart={prevent}
      style={{ userSelect: copy ? 'text' : 'none', WebkitUserSelect: copy ? 'text' : 'none' }}>
      <label>{t('macros.module')} <select value={selected} onChange={e => { select(Number(e.currentTarget.value)); setMatch(undefined) }}>
        {modules.map((m, i) => <option key={i} value={i} lang={tag && ''}>{t(`macros.${m.kind}` as const, { name: m.name })}</option>)}
      </select></label>
      <div style={{ display: 'flex', flexWrap: 'wrap', alignItems: 'center', gap: 6, marginBlock: 6 }}>
        <label>{t('macros.find')} <input type="search" value={query} autoComplete="off" spellCheck={false}
          maxLength={256} onChange={e => { setQuery(e.currentTarget.value); setMatch(undefined) }}
          onKeyDown={e => {
            if (e.key === 'Enter' && !e.nativeEvent.isComposing) {
              e.preventDefault()
              find(e.shiftKey)
            }
          }} /></label>
        <button type="button" disabled={!query} onClick={() => find(true)}>{t('macros.previous')}</button>
        <button type="button" disabled={!query} onClick={() => find(false)}>{t('macros.next')}</button>
        <span role="status">{match ? t('macros.location', { name: current.name, line: match.line })
          : match === null ? t('macros.noMatches') : ''}</span>
      </div>
      {current.automatic.length > 0 && <p>{t('macros.automatic', { names: current.automatic })}</p>}
      <pre key={selected} tabIndex={0} lang={tag && ''} dir="ltr" style={{ position: 'relative', maxHeight: '32vh', overflow: 'auto', fontFamily: 'monospace', whiteSpace: 'pre' }}>
        {match ? <>{current.text.slice(0, match.at)}<mark ref={mark}>{current.text.slice(match.at, match.at + query.length)}</mark>{current.text.slice(match.at + query.length)}</> : current.text}
      </pre>
    </section>
  )
}
