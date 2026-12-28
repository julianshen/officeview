import { useContext, useEffect, useState } from 'react'
import type { ProjectReader } from '../core/vba/access'
import { MAX_PROJECT } from '../core/vba/compound'
import { readProject, type Project } from '../core/vba/source'
import { macros } from '../i18n/en/macros'
import { TextContext, useText } from '../i18n/react'

export default function MacroSource({ read, copy }: { read: ProjectReader; copy: boolean }) {
  const t = useText(macros), tag = useContext(TextContext)?.tag
  const [result, setResult] = useState<Project | 'failed'>()
  const [selected, select] = useState(0)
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
  const current = result.modules[selected]
  if (!current) return <p role="status">{t('macros.none')}</p>
  const prevent = copy ? undefined : (event: React.SyntheticEvent) => event.preventDefault()
  return (
    <section aria-label={t('macros.source')} onCopyCapture={prevent} onCutCapture={prevent} onContextMenu={prevent} onDragStart={prevent}
      style={{ userSelect: copy ? 'text' : 'none', WebkitUserSelect: copy ? 'text' : 'none' }}>
      <label>{t('macros.module')} <select value={selected} onChange={e => select(Number(e.currentTarget.value))}>
        {result.modules.map((m, i) => <option key={i} value={i} lang={tag && ''}>{t(`macros.${m.kind}` as const, { name: m.name })}</option>)}
      </select></label>
      {current.automatic.length > 0 && <p>{t('macros.automatic', { names: current.automatic })}</p>}
      <pre tabIndex={0} lang={tag && ''} dir="ltr" style={{ maxHeight: '32vh', overflow: 'auto', fontFamily: 'monospace', whiteSpace: 'pre' }}>{current.text}</pre>
    </section>
  )
}
