import { useEffect, useState } from 'react'
import type { ProjectReader } from '../core/vba/access'
import { MAX_PROJECT } from '../core/vba/compound'
import { readProject, type Project } from '../core/vba/source'

export default function MacroSource({ read, copy }: { read: ProjectReader; copy: boolean }) {
  const [result, setResult] = useState<Project | 'failed'>()
  const [selected, select] = useState(0)
  useEffect(() => {
    let live = true
    void read(MAX_PROJECT).then(bytes => {
      if (live) setResult(readProject(bytes))
    }).catch(() => { if (live) setResult('failed') })
    return () => { live = false }
  }, [read])
  if (!result) return <p role="status">Reading VBA source…</p>
  if (result === 'failed') return <p role="status">VBA source unavailable. The project is invalid, too large or unsupported.</p>
  if (result.protected) return <p role="status">VBA source withheld. The project is locked or its protection status is unknown.</p>
  const current = result.modules[selected]
  if (!current) return <p role="status">No VBA modules found.</p>
  const prevent = copy ? undefined : (event: React.SyntheticEvent) => event.preventDefault()
  return (
    <section aria-label="VBA source" onCopyCapture={prevent} onCutCapture={prevent} onContextMenu={prevent} onDragStart={prevent}
      style={{ userSelect: copy ? 'text' : 'none', WebkitUserSelect: copy ? 'text' : 'none' }}>
      <label>Module <select value={selected} onChange={e => select(Number(e.currentTarget.value))}>
        {result.modules.map((m, i) => <option key={i} value={i}>{m.name} ({m.kind})</option>)}
      </select></label>
      {current.automatic.length > 0 && <p>Automatic procedure names (inactive): {current.automatic.join(', ')}</p>}
      <pre tabIndex={0} dir="ltr" style={{ maxHeight: '32vh', overflow: 'auto', fontFamily: 'monospace', whiteSpace: 'pre' }}>{current.text}</pre>
    </section>
  )
}
