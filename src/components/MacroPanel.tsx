import { lazy, Suspense, useState, type ReactElement } from 'react'
import type { ProjectReader } from '../core/vba/access'

const MacroSource = lazy(() => import('./MacroSource').catch(() => ({ default: () => <p role="status">VBA source viewer unavailable.</p> })))

/** The button that shows a document's macro source, and the source. */
export default function MacroPanel({ read, copy }: { read: ProjectReader; copy: boolean }): ReactElement {
  // A new document never shows a previous document's source, even for one commit.
  const [active, setActive] = useState<ProjectReader>()
  const open = active === read
  if (active && !open) setActive(undefined)
  return <div>
    <button type="button" aria-expanded={open} onClick={() => setActive(() => open ? undefined : read)}>Macros</button>
    {open && <Suspense fallback={<p role="status">Loading VBA source viewer…</p>}><MacroSource read={read} copy={copy} /></Suspense>}
  </div>
}
