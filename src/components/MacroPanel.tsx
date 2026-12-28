import { lazy, Suspense, useContext, useState, type ReactElement } from 'react'
import type { ProjectReader } from '../core/vba/access'
import { macros } from '../i18n/en/macros'
import { TextContext, useText } from '../i18n/react'

function Unavailable(): ReactElement {
  return <p role="status">{useText(macros)('macros.unavailable')}</p>
}
const MacroSource = lazy(() => import('./MacroSource').catch(() => ({ default: Unavailable })))

/** The button that shows a document's macro source, and the source. */
export default function MacroPanel({ read, copy }: { read: ProjectReader; copy: boolean }): ReactElement {
  // A new document never shows a previous document's source, even for one commit.
  const [active, setActive] = useState<ProjectReader>()
  const open = active === read
  if (active && !open) setActive(undefined)
  const t = useText(macros), said = useContext(TextContext)
  return <div lang={said?.tag}>
    {/* Until the language is ready the button keeps its place, unseen, as <OfficeDoc>'s does before this code loads. */}
    <button type="button" aria-expanded={open} style={said ? undefined : { visibility: 'hidden' }} onClick={() => setActive(() => open ? undefined : read)}>{t('macros.button') || 'M'}</button>
    {open && <Suspense fallback={<p role="status">{t('macros.loading')}</p>}><MacroSource read={read} copy={copy} /></Suspense>}
  </div>
}
