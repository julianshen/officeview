/**
 * Dev-only page: <OfficeAssistant> beside <OfficeFile> in the layout its README documents, a positioned flex column as
 * tall as the window. tests/browser/assistant-chrome.spec.ts measures the pencil button against the viewer's controls.
 *
 * Query parameters:
 *   src=<url>          the document (the spec routes /__fixtures/*)
 *   theme=light|dark   the viewer's theme; the assistant follows it
 *   placement=docked   the assistant as a column beside the viewer
 *   interactive=1      interactiveSheets
 *
 * window.__assistantChrome.set({ src, toolbar }) changes the document or the toolbar in place.
 * Excluded from the library build (tsconfig.build.json excludes src/debug).
 */
import { useEffect, useRef, useState, type JSX } from 'react'
import { createRoot } from 'react-dom/client'
import { OfficeAssistant, type Agent } from '../../packages/assistant/src/ui/index'
import { OfficeFile } from '../components/OfficeFile'
import type { OfficeViewerHandle } from '../components/present'
import '../styles/officeview.css'
// The harness server serves only modules it has reached from src/debug (see viewer-e2e.tsx).
import '../components/largeSource'
import '../core/zip'
import '../components/xlsx/InteractiveSheetDoc'
import '../i18n/load'

interface Shown { src: string; toolbar: boolean }
declare global {
  interface Window { __assistantChrome?: { set(next: Partial<Shown>): void } }
}

const params = new URLSearchParams(window.location.search)
const docked = params.get('placement') === 'docked'
const theme = params.get('theme') === 'dark' ? 'dark' : 'light'
const agent: Agent = async ({ message }) => `You said: ${message}`

function Page(): JSX.Element {
  const viewer = useRef<OfficeViewerHandle>(null)
  const [shown, setShown] = useState<Shown>({ src: params.get('src') ?? '', toolbar: true })
  const [file, setFile] = useState<File | null>(null)
  window.__assistantChrome = { set: (next) => setShown((was) => ({ ...was, ...next })) }
  useEffect(() => {
    let live = true
    void fetch(shown.src).then((r) => r.blob()).then((blob) => { if (live) setFile(new File([blob], shown.src.split('/').pop()!)) })
    return () => { live = false }
  }, [shown.src])
  const shownFile = <OfficeFile ref={viewer} data={file} theme={theme} interactiveSheets={params.get('interactive') === '1'} showToolbar={shown.toolbar} style={{ flex: 1, minHeight: 0 }} />
  return (
    <div style={{ position: 'relative', height: '100vh', display: 'flex', flexDirection: docked ? 'row' : 'column' }}>
      {docked
        ? <>
            <div style={{ flex: 1, minWidth: 0, display: 'flex', flexDirection: 'column' }}>{shownFile}</div>
            <div style={{ flex: '0 0 320px', minHeight: 0 }}><OfficeAssistant viewer={viewer} agent={agent} placement="docked" /></div>
          </>
        : <>{shownFile}<OfficeAssistant viewer={viewer} agent={agent} /></>}
    </div>
  )
}

createRoot(document.getElementById('root')!).render(<Page />)
