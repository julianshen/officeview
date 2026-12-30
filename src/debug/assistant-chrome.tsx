/**
 * Dev-only page: <OfficeAssistant> beside <OfficeFile> in the layout its README documents, a positioned flex column as
 * tall as the window. tests/browser/assistant-chrome.spec.ts measures the pencil button against the viewer's controls.
 *
 * Query parameters:
 *   src=<url>          the document (the spec routes /__fixtures/*)
 *   theme=light|dark   the viewer's theme; the assistant follows it
 *   placement=docked   the assistant as a column beside the viewer
 *   placement=inside   the floating assistant mounted inside the viewer's own root
 *   interactive=1      interactiveSheets
 *   locale=<tag>       the viewer's language; the assistant follows it
 *
 * The message "steps" makes the agent use its tools, then ask for the slideshow; any other is echoed.
 *
 * window.__assistantChrome.set({ src, toolbar, banner }) changes the document, the toolbar or the height in px of a host
 * banner above the viewer in place.
 * Excluded from the library build (tsconfig.build.json excludes src/debug).
 */
import { useEffect, useRef, useState, type JSX } from 'react'
import { createPortal } from 'react-dom'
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

interface Shown { src: string; toolbar: boolean; banner: number }
declare global {
  interface Window { __assistantChrome?: { set(next: Partial<Shown>): void } }
}

const params = new URLSearchParams(window.location.search)
const docked = params.get('placement') === 'docked'
const inside = params.get('placement') === 'inside'
const theme = params.get('theme') === 'dark' ? 'dark' : 'light'
const agent: Agent = async ({ message, tools }) => {
  if (message !== 'steps') return `You said: ${message}`
  await tools.run('get_outline', {})
  await tools.run('get_text', { slide: 2 })
  await tools.run('get_cells', { sheet: 'A sheet with a rather long name', range: 'A1:D20' })
  await tools.run('search', { query: 'a query with quite a few words in it' })
  await tools.run('go_to', { slide: 99 })
  await tools.run('slideshow', { action: 'start', slide: 2 })
  return 'Done.'
}

function Page(): JSX.Element {
  const viewer = useRef<OfficeViewerHandle>(null)
  const [shown, setShown] = useState<Shown>({ src: params.get('src') ?? '', toolbar: true, banner: 0 })
  const [file, setFile] = useState<File | null>(null)
  const [viewerRoot, setViewerRoot] = useState<Element | null>(null)
  useEffect(() => {
    if (!inside) return undefined
    const seen = new MutationObserver(() => setViewerRoot(document.querySelector('[data-ov-instance]')))
    seen.observe(document.body, { childList: true, subtree: true })
    return () => seen.disconnect()
  }, [])
  window.__assistantChrome = { set: (next) => setShown((was) => ({ ...was, ...next })) }
  useEffect(() => {
    let live = true
    void fetch(shown.src).then((r) => r.blob()).then((blob) => { if (live) setFile(new File([blob], shown.src.split('/').pop()!)) })
    return () => { live = false }
  }, [shown.src])
  const shownFile = <OfficeFile ref={viewer} data={file} theme={theme} locale={params.get('locale') ?? undefined} interactiveSheets={params.get('interactive') === '1'} showToolbar={shown.toolbar} style={{ flex: 1, minHeight: 0 }} />
  return (
    <div style={{ position: 'relative', height: '100vh', display: 'flex', flexDirection: docked ? 'row' : 'column' }}>
      {docked
        ? <>
            <div style={{ flex: 1, minWidth: 0, display: 'flex', flexDirection: 'column' }}>{shownFile}</div>
            <div style={{ flex: '0 0 320px', minHeight: 0 }}><OfficeAssistant viewer={viewer} agent={agent} placement="docked" /></div>
          </>
        : <>
            {shown.banner > 0 && <div style={{ flex: 'none', height: shown.banner }}>A host's banner</div>}
            {shownFile}
            {!inside ? <OfficeAssistant viewer={viewer} agent={agent} /> : viewerRoot && createPortal(<OfficeAssistant viewer={viewer} agent={agent} />, viewerRoot)}
          </>}
    </div>
  )
}

createRoot(document.getElementById('root')!).render(<Page />)
