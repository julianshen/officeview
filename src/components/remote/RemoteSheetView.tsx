/**
 * Stage 4a (S4 §6.1, §6.11): a tiles-mode stream session in the full local interactive viewer. Loaded lazily from
 * RemoteDocView when `document.sheets` is set; it mounts `InteractiveSheetDoc` (its chunk is shared with the local
 * viewer) over `streamShellDoc` (sheet names only) and a `StreamWorkbook` (the server's layouts and tiles).
 *
 * - **One shell per stream.** The viewer keys its mount on the identity of both its document and its source, so both
 *   are held per `RemoteOfficeDoc` (a WeakMap): a parent re-render never remounts the viewer or drops its tiles. The
 *   source is closed when the session ends, never on unmount (StrictMode's simulated unmount would close it for good).
 * - **No text, no copy, no find, no selection** (R6): the viewer shows positions only, and says so once (`stream.textOff`).
 * - **Stage 4b** (`manifest.sheetView === 1`): the viewer selects, resizes and fits as local mode does; search is always
 *   on, copy follows `can.copy` and the grid's text follows `caps.a11y` (both re-read on every manifest change), each
 *   answered by the server (S4 §6.7, P10, P15).
 * - **Controller** (LLM assistant Stage 2b): the host's controller ref reaches the viewer, which publishes its
 *   SheetBridge; `cells` reads through the server copy op, as the person's copy (InteractiveSheetDoc `streamRead`).
 * - **Print** is the server's static per-sheet units through `RemoteOfficeDoc.print` (the Stage 3b flow; the range
 *   picker counts sheets), started from the viewer's toolbar or Ctrl/Cmd+P; the viewer's screen never prints.
 */
import { useContext, useEffect, useRef, useState, type CSSProperties, type ReactElement, type RefObject } from 'react'
import InteractiveSheetDoc, { type SheetFrameStats } from '../xlsx/InteractiveSheetDoc'
import { StreamWorkbook, streamShellDoc } from '../xlsx/streamWorkbook'
import type { XlsxDocument } from '../../xlsx/types'
import type { RemoteOfficeDoc } from '../../stream/remote/remote-doc'
import type { Accent, ThemeMode } from '../theme'
import { useRemotePrint } from './RemotePrint'
import { REMOTE_ALERT_CLS, WORDS } from './notices'
import { MACROS_NOTICE_CODE } from '../../core/macros'
import { pythonNoticeKey } from '../../core/python'
import { copyFailure } from './RemoteText'
import { TextContext, useText } from '../../i18n/react'
import type { RemoteBridge } from '../controller/remoteBridge'
import type { SheetBridge } from '../controller/sheetBridge'

export interface RemoteSheetViewProps {
  document: RemoteOfficeDoc
  /** Show the macro line when the session says the upload carries macros (default true). */
  macroNotice?: boolean
  /** The line about the workbook's Python cells: running, run by this server, or saved results (default true). */
  pythonNotice?: boolean
  theme?: ThemeMode
  accent?: Accent
  customAccent?: string
  className?: string
  style?: CSSProperties
  background?: string
  allowPrint?: boolean
  /** The host's effective copy setting (RemoteDocView's): `false` stops the viewer controller's reads only. */
  allowCopy?: boolean
  title?: string
  /** False hides the identity bar, as on a local sheet (default true). */
  showToolbar?: boolean
  /** False hides the Appearance button, as on a local sheet (default true). */
  showAppearance?: boolean
  /** @internal The viewer's frame stats (the stream harness page). */
  onFrame?: (stats: SheetFrameStats) => void
  /** @internal The host's controller link (OfficeDoc): the sheet viewer publishes its SheetBridge on it. */
  controllerRef?: RefObject<RemoteBridge | SheetBridge | null>
}

interface StreamShell { doc: XlsxDocument; source: StreamWorkbook }
const shells = new WeakMap<RemoteOfficeDoc, StreamShell>()
/** The one shell document and source of a stream (created on first use, closed with the session). */
export function streamShellFor(document: RemoteOfficeDoc): StreamShell {
  let shell = shells.get(document)
  if (!shell) {
    const sheets = document.sheets
    if (!sheets) throw new TypeError('not a tiles-mode stream')
    const source = new StreamWorkbook(sheets, document.manifest.docRef)
    shell = { doc: streamShellDoc(sheets.list), source }
    shells.set(document, shell)
    void document.ended.then(() => source.close())
  }
  return shell
}

export default function RemoteSheetView(props: RemoteSheetViewProps): ReactElement {
  const { document: doc, theme, accent, customAccent, className, style, background, allowPrint = true, title, showToolbar, showAppearance, onFrame, controllerRef, allowCopy: hostCopy, macroNotice = true, pythonNotice = true } = props
  const t = useText(WORDS), tag = useContext(TextContext)?.tag
  // A copy's failure is worded each time it is shown, so it follows the language.
  const words = useRef(t); words.current = t
  const shell = streamShellFor(doc)
  const root = useRef<HTMLDivElement | null>(null)
  const print = useRemotePrint(doc, { allowPrint, themeRoot: root, noun: 'sheets', placement: 'toolbar', ...(title !== undefined ? { title } : {}) })
  // §10: a session that ends says so once; recovery is a host-driven re-open.
  const [ended, setEnded] = useState<string>()
  useEffect(() => {
    let live = true
    // A new document (the session was opened again) starts without the last one's ending.
    setEnded(undefined)
    void doc.ended.then((e) => { if (live && e) setEnded(e.code) })
    return () => { live = false }
  }, [doc])
  // A resume may change `can.copy` and `caps.a11y` (S3 item 2): the copy controls and grid text follow the manifest.
  // The person's copy follows the server only; the controller's reads also need the host's `allowCopy` (hostCopy).
  const [, setManifestRev] = useState(0)
  useEffect(() => doc.onManifestChange?.(() => setManifestRev((n) => n + 1)), [doc])
  const sheetView = doc.manifest.sheetView === 1
  // What the session says of the workbook's Python cells (re-read on every manifest change: a run's end changes it).
  const pythonKey = pythonNotice ? pythonNoticeKey(doc.manifest.notices) : undefined
  const allowCopy = doc.manifest.can.copy && sheetView
  // P10: the grid's text follows `caps.a11y` (re-read on every manifest change, as copy is; Review Focus 2).
  const a11y = sheetView ? doc.manifest.caps.a11y : 'off'
  return (
    <div ref={root} data-ov-remote-sheet="" className={className} style={{ display: 'flex', flexDirection: 'column', minHeight: 0, ...style }}>
      {ended ? <div role="alert" data-stream-error={ended} lang={tag} className={REMOTE_ALERT_CLS}>{t('stream.ended')}</div> : null}
      <InteractiveSheetDoc doc={shell.doc} source={shell.source}
        {...(theme !== undefined ? { theme } : {})} {...(accent !== undefined ? { accent } : {})} {...(customAccent !== undefined ? { customAccent } : {})} {...(title !== undefined ? { title } : {})} {...(showToolbar !== undefined ? { showToolbar } : {})} {...(showAppearance !== undefined ? { showAppearance } : {})} {...(background !== undefined ? { background } : {})} {...(onFrame ? { onFrame } : {})}
        allowCopy={allowCopy} showSearch={sheetView} {...(controllerRef ? { controllerRef: controllerRef as RefObject<SheetBridge | null> } : {})}
        remoteChrome={{ textUnavailable: t('stream.textOff'), macros: macroNotice && doc.manifest.notices.includes(MACROS_NOTICE_CODE), ...(pythonKey === undefined ? {} : pythonKey === 'core.python' ? { python: true as const } : { python: t(pythonKey) }), print: print.start, toolbar: print.ui, copyFailure: (e) => { const line = copyFailure(e, doc.manifest.caps.copy); return () => line(words.current) }, a11y, copyAllowed: () => hostCopy !== false && doc.manifest.can.copy && doc.manifest.sheetView === 1 }} />
    </div>
  )
}
