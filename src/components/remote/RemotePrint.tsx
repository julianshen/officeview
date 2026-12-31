/**
 * Stage 3b print in the remote view (spec §4.2): the Print button, the
 * page-range dialog under a cap, the progress line and the notices. Only
 * server-drawn print rasters (`RemoteOfficeDoc.print`) are printed, through
 * the shared hidden-iframe surface (`printRasters`, loaded on demand); the
 * on-screen canvases never print. Every element is `data-ov-remote-chrome`.
 */
import { useContext, useEffect, useRef, useState, type KeyboardEvent, type ReactElement, type RefObject } from 'react'
import { Printer } from 'lucide-react'
import { TextContext, useText } from '../../i18n/react'
import type { Manifest } from '../../stream/manifest'
import type { RemoteOfficeDoc } from '../../stream/remote/remote-doc'
import { Icon } from '../Icon'
import { WORDS, type Line } from './notices'
import { buttonCls, dialogBackdropCls, dialogPanelCls, dialogTitleCls, errorAlertCls, footnoteCls, inputBaseCls } from '../ui/kit'

const TOO_LARGE: Line = (t) => t('controls.printTooLarge')
const FAILED: Line = (t) => t('controls.printFailed')

/** The notice for a refused or failed print job. */
export function printFailure(e: unknown): Line {
  const { code, limit } = (e ?? {}) as { code?: unknown; limit?: unknown }
  const n = typeof limit === 'number' ? limit : undefined
  if (code === 'print-too-large') return n !== undefined ? (t) => t('stream.printLimit', { n }) : TOO_LARGE
  if (code === 'print-quota-exhausted' && n !== undefined) return (t) => t('stream.printQuota', { n })
  if (code === 'rate-limited') return (t) => t('stream.busy')
  return FAILED
}

const capped = (caps: NonNullable<Manifest['caps']['print']>) => caps.maxPages !== null || caps.maxSessionPages !== null
/** A 1-based page number in 1..count, or undefined. */
const pageNo = (s: string, count: number) => {
  const n = s.trim() === '' ? NaN : Number(s)
  return Number.isInteger(n) && n >= 1 && n <= count ? n : undefined
}

export interface RemotePrint {
  /** The button, dialog, progress line and notice (null when print is not allowed and nothing is showing). */
  ui: ReactElement | null
  /** Ctrl/Cmd+P: starts the flow when allowed; ignored while a job runs or the dialog is open. */
  start(): void
}

/** Where the remote controls sit: floating over the pages (`overlay`) or inline in the sheet viewer's toolbar. */
export type RemotePlacement = 'overlay' | 'toolbar'

const BAR: Record<RemotePlacement, string> = {
  overlay: 'ov:absolute ov:top-2 ov:left-3 ov:flex ov:flex-wrap ov:items-center ov:gap-2 ov:max-w-[calc(100%-24px)]',
  toolbar: 'ov:relative ov:flex ov:flex-wrap ov:items-center ov:gap-1',
}

/** The Print and Present buttons (S4-R9): outline over the pages, ghost in a toolbar. */
export function remoteButtonCls(placement: RemotePlacement): string {
  return placement === 'overlay' ? buttonCls('outline', 'sm') : `${buttonCls('ghost')} ov:shrink-0`
}

/** A remote control's visible label: in a toolbar it is visually hidden on a coarse pointer (the icon stays). */
export const remoteLabel = (placement: RemotePlacement, text: string): ReactElement | string =>
  placement === 'toolbar' ? <span className="ov:coarse:sr-only">{text}</span> : text

/** `lead`: controls shown first in the same bar (the remote view's Present button). Stage 4a (tiles mode, where each
 * unit is one sheet's static print unit): `noun` names the units in the range dialog (default `'pages'`), and
 * `placement` lays the bar out over the pages (default) or inline in the sheet viewer's toolbar. */
export function useRemotePrint(doc: RemoteOfficeDoc, o: { allowPrint: boolean; title?: string; themeRoot: RefObject<HTMLElement | null>; lead?: ReactElement | null; noun?: 'pages' | 'sheets'; placement?: RemotePlacement }): RemotePrint {
  const t = useText(WORDS), tag = useContext(TextContext)?.tag
  const sheets = o.noun === 'sheets'
  const placement = o.placement ?? 'overlay'
  // A resume may replace the manifest (caps and can.print): re-render and re-read.
  const [, setManifestRev] = useState(0)
  useEffect(() => doc.onManifestChange?.(() => setManifestRev((n) => n + 1)), [doc])
  // A session that ends (revoked, expired, closed…) can print nothing more:
  // print is then off for this document, which stops the network job and a
  // surface still importing or loading its images (the frame never prints).
  // Keyed by the document, so an old document's late end changes nothing.
  const [endedDoc, setEndedDoc] = useState<RemoteOfficeDoc>()
  useEffect(() => {
    let live = true
    // stopAll at once (not on the next render's effect): an image load landing
    // before React re-renders must already find the surface aborted.
    void doc.ended.then(() => { if (live) { stopAll(); setEndedDoc(doc) } })
    return () => { live = false }
  }, [doc])
  const ended = endedDoc === doc
  // caps.print is null only when the server has print off: a `can.print`
  // that says otherwise is contradictory and fails closed.
  const allowed = o.allowPrint && !ended && doc.manifest.can.print && doc.manifest.caps.print !== null
  const caps = doc.manifest.caps.print
  const count = doc.manifest.units.list.length

  const [range, setRange] = useState<{ from: string; to: string }>()
  const [progress, setProgress] = useState<{ done: number; total: number }>()
  const [notice, setNotice] = useState<Line>()
  const job = useRef<AbortController | null>(null)
  // The last job handed to the print surface: its frame lives until afterprint.
  const surface = useRef<AbortController | null>(null)
  const stopAll = () => { job.current?.abort(); job.current = null; surface.current?.abort(); surface.current = null }
  const printBtn = useRef<HTMLButtonElement | null>(null)
  const fromInput = useRef<HTMLInputElement | null>(null)
  const dialogRef = useRef<HTMLDivElement | null>(null)

  // Losing permission (or a new document) aborts a running job silently and closes the dialog.
  useEffect(() => {
    if (allowed) return
    stopAll()
    setRange(undefined); setProgress(undefined)
  }, [allowed])
  // After a session end the viewer's ended banner is the only message.
  useEffect(() => { if (ended) setNotice(undefined) }, [ended])
  useEffect(() => stopAll, [doc]) // eslint-disable-line react-hooks/exhaustive-deps
  // A replaced document starts clean: the old job's progress, range and notice
  // are reset during render (the old job is aborted by the cleanup above, and
  // its late callbacks are dropped by `live()`).
  const [shownDoc, setShownDoc] = useState(doc)
  if (shownDoc !== doc) { setShownDoc(doc); setRange(undefined); setProgress(undefined); setNotice(undefined) }
  useEffect(() => { if (range) fromInput.current?.focus() }, [range !== undefined]) // eslint-disable-line react-hooks/exhaustive-deps

  const run = (from: number, to: number) => {
    if (job.current || !allowed || count < 1) return
    surface.current?.abort(); surface.current = null
    const ac = new AbortController()
    job.current = ac
    const live = () => !ac.signal.aborted && job.current === ac
    const finish = () => { if (job.current === ac) { job.current = null; setProgress(undefined) } }
    setNotice(undefined)
    setProgress({ done: 0, total: to - from + 1 })
    void (async () => {
      try {
        const pages = await doc.print({ from, to }, { signal: ac.signal, onProgress: (done, total) => { if (live()) setProgress({ done, total }) } })
        if (!live()) return
        const m = await import('../paged/printDocument')
        // The frame is hosted outside the view's root, which is display:none in
        // print media; the frame's own print() prints only the frame document.
        const root = o.themeRoot.current?.ownerDocument.body
        if (!live() || !root) return
        surface.current = ac
        await m.printRasters(pages, root, {
          signal: ac.signal, ...(o.title !== undefined ? { title: o.title } : {}), printLabel: t('controls.print'),
          onNotice: (problem) => { if (!ac.signal.aborted) setNotice(() => (problem === 'too-large' ? TOO_LARGE : FAILED)) },
        })
      } catch (e) {
        // An abort (Cancel, unmount, permission lost) shows nothing.
        if (live()) setNotice(() => printFailure(e))
      } finally { finish() }
    })()
  }

  const closeDialog = () => { setRange(undefined); (printBtn.current ?? o.themeRoot.current)?.focus() }
  const start = () => {
    if (!allowed || job.current || range || count < 1) return
    if (!caps || !capped(caps)) { run(0, count - 1); return }
    setRange({ from: '1', to: String(Math.min(count, caps.maxPages ?? count)) })
  }

  const from = range ? pageNo(range.from, count) : undefined
  const to = range ? pageNo(range.to, count) : undefined
  const valid = from !== undefined && to !== undefined && from <= to
  const submit = () => { if (!valid) return; setRange(undefined); run(from - 1, to - 1) }
  const onDialogKey = (e: KeyboardEvent) => {
    if (e.key === 'Escape') { e.preventDefault(); e.stopPropagation(); closeDialog() }
    else if (e.key === 'Enter' && (e.target as Element).tagName === 'INPUT') { e.preventDefault(); e.stopPropagation(); submit() }
    else if (e.key === 'Tab') {
      // Focus stays inside the modal (the PivotGroupDialog pattern).
      const nodes = [...(dialogRef.current?.querySelectorAll<HTMLButtonElement | HTMLInputElement>('button, input') ?? [])].filter((n) => !n.disabled)
      if (!nodes.length) return
      const first = nodes[0]!, last = nodes[nodes.length - 1]!, active = dialogRef.current?.ownerDocument.activeElement
      if (e.shiftKey && active === first) { e.preventDefault(); last.focus() }
      else if (!e.shiftKey && active === last) { e.preventDefault(); first.focus() }
    }
  }

  const numberInput = (label: string, key: 'from' | 'to') => (
    <label className="ov:inline-flex ov:items-center ov:gap-2 ov:text-sm">{label}
      <input type="number" min={1} max={count} step={1} value={range![key]} ref={key === 'from' ? fromInput : undefined}
        onChange={(e) => { const v = e.target.value; setRange((r) => r && { ...r, [key]: v }) }}
        className={`${inputBaseCls} ov:w-20`} />
    </label>
  )
  const running = progress !== undefined
  const heading = sheets ? t('stream.printSheets') : t('stream.printPages')
  const ui = allowed || notice || o.lead ? (
    <div data-ov-remote-chrome="" lang={tag} className={BAR[placement]}>
      {o.lead}
      {allowed ? (
        <button type="button" data-ov-print-button="" ref={printBtn} disabled={running} onClick={start} className={remoteButtonCls(placement)}>
          <Icon icon={Printer} name="printer" size={14} />{remoteLabel(placement, t('controls.print'))}
        </button>
      ) : null}
      {running ? (
        <span className="ov:inline-flex ov:items-center ov:gap-2 ov:whitespace-nowrap ov:rounded-control ov:border ov:border-border ov:bg-surface ov:px-2 ov:py-0.5 ov:text-sm ov:text-muted">
          <span aria-live="polite">{t('stream.preparing', { n: progress.done, total: progress.total })}</span>
          <button type="button" onClick={() => { job.current?.abort() ; job.current = null; setProgress(undefined) }} className={buttonCls('ghost', 'sm')}>{t('stream.cancel')}</button>
        </span>
      ) : null}
      {notice ? <span role="alert" data-ov-print-notice="" className={`${errorAlertCls} ov:bg-surface ov:wrap-anywhere`}>{notice(t)}</span> : null}
      {range && allowed ? (
        // The modal shell (S4-R5): a press on the scrim or on the panel's text neither closes the dialog nor moves
        // focus out of it (the scroller around it is focusable); only the inputs and buttons take focus.
        <div className={dialogBackdropCls} onMouseDown={(e) => { if (!(e.target as Element).closest('input, button')) e.preventDefault() }}>
          <div ref={dialogRef} role="dialog" aria-modal="true" aria-label={heading} data-ov-remote-chrome="" onKeyDown={onDialogKey} className={dialogPanelCls}>
            <div className="ov:flex ov:flex-col ov:gap-3">
              <h2 className={dialogTitleCls}>{heading}</h2>
              <div className="ov:flex ov:flex-wrap ov:gap-3">{numberInput(t('stream.from'), 'from')}{numberInput(t('stream.to'), 'to')}</div>
              {caps?.maxPages != null ? <div className={footnoteCls}>{sheets ? t('stream.upToSheets', { n: caps.maxPages }) : t('stream.upToPages', { n: caps.maxPages })}</div> : null}
              {caps?.maxSessionPages != null ? <div className={footnoteCls}>{sheets ? t('stream.sessionSheets', { n: caps.maxSessionPages }) : t('stream.sessionPages', { n: caps.maxSessionPages })}</div> : null}
              <div className="ov:flex ov:justify-end ov:gap-2 ov:pt-3">
                <button type="button" onClick={closeDialog} className={buttonCls('outline')}>{t('stream.cancel')}</button>
                <button type="button" disabled={!valid} onClick={submit} className={buttonCls('default')}>{t('controls.print')}</button>
              </div>
            </div>
          </div>
        </div>
      ) : null}
    </div>
  ) : null
  return { ui, start }
}
