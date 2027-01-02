/**
 * The remote document view (§6.3/§8.2/§8.3), loaded lazily from <OfficeDoc>.
 * Each unit is a canvas sized in CSS px at scale 1; a unit is painted at the
 * scale bucket for devicePixelRatio when it nears the viewport. Stage 3a adds
 * server-answered search, selection and copy and the screen-reader text layer
 * (RemoteText.tsx); Stage 3b prints server-drawn print rasters
 * (RemotePrint.tsx), never these canvases. Stage 3c presents a streamed deck
 * (Present button, F5, the `present()` handle): the eager start in present.ts
 * over this view's show host, then the lazy remote show (stream/remote/show.ts).
 * Two fingers, or Ctrl/Cmd and the wheel, zoom the view (RemoteZoom.ts); a finger held on the text selects it
 * (RemoteTouchSelection.tsx).
 * With copy and text a11y both off the view says so once (`stream.textOff`).
 * Stage 4a: a tiles-mode session (`document.sheets` set) is routed, before any
 * units-mode hook runs, to the lazy RemoteSheetView (the interactive sheet
 * viewer over server tiles); no unit, text or a11y request is sent for it.
 */
import { Presentation } from 'lucide-react'
import { flushSync } from 'react-dom'
import { lazy, Suspense, useContext, useEffect, useId, useLayoutEffect, useRef, useState, type CSSProperties, type MutableRefObject, type ReactElement, type RefObject } from 'react'
import type { RemoteOfficeDoc } from '../../stream/remote/remote-doc'
import type { RemoteBridge, RemoteShow } from '../controller/remoteBridge'
import type { SheetBridge } from '../controller/sheetBridge'
import { presentRemote } from '../../stream/remote/present-start'
import { defaultPlatform, type OfficeViewerHandle, type PresentOptions, type PresentPlatform, type SlideShowDiagnostic, type SlideShowMotion } from '../present'
import { accentVars, themeRootProps, useAppearance, type Accent, type ThemeMode } from '../theme'
import { Icon } from '../Icon'
import { remoteButtonCls, useRemotePrint } from './RemotePrint'
import { UnitWrap, useRemoteText, type RemoteFind } from './RemoteText'
import { RemoteTouchSelection } from './RemoteTouchSelection'
import { SHARP_KEPT, sharpBucket, shrinkCanvas, useRemoteZoom } from './RemoteZoom'
import { bucketFor } from '../../stream/remote/remote-doc'
import { hubOf } from '../controller/sheetHub'
import { REMOTE_ALERT_CLS, WORDS } from './notices'
import { MACROS_NOTICE_CODE } from '../../core/macros'
import { pythonNoticeKey } from '../../core/python'
import { core } from '../../i18n/en/core'
import { TextContext, useText } from '../../i18n/react'
import type { TextSource } from '../../i18n/types'

export interface RemoteDocViewProps {
  document: RemoteOfficeDoc
  /** Show the macro line when the session says the upload carries macros (default true). */
  macroNotice?: boolean
  /** The line about a workbook's Python cells: running, run by this server, or saved results (default true). */
  pythonNotice?: boolean
  theme?: ThemeMode
  accent?: Accent
  customAccent?: string
  className?: string
  style?: CSSProperties
  background?: string
  pageGapPx?: number
  allowPrint?: boolean
  /**
   * The host's effective copy setting (<OfficeDoc>'s, <OfficeFile>'s after a protection header): `false` stops the
   * viewer controller's text reads. The person's own copy follows the server's `can.copy`.
   */
  allowCopy?: boolean
  title?: string
  /** As on <OfficeDoc>: the host may withhold presenting; the server's `can.present` decides too. */
  allowPresent?: boolean
  presentShortcuts?: boolean
  slideShowMotion?: SlideShowMotion
  onSlideShowStart?: () => void
  onSlideShowEnd?: () => void
  /** Streamed slide index (hidden slides not counted, R19). */
  onSlideShowSlideChange?: (slideIndex: number, buildIndex: number) => void
  onSlideShowDiagnostic?: (diagnostic: SlideShowDiagnostic) => void
  /** <OfficeDoc>'s ref handle reaches this view's start through here while it is mounted. */
  presentRef?: MutableRefObject<OfficeViewerHandle['present'] | null>
  /** @internal Tests inject the full-screen/popup platform. */
  __presentPlatform?: PresentPlatform
  /** @internal <OfficeDoc>'s controller link: the view publishes its bridge here. */
  controllerRef?: RefObject<RemoteBridge | SheetBridge | null>
}

/** Belt and braces under the always-hidden root: the chrome (search bar,
 * print controls, hit/selection boxes, screen-reader layer, status line, all
 * marked data-ov-remote-chrome) never prints. Owned by this view, so local
 * documents' print behaviour is untouched. */
/** A line of the view's own words stays in sight while a zoomed page scrolls sideways under it. */
const STAY: CSSProperties = { position: 'sticky', left: 0 }
const PRINT_CSS = '@media print { [data-ov-remote-chrome] { display: none !important; } }'
/** The floating Print/Present row: its 8 px offset (`ov:top-2`) plus one kit control, 44 px on a coarse pointer. */
const CONTROL_ROW_HEIGHT = 'ov:h-[calc(8px+var(--ov-control-height))] ov:coarse:h-[calc(8px+max(var(--ov-control-height),44px))]'
const CONTROL_ROW_TOP = 'ov:top-[calc(8px+var(--ov-control-height))] ov:coarse:top-[calc(8px+max(var(--ov-control-height),44px))]'
/** The view's own print guard, so hiding the screen canvases never depends on
 * officeview.css being loaded: this instance's root is display:none in print
 * media. CSS string escaping (as in PagedChrome), not identifier escaping:
 * React ids may contain punctuation. */
export function remotePrintGuard(instance: string): string {
  const quoted = instance.replace(/[\x00-\x1f\x7f"\\]/g, (c) => `\\${c.codePointAt(0)!.toString(16)} `)
  return `@media print{[data-ov-theme-root][data-ov-instance="${quoted}"]{display:none!important}}`
}

function SheetViewFailed(): ReactElement {
  return <div role="alert" data-stream-error="viewer-unavailable" lang={useContext(TextContext)?.tag}>{useText(core)('core.sheetFailed')}</div>
}
/** Stage 4a: the tiles-mode sheet view, in its own chunk (it reuses the InteractiveSheetDoc chunk). */
const RemoteSheetView = lazy(() => import('./RemoteSheetView').catch((e: unknown) => (console.warn('[officeview] chunk not loaded', e), { default: SheetViewFailed })))

/** Host props that do not apply to a remote document are ignored: the baked
 * mark is authoritative (no `watermark`), the person's copy follows the server's
 * `can.copy` (the host's `allowCopy={false}` stops only the controller's reads),
 * and print follows the server's `can.print`. A tiles-mode session
 * (`document.sheets`, fixed for the sid) opens in the sheet viewer; every other
 * prop, the viewer's @internal ones included, passes through to it. */
export default function RemoteDocView(props: RemoteDocViewProps): ReactElement | null {
  // Its code and its language load side by side; nothing shows until both are here.
  const ready = useContext(TextContext)
  // Python cells: a run's fresh results are a second document (`onFresh`). It is shown in place of the one the host
  // handed over, in a view of its own, and the host's document still closes both.
  const [fresh, setFresh] = useState<{ of: RemoteOfficeDoc; document: RemoteOfficeDoc }>()
  const given = props.document
  useEffect(() => given.onFresh?.((document) => setFresh({ of: given, document })), [given])
  if (!ready) return null
  const shown = fresh?.of === given ? { ...props, document: fresh.document } : props
  const key = shown === props ? 'saved' : 'fresh'
  if (shown.document.sheets) return <Suspense fallback={null}><RemoteSheetView key={key} {...shown} /></Suspense>
  return <RemoteUnitsView key={key} {...shown} />
}

function RemoteUnitsView({
  document: doc, theme: hostTheme, accent: hostAccent, customAccent: hostCustomAccent, className, style, background, pageGapPx = 16, allowPrint = true, title,
  allowPresent = true, presentShortcuts = true, slideShowMotion = 'auto', onSlideShowStart, onSlideShowEnd, onSlideShowSlideChange, onSlideShowDiagnostic,
  presentRef, __presentPlatform = defaultPlatform, controllerRef, allowCopy, macroNotice = true, pythonNotice = true,
}: RemoteDocViewProps): ReactElement {
  const { theme, accent, customAccent } = useAppearance(hostTheme, hostAccent, hostCustomAccent)
  const coreText = useText(core), t = useText(WORDS), source = useContext(TextContext), tag = source?.tag
  // A run's end changes the manifest's Python notice: read it again then.
  const [, setNoticeRev] = useState(0)
  useEffect(() => doc.onManifestChange?.(() => setNoticeRev((n) => n + 1)), [doc])
  const pythonKey = pythonNotice ? pythonNoticeKey(doc.manifest.notices) : undefined
  const canvases = useRef<Array<HTMLCanvasElement | null>>([])
  const units = doc.manifest.units.list
  const scroller = useRef<HTMLDivElement | null>(null)
  const text = useRemoteText(doc, scroller)
  const root = useRef<HTMLDivElement | null>(null)
  const instance = useId()
  /**
   * The slideshow's `from: 'current'` slide: the unit under the middle of the view (the last when the view is past every
   * unit's bottom). The controller's current unit is the most visible one (useRemoteBridge).
   */
  const currentUnit = () => {
    const r = scroller.current
    if (!r) return 0
    const box = r.getBoundingClientRect(), mid = box.top + box.height / 2
    const list = canvases.current.slice(0, doc.manifest.units.list.length)
    const i = list.findIndex((c) => c && c.getBoundingClientRect().bottom > mid)
    return i < 0 ? Math.max(0, list.length - 1) : i
  }
  const scrollToUnit = (i: number) => {
    const r = scroller.current, c = canvases.current[i]
    // Its own scrollTop only: never scrollIntoView, so host ancestors never scroll.
    if (r && c) r.scrollTop += c.getBoundingClientRect().top - r.getBoundingClientRect().top - pageGapPx
  }
  // The running show and its document (its onStart came, its onEnd not yet): a ref, so the controller sees a start or
  // an end at once; the re-render publishes the bridge, whose commit tells the controller's listeners.
  const showing = useRef<{ doc: RemoteOfficeDoc; session: RemoteShow } | null>(null)
  const [, setShowRev] = useState(0)
  const present = useRemotePresent(doc, scroller, { currentUnit, scrollToUnit }, {
    allowPresent, slideShowMotion, platform: __presentPlatform, text: source,
    callbacks: {
      onStart: (session) => { showing.current = { doc, session }; setShowRev((n) => n + 1); onSlideShowStart?.() },
      onEnd: () => {
        if (showing.current?.doc === doc) showing.current = null
        setShowRev((n) => n + 1)
        onSlideShowEnd?.()
      },
      onSlideChange: onSlideShowSlideChange, onDiagnostic: onSlideShowDiagnostic,
    },
  })
  useRemoteBridge(controllerRef, doc, scroller, canvases, { scrollToUnit, show: () => (showing.current?.doc === doc ? showing.current.session : null), find: text.find, hostCopy: allowCopy !== false })
  useLayoutEffect(() => {
    if (!presentRef) return
    presentRef.current = present.start
    return () => { presentRef.current = null }
  })
  const showFailed = (['core.showFailed', 'core.showNoMemory'] as const).find((id) => core[id] === present.notice)
  const presentButton = present.offered
    ? (
      <button type="button" data-ov-present-button="" onClick={() => void present.start({ from: 'beginning' }).catch(() => {})} className={remoteButtonCls('overlay')}>
        <Icon icon={Presentation} name="presentation" size={14} />{t('controls.present')}
      </button>
    )
    : null
  const print = useRemotePrint(doc, { allowPrint, themeRoot: root, lead: presentButton, ...(title !== undefined ? { title } : {}) })
  const findTop = useFindBelowBar(!!(text.bar && print.ui))
  // The observer below is created per document; it reaches the latest a11y handler through this ref.
  const a11yVisible = useRef(text.a11yVisible)
  a11yVisible.current = text.a11yVisible
  const textOff = !doc.manifest.can.copy && !doc.manifest.can.textA11y
  // §10: a session that ends (revoked, expired, oversized frame…) says so once;
  // recovery is a host-driven re-open.
  const [ended, setEnded] = useState<string>()
  useEffect(() => {
    let live = true
    // A new document (the session was opened again) starts without the last one's ending.
    setEnded(undefined)
    void doc.ended.then((e) => { if (live && e) setEnded(e.code) })
    return () => { live = false }
  }, [doc])
  // The zoom has rested: the units in view are asked for again, sharper (the effect below sets this per document).
  const sharpen = useRef<() => void>(() => {})
  const zoom = useRemoteZoom(scroller, doc, pageGapPx, () => sharpen.current())
  const zoomNow = useRef(zoom.zoom)
  zoomNow.current = zoom.zoom
  useEffect(() => {
    /** Each painted unit's scale bucket; `sharp` lists those above the opening bucket, the latest last. */
    const painted = new Map<number, number>(), inView = new Set<number>(), ac = new AbortController()
    let sharp: number[] = []
    const dpr = typeof window !== 'undefined' ? window.devicePixelRatio || 1 : 1
    const buckets = () => doc.manifest.recorder.scalesBuckets
    // The canvases outlive a document (a session opened again keeps them): none counts as painted by this one yet.
    for (const c of canvases.current) if (c) delete c.dataset.painted
    // One paint of a unit at a time: an earlier, coarser answer must not land on its canvas after a sharper one.
    const busy = new Map<number, Promise<void>>()
    const paint = (i: number): Promise<void> => {
      const next = (busy.get(i) ?? Promise.resolve()).then(() => (ac.signal.aborted ? undefined : paintNow(i)))
      busy.set(i, next)
      return next
    }
    const paintNow = (i: number): Promise<void> => {
      const c = canvases.current[i], u = units[i]
      if (!c || !u) return Promise.resolve()
      const base = bucketFor(1, dpr, buckets())
      // At zoom 1 a unit is painted once, as the view opens; zoomed, at the bucket for the size it has on screen.
      const bucket = zoomNow.current > 1 ? sharpBucket(c.getBoundingClientRect().width / u.w, dpr, buckets(), u) : base
      const had = painted.get(i)
      if (had !== undefined && had >= bucket) return Promise.resolve()
      painted.set(i, bucket)
      return doc.paint(i, bucket === base ? 1 : bucket / dpr, dpr, c, ac.signal).then(() => {
        if (ac.signal.aborted) return
        c.dataset.painted = '1'
        if (bucket <= base) return
        sharp = [...sharp.filter((j) => j !== i), i]
        // A sharper picture is kept for the few units last looked at; an older one out of view gets its first size back.
        const old = sharp.find((j) => !inView.has(j))
        if (sharp.length > SHARP_KEPT && old !== undefined) {
          const oc = canvases.current[old], was = painted.get(old)
          if (oc && was) shrinkCanvas(oc, Math.round(oc.width * base / was))
          painted.set(old, base)
          sharp = sharp.filter((j) => j !== old)
        }
      }, () => { if (had === undefined) painted.delete(i); else painted.set(i, had) })
    }
    sharpen.current = () => { for (const i of inView) void paint(i) }
    if (typeof IntersectionObserver !== 'function') { units.forEach((_, i) => { inView.add(i); paint(i); a11yVisible.current(i, true) }); return () => ac.abort() }
    const io = new IntersectionObserver((entries) => {
      for (const e of entries) {
        const i = Number((e.target as HTMLElement).dataset.unit)
        // Screen-reader text follows only the units actually in view (each 'unit'-mode answer is audited).
        a11yVisible.current(i, e.isIntersecting)
        if (e.isIntersecting) inView.add(i); else inView.delete(i)
        if (!e.isIntersecting) continue
        // The unit entering view and its neighbours.
        for (const j of [i - 1, i, i + 1]) if (j >= 0 && j < units.length) paint(j)
      }
    }, { rootMargin: '200px' })
    for (const c of canvases.current) if (c) io.observe(c)
    return () => { sharpen.current = () => {}; io.disconnect(); ac.abort() }
  }, [doc, units])
  return (
    // The screen canvases never print, by any path (browser menu included):
    // data-ov-print is always "false" on the themed instance root, which the
    // print guard (officeview.css) matches as
    // [data-ov-theme-root][data-ov-instance][data-ov-print="false"]. Printing
    // is server-drawn print rasters only (RemotePrint.tsx).
    <div ref={root} {...themeRootProps(theme, instance, accent)} data-ov-locale={tag} data-ov-print="false" className={className} style={{ ...accentVars(accent, customAccent), ...style }}
      onKeyDown={(e) => {
        // F5, Shift+F5 from the current slide, Alt+F5 Presenter View (as the local viewer);
        // Ctrl/Cmd+F5 stays the browser's hard reload.
        if (e.key === 'F5' && presentShortcuts && present.offered && !(e.ctrlKey || e.metaKey)) {
          e.preventDefault()
          void present.start({ from: e.shiftKey ? 'current' : 'beginning', ...(e.altKey ? { presenterView: true } : {}) }).catch(() => {})
          return
        }
        if ((e.metaKey || e.ctrlKey) && !e.altKey && e.key.toLowerCase() === 'p') {
          // Always swallowed: the browser's own print would print the (hidden) screen.
          e.preventDefault()
          print.start()
          return
        }
        text.onKeyDown(e)
      }}>
      <style data-ov-print-guard="">{remotePrintGuard(instance)}</style>
      <style>{PRINT_CSS}</style>
      <div ref={scroller} data-officeview-root="" role="document" aria-label={title ?? doc.manifest.name} tabIndex={0}
        // Two fingers are this view's zoom, not the browser's zoom of the whole page. Positioned: the selection's handles
        // and menu are placed in its content and scroll with it.
        style={{ position: 'relative', overflow: 'auto', height: '100%', background: background ?? 'var(--ov-color-backdrop)', touchAction: 'pan-x pan-y' }}>
        {/* One line is always reserved: a copy message coming or going must not
            shift the units under a drag in progress. It comes first, so no floating control covers it. */}
        <div role="status" data-officeview-notice="" data-ov-remote-chrome="" lang={tag} className="ov:text-sm ov:text-muted ov:px-3" style={{ minHeight: '1lh', ...STAY }}>{text.message ?? [textOff ? t('stream.textOff') : '', macroNotice && doc.manifest.notices.includes(MACROS_NOTICE_CODE) ? coreText('core.macros') : '', pythonKey === undefined ? '' : pythonKey === 'core.python' ? coreText('core.python') : t(pythonKey)].filter(Boolean).join(' · ')}</div>
        {/* The alert rows come before the floating Print/Present row too (ruling S5-C5): the bar, its wrapped
            mid-print chip and Find, all placed under that row, then cover none of them. */}
        {present.notice ? <div role="alert" data-ov-present-notice="" data-ov-remote-chrome="" lang={showFailed ? tag : tag && 'en'} className={REMOTE_ALERT_CLS} style={STAY}>{showFailed ? coreText(showFailed) : present.notice}</div> : null}
        {ended ? <div role="alert" data-stream-error={ended} lang={tag} className={REMOTE_ALERT_CLS} style={STAY}>{t('stream.ended')}</div> : null}
        {/* The floating controls stay at the top of the scroller (zero height: opening Find moves nothing). Under the
            Print/Present row, the search bar floats one row lower (under the whole bar once it wraps), so on a narrow view
            it never covers those buttons. */}
        {text.bar || print.ui ? (
          <div ref={findTop.float} data-ov-remote-chrome="" style={{ position: 'sticky', top: 0, left: 0, height: 0, zIndex: 6 }}>
            {print.ui}
            {text.bar && print.ui ? <div className={`ov:absolute ov:inset-x-0 ${CONTROL_ROW_TOP}`} style={findTop.top === undefined ? undefined : { top: findTop.top }}>{text.bar}</div> : text.bar}
          </div>
        ) : null}
        {/* The Print/Present row's own space, so it covers neither the notice nor the first unit at rest. */}
        {print.ui ? <div ref={findTop.spacer} aria-hidden="true" data-ov-remote-chrome="" className={CONTROL_ROW_HEIGHT} /> : null}
        <div style={{ display: 'flex', flexDirection: 'column', alignItems: 'center', gap: pageGapPx, padding: pageGapPx, ...zoom.column }}>
          {units.map((u, i) => (
            <UnitWrap key={i} index={i} w={u.w} h={u.h} {...(zoom.zoom > 1 ? { width: zoom.unitWidth(u)! } : {})} boxes={text.boxes(i)} layer={text.layer(i)} {...(text.onPointerDown ? { onPointerDown: text.onPointerDown } : {})}>
              <canvas data-unit={i} ref={(el) => { canvases.current[i] = el }} aria-hidden="true"
                style={{ display: 'block', width: zoom.unitWidth(u) ?? u.w, maxWidth: zoom.zoom > 1 ? 'none' : '100%', height: 'auto', aspectRatio: `${u.w} / ${u.h}`, background: '#fff', boxShadow: 'var(--ov-shadow-page, 0 1px 3px rgba(0,0,0,.2))' }} />
            </UnitWrap>
          ))}
        </div>
        {text.touch ? <RemoteTouchSelection scroller={scroller} units={units} touch={text.touch} zoom={zoom.zoom} /> : null}
      </div>
      {/* The show host (slideshow spec 4.1): always mounted, empty and hidden, inside the theme root. */}
      <div ref={present.host} data-officeview-show="" tabIndex={-1} style={{ visibility: 'hidden' }} />
    </div>
  )
}

/**
 * Find under the Print/Present bar (restyle stage 5, S5-R4): while both show, the bar (the floating strip's first
 * child) is watched; once it wraps past the one row the spacer holds (a mid-print chip, a notice), Find's wrapper gets
 * an inline `top` at the bar's bottom (its 8 px offset plus its height), as CONTROL_ROW_TOP does for one row. At one
 * row those classes place it.
 */
function useFindBelowBar(active: boolean) {
  const float = useRef<HTMLDivElement | null>(null)
  const spacer = useRef<HTMLDivElement | null>(null)
  const [top, setTop] = useState<number>()
  useLayoutEffect(() => {
    const bar = float.current?.firstElementChild
    if (!active || !(bar instanceof HTMLElement) || typeof ResizeObserver === 'undefined') { setTop(undefined); return }
    const measure = () => {
      const bottom = bar.offsetTop + bar.offsetHeight
      // Committed before the frame paints, so Find never shows over the grown bar.
      flushSync(() => setTop(bottom > (spacer.current?.offsetHeight ?? 0) ? bottom : undefined))
    }
    const ro = new ResizeObserver(measure)
    ro.observe(bar)
    if (spacer.current) ro.observe(spacer.current)
    return () => ro.disconnect()
  }, [active])
  return { float, spacer, top }
}

/**
 * The part of the view the person can see, in client px: the scroller's box within the window's layout viewport. A host
 * that sizes the viewer to its content gives a scroller as tall as the document, of which the window shows only part.
 */
function seenBox(view: HTMLElement) {
  const r = view.getBoundingClientRect(), win = view.ownerDocument.defaultView
  const top = Math.max(r.top, 0), left = Math.max(r.left, 0)
  const bottom = Math.max(top, win ? Math.min(r.bottom, win.innerHeight) : r.bottom)
  const right = Math.max(left, win ? Math.min(r.right, win.innerWidth) : r.right)
  return { top, bottom, left, right, height: bottom - top, width: right - left }
}

/** Whether two client boxes share an area: a positive width and height (a box of zero width, such as the visible part
 * of a view entirely outside the window, shares none). */
function overlaps(a: { top: number; bottom: number; left: number; right: number }, b: { top: number; bottom: number; left: number; right: number }): boolean {
  return Math.min(a.bottom, b.bottom) - Math.max(a.top, b.top) > 0 && Math.min(a.right, b.right) - Math.max(a.left, b.left) > 0
}

/**
 * The controller's current unit: the one with the most pixels the person can see, ties to the first, as the paged
 * viewer's page tracking (paged/pageTracking.ts). A unit shorter than half the view scrolled to the top is the current one.
 */
function mostVisibleUnit(view: HTMLElement | null, list: ReadonlyArray<HTMLCanvasElement | null>): number {
  if (!view) return 0
  const box = seenBox(view)
  let best = 0, bestPx = 0
  list.forEach((c, i) => {
    if (!c) return
    const r = c.getBoundingClientRect(), px = Math.min(box.bottom, r.bottom) - Math.max(box.top, r.top)
    if (px > bestPx) { best = i; bestPx = px }
  })
  return best
}

/**
 * The units view's controller link (controller/remoteBridge.ts), published after each commit through the host's
 * `controllerRef` and its hub. The view is not remounted per document, so the epoch comes from the document's
 * identity, and bumps again when its session ends. A scroll of the view, and a controller move, notify the hub.
 */
function useRemoteBridge(controllerRef: RefObject<RemoteBridge | SheetBridge | null> | undefined, doc: RemoteOfficeDoc, scroller: MutableRefObject<HTMLDivElement | null>, canvases: MutableRefObject<Array<HTMLCanvasElement | null>>, view: {
  scrollToUnit(i: number): void; show(): RemoteShow | null; find: RemoteFind; hostCopy: boolean
}) {
  const at = useRef<{ doc: RemoteOfficeDoc; epoch: number; ended: boolean }>(null)
  useLayoutEffect(() => {
    if (!controllerRef) return
    const hub = hubOf(controllerRef)
    // A replayed effect (StrictMode) keeps the document's epoch.
    if (at.current?.doc !== doc) at.current = { doc, epoch: ++hub.epoch, ended: false }
    const mine = at.current
    let live = true
    void doc.ended.then(() => {
      if (!live || mine.ended) return
      mine.ended = true
      mine.epoch = ++hub.epoch
      hub.notify()
    })
    return () => { live = false }
  }, [doc, controllerRef])
  useLayoutEffect(() => {
    const mine = at.current
    if (!controllerRef || !mine) return
    const hub = hubOf(controllerRef)
    const { find } = view
    /** Hit i's first box (the whole unit when it has none) in client px, with the view's box. */
    const boxOf = (i: number) => {
      const hit = find.hits()[i], r = scroller.current, c = hit && canvases.current[hit.unit], u = hit && doc.manifest.units.list[hit.unit]
      if (!r || !c || !u) return undefined
      const cr = c.getBoundingClientRect(), sy = u.h ? cr.height / u.h : 1, sx = u.w ? cr.width / u.w : 1, b = hit.rects[0]
      const top = cr.top + (b ? b.y * sy : 0), left = cr.left + (b ? b.x * sx : 0)
      return { view: seenBox(r), top, bottom: b ? top + b.height * sy : cr.bottom, left, right: b ? left + b.width * sx : cr.right }
    }
    const across = (box: NonNullable<ReturnType<typeof boxOf>>) => Math.min(box.right, box.view.right) - Math.max(box.left, box.view.left) > 0
    const bridge: RemoteBridge = {
      type: 'units',
      get epoch() { return mine.epoch },
      kind: () => doc.manifest.kind,
      units: () => doc.manifest.units.list,
      ended: () => mine.ended,
      // The server's permission, read live, and the host's, as of this commit (a host change re-renders).
      copyAllowed: () => doc.manifest.can.copy && view.hostCopy,
      copy: (range) => doc.copy(range),
      currentUnit: () => mostVisibleUnit(scroller.current, canvases.current.slice(0, doc.manifest.units.list.length)),
      scrollToUnit: (i) => {
        if (at.current !== mine) return
        view.scrollToUnit(i); hub.notify()
      },
      unitInView: (i) => {
        const r = scroller.current, c = canvases.current[i]
        if (!r || !c) return false
        const a = seenBox(r), b = c.getBoundingClientRect()
        return overlaps(a, b)
      },
      presenting: () => !!view.show() && !mine.ended,
      show: () => (mine.ended ? null : view.show()),
      searchAllowed: () => doc.manifest.can.search,
      query: find.query,
      queryRev: find.queryRev,
      caseSensitive: find.caseSensitive,
      setQuery: find.setQuery,
      searchSettled: find.searchSettled,
      hits: () => find.hits().map((h) => ({ unit: h.unit, rects: h.rects.map((b) => ({ x: b.x, y: b.y, w: b.width, h: b.height })) })),
      searchDone: find.searchDone,
      searchError: find.searchError,
      activeHit: find.activeHit,
      setActiveHit: (i) => {
        if (at.current !== mine) return
        find.setActive(i)
        const box = boxOf(i), r = scroller.current
        // Its own scroll position only, the hit centred (sideways only when it is off screen sideways): never
        // scrollIntoView, so host ancestors never scroll.
        if (box && r) {
          r.scrollTop = Math.max(0, r.scrollTop + (box.top + box.bottom) / 2 - (box.view.top + box.view.height / 2))
          if (!across(box)) r.scrollLeft = Math.max(0, r.scrollLeft + (box.left + box.right) / 2 - (box.view.left + box.view.width / 2))
        }
        hub.notify()
      },
      hitInView: (i) => {
        const box = boxOf(i)
        return !!box && Math.min(box.bottom, box.view.bottom) - Math.max(box.top, box.view.top) > 0 && across(box)
      },
      subscribe: hub.subscribe,
    }
    controllerRef.current = bridge
    hub.notify()
    return () => { if (controllerRef.current === bridge) controllerRef.current = null }
  })
  useEffect(() => {
    const r = scroller.current
    if (!controllerRef || !r) return
    const hub = hubOf(controllerRef)
    const onScroll = () => hub.notify()
    // The view's own scroll, and any scroll around it (the window, a host ancestor): what the person sees moves with both.
    const win = r.ownerDocument.defaultView
    win?.addEventListener('scroll', onScroll, { passive: true, capture: true })
    // On unmount a waiting controller call hears that this view's bridge is gone (its layout cleanup cleared it).
    return () => { win?.removeEventListener('scroll', onScroll, { capture: true }); hub.notify() }
  }, [controllerRef, scroller])
}

/**
 * Presenting a streamed deck: offered while the server's `can.present`, the
 * host's `allowPresent` and the session all allow it (re-read on a resume).
 * `start` calls `presentRemote` (the eager prologue) synchronously (the
 * gesture rule); the start belongs to the document epoch (a new document,
 * unmount, `allowPresent` withdrawn or the session's end cancels it, even
 * while the show module is still loading, or ends the show). The navigation
 * callbacks speak unit (page) indices.
 */
function useRemotePresent(doc: RemoteOfficeDoc, scroller: MutableRefObject<HTMLDivElement | null>, nav: { currentUnit(): number; scrollToUnit(i: number): void }, o: {
  allowPresent: boolean; slideShowMotion: SlideShowMotion; platform: PresentPlatform; text: TextSource | undefined
  callbacks: Parameters<typeof presentRemote>[0]['callbacks']
}) {
  const host = useRef<HTMLDivElement | null>(null)
  const epoch = useRef<AbortController | null>(null)
  const gen = useRef(0)
  const [notice, setNotice] = useState('')
  const [, setManifestRev] = useState(0)
  useEffect(() => doc.onManifestChange?.(() => setManifestRev((n) => n + 1)), [doc])
  const [endedDoc, setEndedDoc] = useState<RemoteOfficeDoc>()
  useEffect(() => {
    let live = true
    void doc.ended.then(() => { if (live) setEndedDoc(doc) })
    return () => { live = false }
  }, [doc])
  useLayoutEffect(() => {
    const c = epoch.current = new AbortController()
    gen.current++
    // A terminal end (revoked, expired, closed) aborts this document's epoch only.
    void doc.ended.then(() => c.abort())
    return () => c.abort()
  }, [doc, o.allowPresent])
  const allow = o.allowPresent && endedDoc !== doc
  const start = (opts?: PresentOptions) => {
    setNotice('')
    const r = scroller.current
    const back = r?.ownerDocument.activeElement ?? null
    const run = presentRemote({
      doc, host: host.current!, opts, platform: o.platform, text: o.text, generation: gen.current, allow, motion: o.slideShowMotion, signal: epoch.current!.signal,
      callbacks: {
        ...o.callbacks,
        currentSlide: nav.currentUnit,
        scrollToSlide: nav.scrollToUnit,
        restoreFocus() {
          const own = back?.ownerDocument
          const el = back?.isConnected && back !== own?.body && back !== own?.documentElement ? back : r
          ;(el as HTMLElement | null)?.focus?.()
        },
      },
    })
    run.catch((e) => e.code == 'load-failed' && setNotice(e.message))
    return run
  }
  return { host, start, notice, offered: allow && doc.manifest.can.present }
}
