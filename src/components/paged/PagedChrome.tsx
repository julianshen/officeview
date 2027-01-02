import { useCanvasColors, type CanvasColors } from '../canvasColors'
/**
 * Paged-viewer chrome, loaded lazily by <OfficeDoc> (spec §6.10): the top
 * toolbar, the status line (portalled into OfficeDoc's fixed-height slot
 * below the pages), page tracking, the word count and the Find bar. Zoom
 * state and the keyboard paths stay eager in OfficeDoc, which hands props in.
 */
import { useContext, useDeferredValue, useEffect, useLayoutEffect, useMemo, useRef, useState, type MutableRefObject, type ReactElement, type ReactNode, type RefObject } from 'react'
import { controls } from '../../i18n/en/controls'
import { paged } from '../../i18n/en/paged'
import { TextContext, useText } from '../../i18n/react'
import { createPortal } from 'react-dom'
import type { Paintable } from '../../render/paint'
import { stepMatch, type SearchMatch } from '../../core/search'
import type { Transform } from '../../core/zoom'
import type { OfficeDocSource } from '../OfficeDoc'
import { SearchBar } from '../viewerControls'
import { MotionRoot } from '../motion/presets'
import { warnIfStylesMissing } from '../styleWarning'
import { X } from 'lucide-react'
import { Icon } from '../Icon'
import { toastCls } from '../ui/kit'
import { dockButton } from '../ui/chrome'
import { PAGED_BAND_HEIGHT } from './metrics'
import { PagedStatus, type PagedKind } from './PagedStatus'
import { PagedToolbar } from './PagedToolbar'
import { useTooltips } from '../ui/tooltip'
import { Spine } from './Spine'
import { FindInspector } from './FindInspector'
import { PAGED_TOOLBAR_HEIGHT } from './metrics'
import { PageCharts } from './PageCharts'
import type { PrintProblem } from './printDocument'
import { usePageTracking, type PagedLayout, type PageTracking, type PublishedTracking } from './usePageTracking'
import { matchInView, useMatchReveal, type Cover } from './useMatchReveal'
import { useWordCount } from './useWordCount'
import { TouchSelection, type TouchSelectionProps } from './TouchSelection'
import { keepFieldInView, keyboardInset } from './keyboardInset'

export { PagedToolbar } from './PagedToolbar'
export { PagedStatus } from './PagedStatus'

export interface PagedChromeProps {
  onPalette?(palette: CanvasColors & {key: string}): void
  document: OfficeDocSource
  /** Equations are drawn (OfficeDoc's `officeMath`), so the word count reads them as drawn. */
  officeMath?: boolean
  title?: string
  compact: boolean
  /** The pane has room for the status and zoom pills beside the dock. */
  wide?: boolean
  /** The viewer's appearance, for the identity bar's Appearance button; absent when the host hides it. */
  look?: import('../theme').Appearance
  /** The spine: its slot beside the pages, whether it shows (docked in its own column, or over the pages), and the reader's toggle. */
  spine?: { slot: HTMLElement | null; shown: boolean; docked: boolean; toggle(): void; close(): void }
  /** A match's line of text, for the Find inspector. Absent when copying is not allowed: no document text reaches the DOM. */
  snippet?(match: SearchMatch): string | undefined
  /** OfficeDoc's reserved desk band below the scroll container. */
  statusSlot: HTMLElement | null
  containerRef: RefObject<HTMLDivElement | null>
  layout: PagedLayout
  /** Receives the page tracking, which runs here even with the toolbar hidden. */
  trackingRef?: MutableRefObject<PublishedTracking | null>
  /** Called after page tracking is published and whenever its current page changes. */
  onTracking?(): void
  /** Bumped to bring the active match into view again even when it has not changed. */
  revealRequest?: number
  /** The active find match, revealed when it changes; set even with the find bar off (a controller search). */
  activeMatch?: SearchMatch
  transform: Transform
  setTransform(t: Transform): void
  /** The zoom shown in the readout (z0 while fit mode is on). */
  zoom: number
  onZoom(direction: 1 | -1): void
  /** Zoom to a factor of the natural size, for the zoom slider; with `maxZoom`, its upper end. */
  onZoomTo?(zoom: number): void
  maxZoom?: number
  /** The pane has room for the zoom slider beside the dock (the spine's threshold). */
  roomy?: boolean
  onReset(): void
  fitActive: boolean
  onFit(): void
  showZoom: boolean
  search: {
    inputRef: RefObject<HTMLInputElement | null>
    query: string
    onQuery(q: string): void
    matches: SearchMatch[]
    active: number
    setActive(update: (current: number) => number): void
    indexing: boolean
  } | null
  /** Undefined when copying is not allowed. */
  copy?: { state: 'idle' | 'done' | 'failed'; enabled: boolean; onCopy(): void }
  /** The text selection, for selecting by touch (handles, loupe). Undefined when copying is not allowed. */
  touch?: Pick<TouchSelectionProps, 'selection' | 'select' | 'index'>
  /** Print is offered only when allowed. */
  allowPrint: boolean
  /** Present offer, already gated to allowed slides documents. Everything
   * about its offer (busy, preload hint) is the toolbar's own lazy business. */
  present?: { start(from: 'beginning' | 'current', presenterView?: boolean): void }
  pages: readonly Paintable[]
  owner: object
  showToolbar: boolean
  /** A queued keyboard print, tagged with its document/layout owner. */
  print?: { owner: object }
  /** Bumped by a Cmd/Ctrl-F press that found no search input. */
  focusSearchRequest: number
}

export function kindOf(doc: OfficeDocSource): PagedKind {
  return 'slides' in doc ? 'slides' : 'sections' in doc ? 'document' : 'sheet-pages'
}

// Last Find request honoured per viewer (its container ref is stable), so a
// remount or re-enabled search never replays an old Cmd/Ctrl-F.
const honoured = new WeakMap<object, number>()

const NO_MATCHES: readonly SearchMatch[] = []

/** The chrome. What a reader sees of it waits for its text, with its place kept; the rest, such as the print guard, does not. */
export default function PagedChrome({ placeholder, ...p }: PagedChromeProps & { placeholder?: ReactNode }): ReactElement {
  const { containerRef, search } = p, said = useContext(TextContext), ready = !!said
  const t = useText(paged), c = useText(controls)
  // Page tracking and the active-match reveal outlive the toolbar: only
  // VisibleChrome unmounts with showToolbar={false}.
  useTooltips(containerRef)
  const tracking = usePageTracking(containerRef, p.layout, p.transform, p.setTransform)
  // The Find card lies over the pages' top right corner: a match under it is not in view.
  const [coverRev, setCoverRev] = useState(0)
  const cover = (): Cover | null => {
    const el = containerRef.current
    const card = el?.closest('[data-ov-theme-root]')?.querySelector('[data-officeview-ui="find-inspector"]')
    if (!el || !card) return null
    const c = card.getBoundingClientRect(), r = el.getBoundingClientRect()
    return c.bottom > r.top && c.left < r.right ? { left: c.left - r.left, bottom: c.bottom - r.top } : null
  }
  // An on-screen keyboard covers the pages' lower part while Find is typed in: a match under it is not in view.
  const keyboard = () => keyboardInset(containerRef.current)
  // As much room to scroll as the keyboard covers, so a match at the document's end (or on a short single page) can
  // come up above the keys. It is in the pages' scroller before the reveal below runs.
  const [keyboardRoom, setKeyboardRoom] = useState(0)
  // Room is for a pane that scrolls its pages. One that grows with them (a host that sets no height) would grow by the
  // room, lie further under the viewport, and ask for more: the room says so when it finds the pane taller, and goes.
  const paneGrows = useRef(false)
  useEffect(() => {
    const viewport = typeof window === 'undefined' ? null : window.visualViewport
    if (!viewport) return
    let last = 0
    const changed = () => {
      const next = keyboard()
      if (!next) paneGrows.current = false
      setKeyboardRoom(paneGrows.current ? 0 : next)
      if (next !== last) { last = next; setCoverRev((n) => n + 1) }
      keepFieldInView(containerRef.current, viewport)
    }
    viewport.addEventListener('resize', changed)
    viewport.addEventListener('scroll', changed)
    // The pages' own box moves too (Find opening a row above them) with no event from the viewport.
    const el = containerRef.current
    const ro = el && typeof ResizeObserver !== 'undefined' ? new ResizeObserver(changed) : undefined
    if (el) ro?.observe(el)
    return () => { viewport.removeEventListener('resize', changed); viewport.removeEventListener('scroll', changed); ro?.disconnect() }
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [containerRef])
  useMatchReveal(containerRef, p.layout, p.transform, p.activeMatch, tracking.reveal, p.revealRequest, cover, coverRev, keyboard)
  // A search made from the selection menu shows Find (a compact one expands) without taking focus.
  const [openFind, setOpenFind] = useState(0)
  const { trackingRef } = p
  // Published in an effect, never during render, so a StrictMode remount restores it.
  useEffect(() => {
    if (!trackingRef) return
    trackingRef.current = { ...tracking, inView: (m) => !!containerRef.current && matchInView(containerRef.current, p.layout, p.transform, m, cover(), keyboard()) }
    return () => { trackingRef.current = null }
  })
  useEffect(() => { p.onTracking?.() }, [tracking.current])
  const themeRoot = useMemo(() => ({ get current() { return containerRef.current?.closest('[data-ov-theme-root]') ?? null } }), [containerRef])
  // Root attribute observation handles prop-driven theme changes too.
  const palette = useCanvasColors(themeRoot, 'system')
  useEffect(() => { p.onPalette?.({...palette.colors, key: palette.key}) }, [palette, p.onPalette])
  // Once per page: is officeview.css loaded? (spec §5, R10)
  useEffect(() => { const root = themeRoot.current; if (root) warnIfStylesMissing(root) }, [themeRoot])
  const [problem, setProblem] = useState<PrintProblem>()
  useEffect(() => {
    if (p.allowPrint) return
    const root = containerRef.current?.closest<HTMLElement>('[data-ov-theme-root]')
    if (!root || getComputedStyle(root).getPropertyValue('--ov-sentinel').trim() === '1') return
    const id = root.getAttribute('data-ov-instance')
    if (id === null) return
    // CSS string escaping, not identifier escaping: React ids may contain
    // punctuation, and an embedding host may supply quotes or control bytes.
    const quoted = id.replace(/[\x00-\x1f\x7f"\\]/g, c => `\\${c.codePointAt(0)!.toString(16)} `)
    const style = root.ownerDocument.createElement('style')
    style.setAttribute('data-ov-print-guard', '')
    style.textContent = `@media print{[data-ov-instance="${quoted}"]{display:none!important}}`
    root.ownerDocument.head.append(style)
    return () => style.remove()
  }, [containerRef, p.allowPrint, p.owner])
  const printing = useRef<AbortController | null>(null)
  // The document whose Print was clicked before its pages arrived.
  const early = useRef<unknown>(null)
  const beginPrint = () => {
    printing.current?.abort()
    early.current = p.allowPrint && !p.pages.length ? p.owner : null
    if (!p.allowPrint || !p.pages.length) return
    const root = containerRef.current?.closest<HTMLElement>('[data-ov-theme-root]')
    if (!root) return
    const controller = new AbortController()
    printing.current = controller
    setProblem(undefined)
    void printLoader.load().then(m => {
      if (!controller.signal.aborted) return m.printDocument(p.pages, root, {
        signal: controller.signal, title: p.title,
        onNotice: why => { if (!controller.signal.aborted) setProblem(why) },
      })
    }).catch(() => {
      if (!controller.signal.aborted) setProblem('failed')
    })
  }
  useEffect(() => {
    setProblem(undefined)
    return () => { printing.current?.abort() }
  }, [p.owner, p.pages, p.allowPrint])
  useEffect(() => () => { early.current = null }, [p.owner, p.allowPrint])
  useEffect(() => {
    if (p.print?.owner === p.owner || early.current === p.owner) beginPrint()
    // Pages may arrive after a shortcut or a click. Restoring permission must never
    // replay a cancelled request; the separate owner effect aborts it.
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [p.print, p.owner, p.pages])
  // A request made while search was off is dropped, not replayed later. One made before the text is ready waits for it.
  const request = search && p.focusSearchRequest > (honoured.get(containerRef) ?? 0) ? p.focusSearchRequest : 0
  useEffect(() => { if (ready) honoured.set(containerRef, Math.max(honoured.get(containerRef) ?? 0, p.focusSearchRequest)) }, [p.focusSearchRequest, containerRef, ready])

  const kind = kindOf(p.document)
  // Blank until the language is ready.
  const notice = problem && c(problem === 'too-large' ? 'controls.printTooLarge' : 'controls.printFailed')
  return <>
    {!ready ? placeholder : p.showToolbar && <VisibleChrome {...p} tracking={tracking} focusSearchRequest={request} beginPrint={beginPrint} onCoverChange={() => setCoverRev((n) => n + 1)} openFindRequest={openFind} />}
    {keyboardRoom > 0 && p.transform.zoom <= 1 && containerRef.current && createPortal(<KeyboardRoom inset={keyboardRoom} onGrows={() => { paneGrows.current = true; setKeyboardRoom(0) }} />, containerRef.current)}
    {ready && <PageCharts pages={p.pages} kind={kind} selectable={!!p.copy} />}
    {ready && p.touch && <TouchSelection {...p.touch} containerRef={containerRef} pages={p.pages} copy={p.copy} transform={p.transform} displayWidth={p.layout.displayWidth}
      find={search && p.showToolbar ? (text) => { search.onQuery(text); setOpenFind((n) => n + 1) } : undefined} />}
    <div data-ov-print-notice="" data-officeview-chrome="" lang={said?.tag}
      style={{ position: 'absolute', bottom: (p.showToolbar ? PAGED_BAND_HEIGHT[p.wide ? 'pill' : 'line'] : 0) + 8, left: 8, right: 8, zIndex: 10, pointerEvents: notice ? 'auto' : 'none' }}
      className={notice ? `${toastCls} ov:flex ov:items-center ov:gap-2` : undefined}>
      <span role="status" className="ov:min-w-0" style={{ overflowWrap: 'anywhere' }}>{notice}</span>
      {notice && <button type="button" aria-label={t('paged.printDismiss')} onClick={() => setProblem(undefined)}
        className={`${dockButton} ov:shrink-0`}><Icon icon={X} name="x" /></button>}
    </div>
  </>
}

/**
 * Room to scroll at the end of the pages while an on-screen keyboard covers `inset` px of them: as much as the
 * keyboard covers, plus what a document shorter than its pane leaves empty, so that even its last line can be
 * scrolled up above the keys. Mounted in the pages' scroller, after the pages.
 */
function KeyboardRoom({ inset, onGrows }: { inset: number; onGrows(): void }): ReactElement {
  const ref = useRef<HTMLDivElement | null>(null)
  useLayoutEffect(() => {
    const el = ref.current, pane = el?.parentElement, pages = pane?.firstElementChild
    if (!el || !pane) return
    const end = pages ? pages.getBoundingClientRect().bottom - pane.getBoundingClientRect().top + pane.scrollTop : 0
    el.style.height = `${inset + Math.max(0, pane.clientHeight - end)}px`
    // A pane that took the whole room in without scrolling follows its pages (a host that sets no height): room
    // there only feeds itself. Read here, before anything is painted.
    if (pane.scrollHeight <= pane.clientHeight + 1) { el.style.height = '0px'; onGrows() }
  })
  return <div ref={ref} aria-hidden="true" data-officeview-ui="keyboard-room" style={{ height: inset, flex: 'none', pointerEvents: 'none' }} />
}

// The headless print/guard service never mounts the word counter. Hiding the
// toolbar unmounts this subtree and runs its cleanup. Page tracking and match
// reveal stay in PagedChrome, which the visible viewer mounts either way.
function VisibleChrome(p: PagedChromeProps & { tracking: PageTracking; beginPrint(): void; onCoverChange(): void; openFindRequest: number }): ReactElement {
  // The Find card can be closed without ending Find: it stays away for that query, and comes back with a new
  // query or with Ctrl/Cmd+F.
  const [closedFor, setClosedFor] = useState<string | null>(null)
  useEffect(() => { if (p.focusSearchRequest) setClosedFor(null) }, [p.focusSearchRequest])
  // The Find inspector lists matches a render behind: bringing the active match into view never waits on the list.
  const listed = useDeferredValue(p.search?.matches ?? NO_MATCHES)
  const listedActive = useDeferredValue(p.search?.active ?? -1)
  const { containerRef, layout, search, tracking, beginPrint } = p
  const words = useWordCount(p.document, p.officeMath)
  const kind = kindOf(p.document)
  const total = layout.specs.length
  const current = Math.min(tracking.current, Math.max(0, total - 1)) + 1

  const go = (index: number) => tracking.goTo(Math.max(0, Math.min(total - 1, index)))
  return (
    <MotionRoot>
      <PagedToolbar
        title={p.title}
        kind={kind}
        current={current}
        total={total}
        onPrev={() => go(current - 2)}
        onNext={() => go(current)}
        zoom={p.zoom}
        onZoomIn={() => p.onZoom(1)}
        onZoomOut={() => p.onZoom(-1)}
        onZoomTo={p.roomy ? p.onZoomTo : undefined}
        maxZoom={p.maxZoom}
        onResetZoom={p.onReset}
        onFit={p.onFit}
        fitActive={p.fitActive}
        search={search && (
          <SearchBar
            variant="inline"
            inputRef={search.inputRef}
            query={search.query}
            onQuery={search.onQuery}
            count={search.matches.length}
            active={search.active}
            indexing={search.indexing}
            onPrev={() => search.setActive((c) => stepMatch(search.matches, c, -1))}
            onNext={() => search.setActive((c) => stepMatch(search.matches, c, 1))}
          />
        )}
        {...(p.copy ? { onCopy: p.copy.onCopy, copyEnabled: p.copy.enabled } : {})}
        copyState={p.copy?.state ?? 'idle'}
        {...(p.allowPrint ? { onPrint: beginPrint } : {})}
        present={p.present}
        compact={p.compact}
        wide={p.wide}
        look={p.look}
        spine={p.spine && !p.compact ? { pressed: p.spine.shown, onToggle: p.spine.toggle } : undefined}
        showSearch={!!search}
        showZoom={p.showZoom}
        focusSearchRequest={p.focusSearchRequest}
        onEscapeToDocument={() => containerRef.current?.focus()}
        onFindShortcut={() => setClosedFor(null)}
        openFindRequest={p.openFindRequest}
        overSpine={p.spine?.docked}
      />
      {p.spine?.shown && p.spine.slot && createPortal(
        <Spine pages={p.pages} kind={kind} current={current} onGo={go} overlay={!p.spine.docked}
          onEscape={p.spine.docked ? undefined : () => { p.spine!.close(); containerRef.current?.closest('[data-ov-theme-root]')?.querySelector<HTMLElement>('[data-ov-control="spine"]')?.focus() }} />,
        p.spine.slot)}
      {search && !p.compact && search.query.trim() !== '' && closedFor !== search.query && (
        <FindInspector
          top={PAGED_TOOLBAR_HEIGHT.regular + 12}
          kind={kind}
          matches={listed}
          active={listedActive}
          indexing={search.indexing}
          snippet={p.snippet}
          onPick={(i) => search.setActive(() => i)}
          onPrev={() => search.setActive((c) => stepMatch(search.matches, c, -1))}
          onNext={() => search.setActive((c) => stepMatch(search.matches, c, 1))}
          onClose={() => { setClosedFor(search.query); search.inputRef.current?.focus() }}
          onResize={p.onCoverChange}
        />
      )}
      {p.statusSlot && createPortal(<PagedStatus kind={kind} current={current} total={total} words={words} band={p.wide ? 'pill' : 'line'} />, p.statusSlot)}
    </MotionRoot>
  )
}

export const printLoader = {load: () => import('./printDocument')}
