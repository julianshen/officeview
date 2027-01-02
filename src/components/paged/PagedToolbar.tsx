/**
 * The Word/PowerPoint chrome (Precision Paper §3): one `role="toolbar"` drawn
 * in three places. The element itself is the identity bar at the top: the
 * mark, the file name, its extension tag, the View only chip and Find. Its
 * two out-of-flow children sit over the desk band under the pages: the
 * command dock (page navigation, copy, print, Present) in the middle and the
 * zoom pill on the right. Compact (coarse pointer or a narrow pane): 44px
 * targets, zoom inside the dock, Find collapsed to an icon button that opens
 * the field in the identity bar, and Fit/Copy/Print in a More menu.
 * Presentational: all document state arrives as props (see PagedChrome).
 */
import { useContext, useId, useLayoutEffect, useRef, useState, type ReactElement, type ReactNode } from 'react'
import { Ban, Check, ChevronDown, ChevronLeft, ChevronRight, Copy, Loader2, Minus, MoveHorizontal, PanelLeft, Plus, Presentation, Printer, Search } from 'lucide-react'
import { controls } from '../../i18n/en/controls'
import { paged } from '../../i18n/en/paged'
import { TextContext, useText } from '../../i18n/react'
import type { T } from '../../i18n/types'
import { showLoader } from '../present'
import { Icon } from '../Icon'
import { MoreMenu, type MoreItem } from './MoreMenu'
import { Menu, MenuItem } from '../ui/menu'
import { buttonCls, focusRing, iconButtonCls } from '../ui/kit'
import { m } from 'motion/react'
import { Presence, Tick, tick, useMotionProps } from '../motion/presets'
import { PAGED_TOOLBAR_HEIGHT, SPINE_WIDTH } from './metrics'
import { AppearanceMenu } from '../ui/appearance'
import { DOCK, DOCK_DIVIDER, dockButton, dockReadout, ExtensionTag, IDENTITY_BAR, Mark, PILL, ViewOnly } from '../ui/chrome'
import type { PagedKind } from './PagedStatus'

export interface PagedToolbarProps {
  title?: string
  kind: PagedKind
  /** 1-based page (or slide) in view. */
  current: number
  total: number
  onPrev(): void
  onNext(): void
  /** Shown zoom (z0 while fit mode is on). */
  zoom: number
  onZoomIn(): void
  onZoomOut(): void
  /** The spine is docked: the wrapper is padded for it, and the bar reaches back over that room. */
  overSpine?: boolean
  /** Ctrl/Cmd+F was pressed inside the chrome (the toolbar focuses the Find field itself). */
  onFindShortcut?(): void
  /** The zoom slider (a roomy pane only): zoom to a factor of the natural size, up to `maxZoom`. */
  onZoomTo?(zoom: number): void
  maxZoom?: number
  /** The readout button resets the zoom (aria-label "Reset zoom"). */
  onResetZoom(): void
  onFit(): void
  fitActive: boolean
  /** The inline Find bar. */
  search?: ReactNode
  /** Omitted when copying is not allowed. */
  onCopy?: () => void
  /** False while there is no selection to copy. */
  copyEnabled?: boolean
  copyState: 'idle' | 'done' | 'failed'
  /** Omitted when printing is not allowed. */
  onPrint?: () => void
  /** Present offer (slides only): the start only — the busy state and the
   * preload hint are the toolbar's own lazy business. */
  present?: { start(from: 'beginning' | 'current', presenterView?: boolean): void }
  /** The viewer's appearance: shows the Appearance button unless the host fixed both parts. */
  look?: import('../theme').Appearance
  /** The spine toggle (regular layouts only): pressed while the spine shows. */
  spine?: { pressed: boolean; onToggle(): void }
  compact: boolean
  /** The pane has room for the status and zoom pills beside the dock; Present then carries its label. */
  wide?: boolean
  showSearch: boolean
  /** Bumped to show Find without focusing it (a search made from the selection menu): a compact Find expands. */
  openFindRequest?: number
  showZoom: boolean
  /** A non-zero value not seen before expands Find and focuses its input. */
  focusSearchRequest: number
  onEscapeToDocument(): void
}

const COPY_STATE = { idle: 'idle', done: 'copied', failed: 'blocked' } as const
/** Dock controls. Regular: a control-height square in the 48px dock; compact: 44px on any pointer. */
const button = (compact: boolean) => `${dockButton}${compact ? ' ov:min-h-11 ov:min-w-11' : ''} ov:shrink-0`
/** The zoom pill's controls (regular only): kit ghost icon buttons on the pill's surface. */
const PILL_BUTTON = `${iconButtonCls} ov:shrink-0 ov:aria-pressed:bg-hover ov:aria-pressed:text-text`
const READOUT = 'ov:shrink-0 ov:min-w-11 ov:tabular-nums'
/** The zoom readout: a small ghost button; compact (in the dock) keeps px-1 so it is no wider at 375px. */
const readout = (compact: boolean) => compact
  ? `${dockReadout.replace('ov:px-2', 'ov:px-1')} ${READOUT} ov:min-h-11`
  : `${buttonCls('ghost', 'sm')} ${READOUT}`
/** Copy grows to show "Copied", so it has a minimum width, not a fixed size. */
const copyButton = (btn: string) => btn.replace('ov:size-(--ov-control-height) ov:p-0', 'ov:h-(--ov-control-height) ov:min-w-(--ov-control-height) ov:px-1.5 ov:py-0')
/** Compact drops the in-group gaps, and only the position text may shrink: at 375px seven 44px targets leave it about 59px, and a 4-digit count needs more. */
const navGroup = (compact: boolean) => compact ? 'ov:flex ov:items-center ov:gap-0 ov:min-w-0 ov:shrink' : 'ov:flex ov:items-center ov:gap-0.5 ov:shrink-0'
const POSITION = 'ov:px-1 ov:text-sm ov:text-on-dock ov:tabular-nums ov:whitespace-nowrap'
/** Compact drops the group dividers: 44px targets need the width at 375px. */
const divider = (compact: boolean) => (compact ? null : <span className={DOCK_DIVIDER} aria-hidden="true" />)
/** Present, the one primary: the accent, split into the start and its options. */
const PRESENT_MAIN = `${buttonCls('default', 'sm').replace('ov:rounded-control', 'ov:rounded-l-control')} ov:shrink-0 ov:min-w-(--ov-control-height)`
const PRESENT_MORE = `${buttonCls('default', 'icon').replace('ov:rounded-control', 'ov:rounded-r-control').replace('ov:size-(--ov-control-height)', 'ov:h-(--ov-control-height) ov:w-6')} ov:shrink-0 ov:border-l ov:border-on-accent/30`

/** Realm-safe: `instanceof HTMLInputElement` is false for an input in a popup or iframe. */
const isInput = (t: unknown): t is HTMLInputElement => (t as Element | null)?.tagName === 'INPUT'

/** Where focus goes when the layout crosses the compact threshold. */
/**
 * The zoom slider (Precision Paper §5 `ov-slider`): the viewer's own range, 100% to its maximum, in 10% steps, with a
 * tick at each 100%. It sets the same zoom the buttons step through; arrow keys step it as on any native range.
 * `appearance: auto` brings back the native track and ticks, which the theme root's reset removes.
 */
function ZoomSlider({ zoom, max, onZoomTo }: { zoom: number; max: number; onZoomTo(zoom: number): void }): ReactElement {
  const c = useText(controls), f = useContext(TextContext)?.f
  const id = useId()
  const percent = Math.round(zoom * 100)
  return (
    <>
      <input type="range" data-ov-control="zoom-slider" aria-label={c('controls.zoom')} min={100} max={max * 100} step={10} value={Math.min(max * 100, Math.max(100, percent))} aria-valuetext={f?.percent(zoom)} list={id}
        onChange={(e) => onZoomTo(Number(e.target.value) / 100)}
        className={`ov:w-28 ov:h-(--ov-control-height) ov:my-0 ov:mx-1 ov:p-0 ov:border-0 ov:bg-transparent ov:appearance-auto ov:text-ring ov:accent-ring ov:cursor-pointer ov:shrink-0 ov:rounded-item ${focusRing}`} />
      <datalist id={id}>{Array.from({ length: Math.floor(max) }, (_, i) => <option key={i} value={(i + 1) * 100} />)}</datalist>
    </>
  )
}

const COUNTERPART: Record<string, string> = { fit: 'more', copy: 'more', print: 'more', more: 'fit', find: 'search', present: 'more', 'present-more': 'more', spine: 'more' }

/** Present items for the compact More menu (the split control does not fit
 * at 375px): a start moves focus into the show, so the menu must not steal
 * it back. Presenter View starts from the beginning, as Alt+F5 does. */
const presentationItems = (present: NonNullable<PagedToolbarProps['present']>, t: T<typeof paged>): MoreItem[] => [
  { key: 'present-beginning', label: t('paged.fromBeginning'), icon: <Icon icon={Presentation} name="presentation" />, onSelect: () => present.start('beginning'), takeFocus: true },
  { key: 'present-current', label: t('paged.fromCurrent'), icon: <Icon icon={Presentation} name="presentation" />, onSelect: () => present.start('current'), takeFocus: true },
  { key: 'present-presenter', label: t('paged.presenterView'), icon: <Icon icon={Presentation} name="presentation" />, onSelect: () => present.start('beginning', true), takeFocus: true },
]

/** The Present split control (spec §4.1): the main button starts from the
 * current slide; the menu offers From beginning, From current slide and
 * Presenter View (from the beginning, as Alt+F5) with
 * the More-menu keyboard contract: opens on the first item, Arrow/Home/End
 * move, Escape and Tab and outside clicks close it and return focus. */
function PresentMenu(p: { present: NonNullable<PagedToolbarProps['present']>; label: boolean }): ReactElement {
  const t = useText(paged), c = useText(controls)
  const [busy, setBusy] = useState(false)

  // Preload hint (spec §4.1, §5.3): one fetch per control; the catch keeps an
  // offline hover from surfacing an unhandled rejection. Every hint also
  // re-reads already-granted screen details into the viewer document's
  // prepared placement (S2-3), so an unplugged screen does not linger.
  const chunk = useRef<ReturnType<typeof showLoader.load>>(null)
  const preload = (e: { currentTarget: Element }) => {
    const d = e.currentTarget.ownerDocument
    void (chunk.current ??= showLoader.load()).then((m) => m.prepareScreens(d)).catch(() => {})
  }
  // Busy while the show module is being fetched for a start (all show state
  // stays south of the lazy seam); the settle clears it — an already-loaded
  // module joins the same inflight resolution.
  const start = (from: 'beginning' | 'current', presenterView?: boolean) => {
    setBusy(true)
    p.present.start(from, presenterView)
    void showLoader.load().catch(() => {}).finally(() => setBusy(false))
  }

  // a start moves focus into the show host: the item closes without refocusing
  const item = (label: string, from: 'beginning' | 'current', presenterView?: boolean) => (
    <MenuItem keepFocus icon={<Icon icon={Presentation} name="presentation" size={14} />} onSelect={() => start(from, presenterView)}>
      {label}
    </MenuItem>
  )

  return (
    <div className="ov:relative ov:flex ov:shrink-0">
      <button
        type="button"
        data-ov-control="present"
        data-testid="officeview-present"
        aria-label={c('controls.present')}
        title={t('paged.presentHint')}
        aria-busy={busy || undefined}
        onPointerEnter={preload}
        onFocus={preload}
        onClick={() => start('current')}
        className={PRESENT_MAIN}
      >
        {busy
          ? <Icon icon={Loader2} name="loader" className="ov:motion-safe:animate-spin" />
          : <Icon icon={Presentation} name="presentation" />}
        {p.label && <span aria-hidden="true">{c('controls.present')}</span>}
      </button>
      <Menu
        label={t('paged.presentOptions')}
        align="end"
        prefer="above"
        touch={false}
        refocusOnOutside
        trigger={(props) => (
          <button
            {...props}
            type="button"
            aria-label={t('paged.presentOptions')}
            title={t('paged.presentOptions')}
            data-ov-control="present-more"
            onPointerEnter={preload}
            onFocus={preload}
            onClick={(e) => { preload(e); props.onClick() }}
            className={PRESENT_MORE}
          >
            <Icon icon={ChevronDown} name="chevron-down" />
          </button>
        )}
      >
        {item(t('paged.fromBeginning'), 'beginning')}
        {item(t('paged.fromCurrent'), 'current')}
        {item(t('paged.presenterView'), 'beginning', true)}
      </Menu>
    </div>
  )
}

export function PagedToolbar(p: PagedToolbarProps): ReactElement {
  const { compact, kind } = p, slides = kind === 'slides'
  const t = useText(paged), c = useText(controls), said = useContext(TextContext), tag = said?.tag
  const root = useRef<HTMLDivElement | null>(null)
  const [expanded, setExpanded] = useState(false)
  const focusKey = useRef<string | null>(null)
  const pendingFocus = useRef<string | null>(null)
  const seenRequest = useRef(0)
  const btn = button(compact)
  const copied = useMotionProps(tick)
  const findOpen = p.showSearch && (!compact || expanded)

  const control = (key: string): HTMLElement | null =>
    root.current?.querySelector<HTMLElement>(key === 'search' ? 'input[type=search]' : `[data-ov-control="${key}"]`) ?? null

  // Cmd/Ctrl-F (possibly queued while the chunk loaded): expand and focus Find.
  // A mounted input is focused at once (an already-open Find re-renders
  // nothing, so a deferred focus would never run); otherwise Find expands first.
  useLayoutEffect(() => {
    const req = p.focusSearchRequest
    if (!p.showSearch || req <= 0 || req === seenRequest.current) return
    seenRequest.current = req
    const input = control('search') as HTMLInputElement | null
    if (input) { input.focus(); input.select(); return }
    setExpanded(true)
    pendingFocus.current = 'search'
  }, [p.focusSearchRequest, p.showSearch])

  const seenOpen = useRef(p.openFindRequest ?? 0)
  useLayoutEffect(() => {
    const req = p.openFindRequest ?? 0
    if (req === seenOpen.current) return
    seenOpen.current = req
    if (p.showSearch) setExpanded(true)
  }, [p.openFindRequest, p.showSearch])

  // Crossing the compact threshold: focus moves to the counterpart control,
  // and a focused Find stays open.
  const wasCompact = useRef(compact)
  useLayoutEffect(() => {
    if (wasCompact.current === compact) return
    wasCompact.current = compact
    const key = focusKey.current
    if (!key || root.current?.contains(root.current.ownerDocument.activeElement)) return
    const next = control(key) ? key : COUNTERPART[key] ?? key
    if (compact && next === 'search') setExpanded(true)
    if (!compact && key === 'search') setExpanded(false)
    pendingFocus.current = next
  }, [compact])

  useLayoutEffect(() => {
    const key = pendingFocus.current
    if (!key) return
    const el = control(key)
    if (!el) return
    pendingFocus.current = null
    el.focus()
    if (isInput(el)) el.select()
  })

  const onFocus = (e: React.FocusEvent) => {
    const t = e.target as HTMLElement
    focusKey.current = isInput(t) || t.closest('[data-testid="officeview-search"]') ? 'search' : t.closest('[data-ov-control]')?.getAttribute('data-ov-control') ?? null
  }
  const onBlur = (e: React.FocusEvent) => {
    const next = e.relatedTarget as Node | null
    // focus left the toolbar (an unmounting control blurs with no target and
    // is no longer connected; keep its key for the counterpart move)
    if (next ? !root.current?.contains(next) : (e.target as Node).isConnected) focusKey.current = null
  }
  const onFindKeyDown = (e: React.KeyboardEvent) => {
    if (!isInput(e.target)) return
    // The query is host-entered text, not protected document content.
    if ((e.metaKey || e.ctrlKey) && e.key.toLowerCase() === 'c') { e.stopPropagation(); return }
    if (e.key !== 'Escape') return
    e.stopPropagation()
    e.preventDefault()
    if (compact) { setExpanded(false); pendingFocus.current = 'find' }
    else p.onEscapeToDocument()
  }

  const fitIcon = <Icon icon={MoveHorizontal} name="fit-width" />
  const copyIcon = p.copyState === 'done' ? <Icon icon={Check} name="check" /> : p.copyState === 'failed' ? <Icon icon={Ban} name="ban" /> : <Icon icon={Copy} name="copy" />
  const present = slides ? p.present : undefined
  const at = { n: p.current, total: p.total }, zoom = said?.f.percent(p.zoom)
  const copyLabel = p.copyState === 'failed' ? t('paged.copyBlocked') : t('paged.copySelection')
  const more: MoreItem[] = [
    // Present (compact only: the split arrows do not fit at 375px)
    ...(present && compact ? presentationItems(present, t) : []),
    // Fit belongs to the zoom group: hidden with it (showZoomControls={false})
    ...(p.showZoom ? [{ key: 'fit', label: t('paged.fit'), icon: fitIcon, onSelect: p.onFit, checked: p.fitActive }] : []),
    ...(p.onCopy ? [{ key: 'copy', label: t('paged.copySelection'), icon: copyIcon, onSelect: p.onCopy, disabled: !p.copyEnabled }] : []),
    ...(p.onPrint ? [{ key: 'print', label: c('controls.print'), icon: <Icon icon={Printer} name="printer" />, onSelect: p.onPrint }] : []),
  ]

  const searching = compact && findOpen
  return (
    <div
      ref={root}
      role="toolbar"
      lang={tag}
      aria-label={t('paged.toolbar')}
      data-testid="officeview-toolbar"
      data-officeview-chrome=""
      data-officeview-ui="identity-bar"
      data-compact={compact ? '' : undefined}
      onFocus={onFocus}
      onBlur={onBlur}
      onKeyDown={(e) => {
        if (!p.showSearch || !(e.metaKey || e.ctrlKey) || e.key.toLowerCase() !== 'f') return
        e.preventDefault()
        setExpanded(true)
        p.onFindShortcut?.()
        pendingFocus.current = 'search'
        const input = control('search')
        if (input) { input.focus(); (input as HTMLInputElement).select() }
      }}
      style={{ height: PAGED_TOOLBAR_HEIGHT[compact ? 'compact' : 'regular'], marginLeft: p.overSpine ? -SPINE_WIDTH : undefined }}
      className={`${IDENTITY_BAR} ${compact ? 'ov:gap-2 ov:px-3' : 'ov:gap-3 ov:px-4'}`}
    >
      {/* Identity: the mark, the file name and what kind of file it is. A compact Find takes the row. */}
      {!searching && (
        <>
          <Mark />
          {p.title && <span data-testid="officeview-title" lang={tag && ''} title={p.title} className="ov:min-w-0 ov:shrink ov:truncate ov:font-medium">{p.title}</span>}
          <ExtensionTag name={p.title} kind={kind} />
          {!compact && <ViewOnly />}
        </>
      )}
      {!searching && <span className="ov:flex-1" />}
      {findOpen && <div className={searching ? 'ov:flex ov:min-w-0 ov:grow' : 'ov:flex ov:min-w-0 ov:shrink'} onKeyDown={onFindKeyDown}>{p.search}</div>}
      {!searching && p.look && <AppearanceMenu look={p.look} touch={compact} />}

      {/* The command dock, over the desk band under the pages. */}
      {/* Below the wide breakpoint a centred dock would run under the zoom pill (a deck's dock is the widest), so it sits at the left. */}
      <div data-officeview-ui="dock" data-testid="officeview-dock" className={`${DOCK} ${compact ? 'ov:left-1 ov:right-1 ov:bottom-1 ov:gap-0 ov:px-0 ov:justify-between' : `${!p.wide && p.showZoom ? 'ov:left-3' : 'ov:left-1/2 ov:-translate-x-1/2'} ${p.wide ? 'ov:bottom-2' : 'ov:bottom-1'} ov:gap-1 ov:px-2`}`}>
        {p.spine && !compact && (
          <>
            <button type="button" data-ov-control="spine" aria-label={slides ? t('paged.slides') : t('paged.pages')} title={slides ? t('paged.slideThumbs') : t('paged.pageThumbs')} aria-pressed={p.spine.pressed} onClick={p.spine.onToggle} className={btn}><Icon icon={PanelLeft} name="panel-left" /></button>
            {divider(compact)}
          </>
        )}
        <div className={navGroup(compact)}>
          <button type="button" data-ov-control="prev" aria-label={slides ? t('paged.prevSlide') : t('paged.prevPage')} disabled={p.current <= 1} onClick={p.onPrev} className={btn}><Icon icon={ChevronLeft} name="chevron-left" /></button>
          <span data-testid="officeview-page-position" aria-label={p.total <= 0 ? t('paged.loading') : slides ? t('paged.slideOf', at) : t('paged.pageOf', at)} title={compact && p.total > 0 ? `${p.current} / ${p.total}` : undefined} className={compact ? `${POSITION.replace('ov:px-1', 'ov:px-0')} ov:min-w-0 ov:overflow-hidden ov:text-ellipsis` : POSITION}>
            {/* no numeric position until the pages are known */}
            {p.total <= 0 ? '—' : slides && !compact ? t('paged.slideShort', at) : `${p.current} / ${p.total}`}
          </span>
          <button type="button" data-ov-control="next" aria-label={slides ? t('paged.nextSlide') : t('paged.nextPage')} disabled={p.current >= p.total} onClick={p.onNext} className={btn}><Icon icon={ChevronRight} name="chevron-right" /></button>
        </div>
        {p.showZoom && compact && (
          <div data-testid="officeview-zoom-controls" className="ov:flex ov:items-center ov:gap-0 ov:shrink-0">
            <button type="button" data-ov-control="zoom-out" aria-label={c('controls.zoomOut')} disabled={p.zoom <= 1} onClick={p.onZoomOut} className={btn}><Icon icon={Minus} name="minus" /></button>
            <button type="button" data-ov-control="zoom-reset" aria-label={c('controls.zoomReset')} onClick={p.onResetZoom} className={readout(true)}><Tick k={Math.round(p.zoom * 100)}>{zoom}</Tick></button>
            <button type="button" data-ov-control="zoom-in" aria-label={c('controls.zoomIn')} onClick={p.onZoomIn} className={btn}><Icon icon={Plus} name="plus" /></button>
          </div>
        )}
        {p.showSearch && compact && (
          <button type="button" data-ov-control="find" aria-label={t('paged.find')} aria-expanded={expanded} onClick={() => { const open = !expanded; setExpanded(open); pendingFocus.current = open ? 'search' : null }} className={btn}>
            <Icon icon={Search} name="search" />
          </button>
        )}
        {compact ? (
          more.length > 0 && <MoreMenu items={more} buttonClass={btn} />
        ) : (
          <>
            {(p.onCopy || p.onPrint) && divider(compact)}
            {p.onCopy && (
              <button
                type="button"
                data-ov-control="copy"
                data-testid="officeview-copy-selection"
                data-state={COPY_STATE[p.copyState]}
                aria-label={copyLabel}
                title={copyLabel}
                disabled={!p.copyEnabled}
                onClick={p.onCopy}
                className={copyButton(btn)}
              >
                {copyIcon}
                <Presence>{p.copyState === 'done' && <m.span key="copied" {...copied} className="ov:text-sm ov:text-on-dock">{t('paged.copied')}</m.span>}</Presence>
              </button>
            )}
            {p.onPrint && <button type="button" data-ov-control="print" aria-label={c('controls.print')} title={c('controls.print')} onClick={p.onPrint} className={btn}><Icon icon={Printer} name="printer" /></button>}
            {present && (
              <>
                {divider(compact)}
                <PresentMenu present={present} label={!!p.wide} />
              </>
            )}
          </>
        )}
      </div>

      {/* The zoom pill, at the right of the desk band (compact: zoom is in the dock). */}
      {p.showZoom && !compact && (
        <div data-testid="officeview-zoom-controls" data-officeview-ui="zoom-pill" className={`${PILL} ov:absolute ov:right-3 ov:bottom-3 ov:z-5 ov:gap-0.5 ov:px-1`}>
          <button type="button" data-ov-control="zoom-out" aria-label={c('controls.zoomOut')} disabled={p.zoom <= 1} onClick={p.onZoomOut} className={PILL_BUTTON}><Icon icon={Minus} name="minus" /></button>
          {p.onZoomTo && <ZoomSlider zoom={p.zoom} max={p.maxZoom ?? 4} onZoomTo={p.onZoomTo} />}
          <button type="button" data-ov-control="zoom-reset" aria-label={c('controls.zoomReset')} onClick={p.onResetZoom} className={readout(false)}><Tick k={Math.round(p.zoom * 100)}>{zoom}</Tick></button>
          <button type="button" data-ov-control="zoom-in" aria-label={c('controls.zoomIn')} onClick={p.onZoomIn} className={PILL_BUTTON}><Icon icon={Plus} name="plus" /></button>
          <button type="button" data-ov-control="fit" aria-label={t('paged.fit')} title={t('paged.fit')} aria-pressed={p.fitActive} onClick={p.onFit} className={PILL_BUTTON}>{fitIcon}</button>
        </div>
      )}
      {/* Polite live region: the copy outcome is announced. */}
      <span data-testid="officeview-copy-status" role="status" aria-live="polite" className="ov:sr-only">
        {p.copyState === 'done' ? t('paged.copied') : p.copyState === 'failed' ? t('paged.copyBlocked') : ''}
      </span>
    </div>
  )
}
