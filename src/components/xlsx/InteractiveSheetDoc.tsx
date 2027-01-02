import { collectCfCoverage } from './cfCoverage'
import { useCanvasColors } from '../canvasColors'
/**
 * Interactive sheet viewport (plan S5.2; spec §§5.5, 9, 10.1, 11, 12.4), mounted
 * by <OfficeDoc interactiveSheets> for XLSX documents and loaded on demand.
 *
 * Position is a ScrollWindow plus an absolute SheetZoom (0.25–4), never the
 * page viewer's fit-to-width pan transform. Three independent layers:
 *  - base: 512px device tiles painted by renderSheetViewport into the bitmap
 *    pool (SheetTileRenderer) and drawn into one pane surface;
 *  - overlay: grid selection and search highlights, repainted alone when only
 *    they change (the watermark is stamped into the pane bitmap after tiles);
 *  - DOM: GridSemantics (owned ARIA grid, headers, status) and SheetNavigator.
 *
 * Ownership (§10.1): a document replacement remounts the viewer and resets zoom;
 * view commits (the `views` seam S9.1 drives), font publication and watermark
 * changes keep zoom and scroll. A committed view bumps that sheet's viewGen and
 * the workbook globalViewGen, which re-keys base tiles, find and hit geometry.
 *
 * Worker-backed sheets (S5.4): a paged admission arrives as a shell document
 * plus a RemoteWorkbook source. Its cells come from bounded worker reads into a
 * row cache (unknown rows paint pending), its views commit in the worker (sort/
 * filter via viewerControls' remote port) and are adopted here, and find and
 * copy read through the same source; the object path is unchanged.
 */
import { tilePlanSource, WorkerViewportPlans } from './workerViewport'
import { projectReader } from '../../core/vba/access'
import { eligible } from '../../xlsx/vba/admission'
import { lazy, Suspense, useCallback, useContext, useEffect, useId, useLayoutEffect, useMemo, useRef, useState, type CSSProperties, type ReactElement, type ReactNode, type RefObject } from 'react'
import { Copy, Ellipsis, Printer, Minus, Plus, RotateCcw } from 'lucide-react'
import { Icon } from '../Icon'
import { buttonCls } from '../ui/kit'
import { ExtensionTag, IDENTITY_BAR, Mark, ViewOnly } from '../ui/chrome'
import { Menu, MenuItem, MenuLabel, MenuRadioGroup, MenuSeparator } from '../ui/menu'
import type { XlsxCell, XlsxCellStyle, XlsxDocument, XlsxDrawing, XlsxSheet } from '../../xlsx/types'
import { markPagedDependentsStale, recomputeDependents, restoreDependentFormulaValues, savedDependentCells, type SavedDependentCells } from '../../xlsx/formula/workbook'
import { workbookValuePolicy } from '../../xlsx/formula/value-policy'
import { formulaError } from '../../xlsx/formula/evaluator'
import type {
  CacheIdentity, FilterSpec, GridSelection, LogicalCellBox, ProfileId, RowOrder, RowVisibility, ScrollWindow, SheetView, SortSpec, SourceRowInterval, WorkbookOwner,
} from '../../xlsx/view/contracts'
import { SHEET_MIN_ZOOM } from '../../xlsx/view/contracts'
import type { NavigatorRequest, SourceCell, SourceRect } from '../../xlsx/view/coordinates'
import { columnToLetters, formatA1, MAX_COLS, parseA1Range, validateCoordinate, coverCellsToRects } from '../../xlsx/view/coordinates'
import { createDocumentOverflowCache } from '../../xlsx/view/documentOverflow'
import { withUnavailableFormulas } from '../../xlsx/view/unavailableFormulas'
import { bindOverflowCache, OverflowResourceError, type OverflowCache } from '../../xlsx/view/overflowCache'
import { MainMemoryLedger, VIEWER_SHAPER_CACHE, axisBytes, estimatePayloadBytes, projectionBytes, viewerShaperBytes, type MainPool } from '../../xlsx/view/mainLedger'
import { loadShaper, type ShaperLease, type ShapingOptions, type TextShaper } from '../../core/shaping'
import { buildSheetGeometry, cellTextOverflow, MergeQueryCache, sheetBaseHidden, type SheetGeometry } from '../../xlsx/view/viewport'
import type { ProjectedSheetMetrics } from '../../xlsx/view/projection'
import { createIdentityOrder } from '../../xlsx/view/order'
import { CompactRowVisibility, createIntervalSet, createRowVisibility, visibilityFromHidden } from '../../xlsx/view/visibility'
import {
  createScrollWindow, navigateTo as scrollNavigateTo, refreshScrollWindow, scrollIntoView, scrollPhysicalTo, setScrollOffset, setScrollZoom, visibleLogicalViewport, type ViewportSize,
} from '../../xlsx/view/scrollWindow'
import { SHEET_ZOOM_STEPS, dprBucket, keyboardSheetZoom, nearestZoomStep, pinchSheetZoom, wheelSheetZoom, zoomSheetAt } from '../../xlsx/view/sheetZoom'
import { SheetNavigationSession, emptyGridSelection, navigateSelection, recordCounts, boundedSelectionText } from '../../xlsx/view/selection'
import { FIND_PAGE_HITS, FIND_SCAN_LIMIT, FindController, hitGeometry, navigateToHit, type FindHit, type FindInput, type FindOptions, type FindPublication } from '../../xlsx/view/find'
import type { StreamFindHit } from './streamText'
import { createStreamA11yText, type StreamA11yMode, type StreamA11yText } from './streamA11y'
import { LayoutCache, type CellLayoutHost, type LayoutAdmission } from '../../xlsx/view/textLayout'
import { SharedMeasureContext } from './measureContext'
import { createFrameHostSource } from '../../xlsx/view/frameHosts'
import { cellDisplayText } from '../../xlsx/render'
import type { SheetBridge } from '../controller/sheetBridge'
import type { ViewerError } from '../controller/types'
import { clipSheetArea, sheetCellsOf, viewerErrorOf } from '../controller/remoteText'
import { hubOf } from '../controller/sheetHub'
import { SemanticPresentationCache, cfTextKeyFor, liveScopeFor, withCfDescription } from './formatPresentation'
import { mainFormatBudget } from './mainFormatBudget'
import type { CfFacts } from '../../xlsx/cf/describe'
import type { EffectiveFormatScope, FormatBudget } from '../../xlsx/view/formatWorkspace'
import { createObjectWorkbookSource } from '../../worker/viewerObjectSource'
import { detectProfile } from '../../xlsx/storage/importSession'
import { documentClockTainted } from '../../xlsx/formula/loadClock'

function localDaySerial(now = new Date()): number {
  return Math.floor(Date.UTC(now.getFullYear(), now.getMonth(), now.getDate()) / 86_400_000)
}
import { BITMAP_BUDGETS, MAIN_THREAD_BUDGETS, type TileCacheStats } from '../../xlsx/view/tileCache'
import { gridGeometryToViewport, gridSelectionOverlay, paintGridSelectionOverlay, type HighlightRect } from '../../core/overlay'
import { normalizeWatermark, type WatermarkOptions } from '../../core/watermark'
import type { FallbackFontsOptions } from '../../core/fonts/fallback'
import type { FontDiagnostic } from '../../core/fonts/types'
import { SheetImageCache, imageBudgetFor, installPivotCharts, mainChartParent, preparePrintUnits, prepareSheetAssets, type PrintUnitsOptions, type SheetAssetsLease } from './sheetAssets'
import type { ChartModel } from '../../charts/model'
import { chartLinksPivot } from '../../xlsx/pivotChartLink'
import { overlayChartCell, rememberDependentChart, restoreDependentCharts } from '../../xlsx/pivots/session/dependentCharts'
import { mergeOwedRects } from '../../xlsx/pivots/session/dependentRects'
import type { Paintable, PaintableArray } from '../../render/paint'
import { GridSemantics, STATUS_BAR_HEIGHT, type GridTransition } from './GridSemantics'
import { GRID_HEADER_SIZE, columnHeaderHeight, rowGutterWidth } from './GridHeaders'
import { useControlMedia, useLive } from './controlMedia'
import { useDevicePixelRatio } from './devicePixelRatio'
import { domClassBytes, domClassCounts } from './domCost'
import { FilterDropdown } from './FilterDropdown'
import { SortDialog } from './SortDialog'
import { createViewerControlResources, viewerControls, type ViewerControlResources, type ViewerControls } from './viewerControlsClient'
import { streamControls, streamFilterPlaceholder } from './streamControls'
import type { ControlSnapshot } from './controlsClient'
import { cfText as cfWords, errorNotice, failureNotice, impossibleSizeNotice, keptSizeNotice, loaderNotice, mayWrap, memoryNotice, messageNotice, noticeText, paintWords, plain, selectionNotice, sizedNotice, type AxisLine, type PlainKey, type SheetLine, type SheetNotice } from './sheetWords'
import { copySelection, copySessionBudget } from '../../xlsx/view/copy'
import { controls as controlWords } from '../../i18n/en/controls'
import { core } from '../../i18n/en/core'
import { sheet as sheetText } from '../../i18n/en/sheet'
import { TextContext, useText } from '../../i18n/react'
import { EN, say } from '../../i18n/say'
import type { T, TextSource } from '../../i18n/types'
import { SAVED_VALUES_DIAGNOSTIC, SAVED_VALUES_STATUS } from '../../xlsx/view/values'
import type { WorkbookSource } from '../../worker/viewerSession'
import { coarseSelectionRecords, overlayRecords, paintFindOverlay, selectionContains } from './selectionOverlay'
import { SheetNavigator } from './SheetNavigator'
import { SheetTabs } from './SheetTabs'
import type { HiddenCellInspection } from './ViewerStatus'
import { paintNoticeText } from '../../xlsx/view/viewportWords'
import { SheetTileRenderer, TILE_BYTES, admitDeviceScale, createCanvasTile, paneSurfaceBytes, type CanvasTile, type SheetFrame } from './sheetTiles'
import { createStreamTileSource, type StreamTileSource } from './streamTiles'
import { rasterMime } from '../../stream/raster'
import { FIND_MAX_HITS, type TilePalette } from '../../stream/sheet-wire'
import { SearchBar, ZOOM_PILL, ZoomControls } from '../viewerControls'
import { MotionRoot, Tick } from '../motion/presets'
import { accentVars, themeRootProps, useAppearance, type Accent, type ThemeMode } from '../theme'
import { AppearanceMenu } from '../ui/appearance'
import { useTooltips } from '../ui/tooltip'
import { warnIfStylesMissing } from '../styleWarning'
import { sheetSourceOf, type ViewerSheetSource } from './viewerSource'
import { streamSheetGeometry } from '../../xlsx/view/streamGeometry'
import { documentWithDrawings, drawingNotices, sheetWithDrawings } from '../../worker/viewerRemoteDrawings'
import { documentWithSparklines, sheetWithSparklines, sheetWithoutResolvedSparklines, sparklineNotices } from '../../worker/viewerRemoteSparklines'
import { regionStylesSettled, sheetWithRegionStyles, sheetWithoutRegionStyles } from '../../worker/viewerRemoteRegionStyles'
import { pagedSheetGeometry } from './pagedGeometry'
import type { LedgerHold } from '../../xlsx/view/mainLedger'
import { DisplayHolds } from './displayHolds'
import { SheetChartDescriptions, chartNotices, sheetCharts } from './sheetCharts'
import type { XlsxFrozenPane } from '../../xlsx/frozenPane'
import { initialOrigin, paneLogicalBoxes, paneRegions, visibleSpans } from '../../xlsx/view/frozenPanes'
import { SheetSizes, NO_SESSION_SIZES, RESIZE_LIMITS, SIZED_DRAWING_BYTES, axisUpperBytes, cellFont, clampSize, type SessionSizes } from '../../xlsx/view/axisSizes'
import { copyText } from '../../core/clipboard'
import { columnWidthPx } from '../../xlsx/columnWidth'
import { AutoFitRefusedError, autoFitSize, createFitMeasure, resizeRegion, type ResizeRequest } from './sheetResize'
import { ensureConditionalFormatting, cfNeedsViewport, CF_PAINT_BATCH_CELLS } from '../../xlsx/cfLoader'
import { tileLogicalBox, tileRangeFor, TILE_PREFETCH_RING } from '../../xlsx/view/tileCache'
import { sparklineInvalidationBox } from '../../xlsx/view/sparklineInvalidation'
import type { ValueOverlay } from '../../xlsx/view/contracts'
import { cfRulesVersion } from '../../xlsx/view/pagedSource'
import { ensureTableStyleEngine, invalidateRegionStyles, regionStylesFor } from '../../xlsx/tableStyleLoader'
import { sheetHasRegionStyles } from '../../xlsx/pivots/stub'
import { pivotRuntimeFor } from '../../xlsx/pivotLoader'
// Type-only: the pivot controls (client, layer, menus) are a lazy chunk loaded on a sheet with pivots (Task 28).
import type * as PivotUi from './pivot/PivotButtonLayer'
import type { PivotDeltaKind } from '../../xlsx/pivots/session/delta'

interface ActiveSlicerDrawing { drawing: XlsxDrawing; model: PivotUi.SlicerModel }
interface ActiveTimelineDrawing { drawing: XlsxDrawing; model: PivotUi.TimelineModel }
function slicerDrawingsOf(drawings: readonly XlsxDrawing[] | undefined): ActiveSlicerDrawing[] {
  const out: ActiveSlicerDrawing[] = []
  for (const drawing of drawings ?? []) {
    if (drawing.group) continue
    if (drawing.content?.kind === 'slicer') out.push({ drawing, model: drawing.content.slicer })
  }
  return out
}
function timelineDrawingsOf(drawings: readonly XlsxDrawing[] | undefined): ActiveTimelineDrawing[] {
  const out: ActiveTimelineDrawing[] = []
  for (const drawing of drawings ?? []) {
    if (drawing.group) continue
    if (drawing.content?.kind === 'timeline') out.push({ drawing, model: drawing.content.timeline })
  }
  return out
}
function slicerDrawingBox(drawing: XlsxDrawing): PivotUi.SlicerBox | undefined {
  if (drawing.group || drawing.transformValid === false || drawing.rotationDeg) return undefined
  const box = { x: drawing.xEmu / 9525, y: drawing.yEmu / 9525, width: drawing.widthEmu / 9525, height: drawing.heightEmu / 9525 }
  return Object.values(box).every(Number.isFinite) && box.width > 0 && box.height > 0 ? box : undefined
}

/** A committed sheet view (the S9.1 sort/filter commit seam). `revision` must
 * increase with every commit; it becomes the sheet's viewGen. */
export interface SheetViewInput {
  revision: number
  order?: RowOrder
  /** DISPLAY-space mask (authored hidden ∪ filter); absent = authored hidden. */
  visibility?: RowVisibility
  filter?: FilterSpec | null
  sort?: SortSpec | null
}
export interface SheetFrameStats {
  basePaints: number
  tileHits: number
  prefetched: number
  refused: number
  overlayPaints: number
  /** Logical boxes the latest base frame requested (one per missing visible tile). */
  lastRequests: readonly { x: number; y: number; width: number; height: number }[]
  tiles: TileCacheStats
  /** Accounted bitmap bytes now and at peak (pane + overlay + tiles + in-flight). */
  bitmapBytes: number
  peakBitmapBytes: number
  budgetBytes: number
  /** Detail records presented by the latest frame / painted by the latest prefetch batch. */
  frameRecords: number
  frameGridlines: number
  prefetchRecords: number
  maxTileRecords: number
  /** Visible tiles of the latest frame still showing pending (loading) records. */
  pendingTiles: number
  activeSheetId: string
  zoom: number
  identity: CacheIdentity
}
export interface InteractiveSheetDocProps {
  doc: XlsxDocument
  /** Show the macro line for a workbook that carries macros (default true). */
  macroNotice?: boolean
  pythonNotice?: boolean
  allowMacroExecution?: boolean
  /** Internal, source coordinates only. */
  macroLayer?: import('./MacroSheet').MacroLayer
  macroCursor?: (sheet: number, row?: number, col?: number, part?: GridSelection['ranges'][number]) => void
  /** @internal Authoritative source port; the viewer owns its release. */
  source?: WorkbookSource
  background?: string
  className?: string
  style?: CSSProperties
  /** The file name shown in the identity bar. */
  title?: string
  /** False hides the identity bar (default true). */
  showToolbar?: boolean
  showZoomControls?: boolean
  showSearch?: boolean
  allowCopy?: boolean
  allowPrint?: boolean
  watermark?: WatermarkOptions
  fallbackFonts?: FallbackFontsOptions
  /**
   * Shape cell and drawing text with HarfBuzz in the fonts given (see OfficeDoc's `shaping`). One shaper serves the
   * whole workbook; its fonts and caches are charged to the viewer's main-thread memory budget, and a shaper that does
   * not fit is not used (a notice says so). Streamed workbooks are painted by their server and ignore it. Keep the object's identity stable: a new one loads a new shaper.
   */
  shaping?: ShapingOptions
  /** Draw equations in drawings as math (default true); false keeps Office's saved picture. See OfficeDoc's `officeMath`. */
  officeMath?: boolean
  pageGapPx?: number
  theme?: ThemeMode
  accent?: Accent
  customAccent?: string
  /** The identity bar's Appearance button (default true); a part set with `theme` or `accent` is fixed and not offered. */
  showAppearance?: boolean
  /** @internal Committed sort/filter views per sheet id (S9.1 seam). */
  views?: Readonly<Record<string, SheetViewInput>>
  /** @internal Instrumentation for tests and the browser harness. */
  onFrame?: (stats: SheetFrameStats) => void
  /** @internal S10.2 harness: read-only access to the document's main-thread ledger. */
  onMainLedger?: (ledger: MainMemoryLedger) => void
  /** @internal Resource profile (desktop D / mobile M); default: the admitted source's, else the detected device profile. */
  profile?: ProfileId
  /** @internal Asset lease factory (tests inject delayed leases). */
  assetLoader?: typeof prepareSheetAssets
  /** @internal Static print unit factory (tests inject delayed units). */
  printLoader?: (doc: XlsxDocument, options: PrintUnitsOptions) => Promise<PaintableArray & { refusedImages?: number[] }>
  /** @internal The pivot interaction kinds the menus offer (default: the session's oracle-verified set). */
  pivotVerifiedKinds?: ReadonlySet<PivotDeltaKind>
  /** @internal Stage 4a (RemoteSheetView): a tiles-mode stream's own chrome. `textUnavailable` is the parent §15
   * notice, shown once in its own status region; `print` starts the server's print (`RemoteOfficeDoc.print`) from
   * Ctrl/Cmd+P, and `toolbar` holds its controls. Read only when the source is a stream. Stage 4b: `copyFailure` words
   * a refused stream copy (S3 item 10's strings, which need the manifest's copy caps); `a11y` is the manifest's
   * `caps.a11y` mode, which a 4b stream's grid text follows (P10; absent: off). `copyAllowed` reads the stream's copy
   * permission from its manifest at call time, for the viewer controller (a resume may change it before a re-render). */
  remoteChrome?: { textUnavailable: string; /** The session says the upload carries macros: the macro line is shown. */ macros?: boolean; /** The session's line about the workbook's Python cells: its words, or `true` for the saved-results line. */ python?: string | true; print: () => void; toolbar: ReactNode; /** Gives the words of a refused copy, as they read when they are shown. */ copyFailure?: (error: unknown) => () => string; a11y?: StreamA11yMode; copyAllowed?: () => boolean }
  /** @internal Called after each committed selection change (the stream selection parity tests). */
  onSelection?: (sheetId: string, selection: GridSelection) => void
  /** @internal The viewer controller's link (controller/sheet.ts): a fresh bridge after each commit, null once unmounted. */
  controllerRef?: RefObject<SheetBridge | null>
}

// Document identity alone owns zoom reset (§10.1): a stable id per document object.
const documentIds = new WeakMap<object, string>()
let nextDocumentId = 0
/** Same requested freeze (counts only; extents follow the pane size). */
function sameFreeze(window: ScrollWindow['frozen'], authored: XlsxFrozenPane | undefined): boolean {
  return (window?.rows ?? 0) === (authored?.rows ?? 0) && (window?.cols ?? 0) === (authored?.cols ?? 0)
}
/**
 * The active sheet's semantic presentations (AC-LIFE-02). Ownership:
 * - Committed and replaced caches are released explicitly: each commit
 *   disposes the superseded cache and any cache a render made without
 *   committing while this viewer stayed mounted; unmount disposes the committed
 *   cache and those still tracked.
 * - Caches from renders that never reach an owner's cleanup are released by
 *   the GC finalization backstop only: an initial render that suspends and
 *   never commits (React runs no cleanup for it), or a cache a commit already
 *   disposed and dropped that a still-pending render then refills.
 * - The committed cache is published to callbacks in the commit phase only: a
 *   speculative render never changes what the visible view's callbacks read.
 *   During its own render a view reads the cache it rendered with.
 * dispose() settles each presentation's lifetime charge; a later finalizer for
 * a settled target is a no-op in the ledger, so a charge ends exactly once.
 * No closure here captures a cache directly: a stale callback (or a retained
 * closure context) reaches at most the committed one through the owner.
 */
export function useSemanticPresentations(sheet: XlsxSheet | undefined, valueGen: number, budget: FormatBudget, scope?: EffectiveFormatScope | undefined): (cell: XlsxCell, base?: XlsxCell['style']) => { text: string; state?: 'error'; description?: CfFacts } {
  const cache = useMemo(() => sheet ? new SemanticPresentationCache(sheet, budget) : null, [sheet, valueGen, budget])
  // The scope is read through a ref: a new preparation must not reset the cache.
  // Correctness across generations comes from the cache key (cfGen + effective
  // format + descriptor key), not from the scope identity.
  const scopeRef = useRef(scope)
  scopeRef.current = scope
  const owner = useRef<{ committed: SemanticPresentationCache | null; rendered: Set<SemanticPresentationCache> } | null>(null)
  const own = owner.current ??= { committed: null, rendered: new Set() }
  if (cache) own.rendered.add(cache)
  const slot = { cache, pending: true }
  useLayoutEffect(() => {
    // StrictMode re-runs this effect for the same commit: publish once.
    if (!slot.pending) return
    const next = slot.cache
    slot.pending = false
    slot.cache = null
    // The superseded cache and every rendered-but-uncommitted one end here.
    if (own.committed) own.rendered.add(own.committed)
    own.committed = next
    for (const rendered of own.rendered) if (rendered !== next) rendered.dispose()
    own.rendered.clear()
  })
  // Disposal is not terminal: a StrictMode remount refills the committed cache.
  useEffect(() => () => {
    own.committed?.dispose()
    for (const rendered of own.rendered) rendered.dispose()
    own.rendered.clear()
  }, [])
  return (cell, base) => {
    const cache = (slot.pending ? slot.cache : own.committed)!
    const current = scopeRef.current
    if (!current) return cache.get(cell)
    const resolved = base ?? cell.style
    const style = current.effectiveStyle(cell.row, cell.col, resolved)
    const described = current.describe?.(cell.row, cell.col)
    return cache.get(cell, { gen: current.gen, style, descriptorKey: described?.key, description: described?.facts })
  }
}
function documentIdOf(doc: object): string {
  let id = documentIds.get(doc)
  if (!id) documentIds.set(doc, id = `xlsx-${++nextDocumentId}`)
  return id
}
export function sheetIdOf(sheet: XlsxSheet, index: number): string { return sheet.sheetId ?? String(index + 1) }

/** The failed-load notice with its recovery path: a storage failure ended the
 * import and removed its pages, so only reopening after freeing space helps. */
/**
 * The source's query notice in the status line (ruling S5-C7): one its producer typed a warning (a query timeout,
 * which says to retry or narrow the range) leads the line; any other stays a plain announcement. A notice the grid
 * already announces is not repeated.
 */
export function statusQueryNotice(source: { queryNotice?: string; queryNoticeLevel?: 'warning' } | null | undefined, announced?: string): { warnings: SheetNotice[]; announcement: SheetNotice | null } {
  const query = source?.queryNotice ? messageNotice(source.queryNotice) : null
  const notice = query?.id === announced ? null : query
  return source?.queryNoticeLevel === 'warning' ? { warnings: notice ? [notice] : [], announcement: null } : { warnings: [], announcement: notice }
}
/** A cell whose text holds words of the interface: in the language now, and in any other. */
const inWords = (t: T<typeof sheetText>, words: SheetLine) => ({ text: words(t), words })
const loadingCell = (t: T<typeof sheetText>) => inWords(t, (words) => words('sheet.loadingCells'))
function loadFailureText(t: T<typeof sheetText>, detail: string, code?: string): string {
  return t(code === 'quota' || code === 'storage-error' ? 'sheet.loadFailedStorage' : 'sheet.loadFailed', { detail })
}
/** The tooltip (and cell description) of a formula a pivot change left stale (Ruling S3-AM, spec §7.5). */
const STALE = { unsupported: 'sheet.pivotCellSaved', outdated: 'sheet.pivotCellOld' } as const
const MAX_FONT_NOTICE_FAMILIES = 3
/** How often a controller read prepares a page's CF text scope before it fails. */
const CONTROLLER_CF_ATTEMPTS = 3
/** Print rules scoped to one viewer instance: its screen and floating chrome
 * never print; its print container does. */
function sheetPrintCss(id: string): string {
  const own = `[data-officeview-sheet-instance="${id}"]`
  // In print the viewer is a plain white block: a flex container would ignore
  // the per-sheet page breaks, and the screen background must not print.
  return `${own} [data-officeview-sheet-print]{display:none}@media print{${own} [data-officeview-sheet-screen],${own} [data-officeview-chrome]{display:none!important}${own}{display:block!important}${own} [data-officeview-root]{display:block!important;background:#fff!important}${own} [data-officeview-sheet-print]{display:block!important}}`
}
/** One document-wide print owner: the viewer running its own print leaves every
 * other spreadsheet viewer out of the printout. The latest starter takes over
 * (the previous owner's exclusion goes with it), so a print whose afterprint
 * never arrived cannot combine with a later one to hide every viewer. Released
 * on the owner's afterprint, permission withdrawal or unmount. */
let printOwner: { id: string; style: HTMLStyleElement } | null = null
function claimPrint(id: string): void {
  printOwner?.style.remove()
  const style = globalThis.document.createElement('style')
  style.setAttribute('data-officeview-sheet-print-owner', '')
  style.textContent = `@media print{[data-officeview-sheet-instance]:not([data-officeview-sheet-instance="${id}"]){display:none!important}}`
  globalThis.document.head.appendChild(style)
  printOwner = { id, style }
}
function yieldPrint(id: string): void {
  if (printOwner?.id !== id) return
  printOwner.style.remove()
  printOwner = null
}
/** Print units render at this device scale when the print bitmap budget admits it. */
const PRINT_SCALE = 2
/** Per-axis canvas ceiling (§11.5 raster admission). */
const PRINT_MAX_AXIS = 16384
function fontNotice(t: T<typeof sheetText>, diagnostics: readonly FontDiagnostic[]): string[] {
  const families = [...new Set(diagnostics.map(d => d.family).filter((family): family is string => Boolean(family)))]
  if (!families.length) return []
  const names = families.slice(0, MAX_FONT_NOTICE_FAMILIES).map(family => boundedSelectionText(family)), n = families.length - names.length
  return [n > 0 ? t('sheet.fontsMore', { names, n }) : t('sheet.fonts', { names })]
}

/** Ledger owners of viewer shapers, counted across every viewer on the page. */
let shaperOwners = 0
const SHAPER_OWNER = 'shaper-'
/**
 * The font bytes a shaper for `shaping` would copy, known before anything is loaded: the files it names, and the
 * workbook's embedded fonts unless they are turned off or their family is taken by a named font or an alias.
 */
export function shaperFontBytes(shaping: ShapingOptions, embedded: readonly { family: string; bytes: { byteLength: number } }[] = []): number {
  const key = (family: string) => family.trim().toLocaleLowerCase('en-US')
  const taken = new Set([...(shaping.fonts ?? []).map(font => key(font.family)), ...Object.keys(shaping.aliases ?? {}).map(key)])
  const given = (shaping.fonts ?? []).reduce((sum, font) => sum + (font.data?.byteLength ?? 0), 0)
  if (shaping.embedded === false) return given
  return embedded.reduce((sum, font) => taken.has(key(font.family)) ? sum : sum + font.bytes.byteLength, given)
}

function MacrosFailed(): ReactElement {
  const t = useText(sheetText), tag = useContext(TextContext)?.tag
  return <p role="alert" lang={tag}>{t('sheet.macrosFailed')}</p>
}
const MacroSheet = lazy(() => import('./MacroSheet').catch(() => ({ default: MacrosFailed })))

// Overlay commits refresh every cell and invalidate data-dependent caches.
// Keep only committed navigation, scoped to the original, opted-in workbook.
interface MacroNavigation {
  active?: string
  pane?: typeof FALLBACK_PANE
  sheets: Map<string, { selection: GridSelection; zoom: number; gutter: number; offset: ScrollWindow['logicalOrigin'] }>
}

/** The sheet viewer, once its text is ready; its code and its language load side by side. */
export default function InteractiveSheetDoc({ placeholder, ...props }: InteractiveSheetDocProps & { placeholder?: ReactNode }): ReactElement {
  return useContext(TextContext) ? <SheetDoc {...props} /> : <>{placeholder}</>
}

function SheetDoc(props: InteractiveSheetDocProps): ReactElement {
  const coreText = useText(core)
  const docId = props.source?.store(props.source.sheets[0].sheetId).stamp.docId ?? documentIdOf(props.doc)
  // Stage 4a (S4 §6.11, R6): a stream has no cell data, so no copy and no find; its screen never prints (print is
  // the server's static units, through `remoteChrome.print`), so the local print path stays off. Stage 4b (a stream
  // with text ops): find and copy are the server's, and the host's `showSearch`/`allowCopy` stand.
  const stream = sheetSourceOf(props.source).stream
  const read = props.allowMacroExecution === true && !props.source && props.allowCopy !== false &&
    eligible(props.doc) && projectReader(props.doc)
  const navigation = useMemo<MacroNavigation>(() => ({ sheets: new Map() }), [props.doc, read])
  if (read) return <Suspense fallback={<p role="status">{coreText('core.sheetLoading')}</p>}>
    <MacroSheet key={docId} doc={props.doc} read={read} title={props.title}>
      {(view, cursor, layer) => <SheetViewer key={documentIdOf(view)} {...props} macroNotice={false} doc={view}
        docId={documentIdOf(view)} navigation={navigation} macroCursor={cursor} macroLayer={layer} allowPrint={view === props.doc && props.allowPrint !== false} />}
    </MacroSheet>
  </Suspense>
  return <SheetViewer key={`${documentIdOf(props.doc)}:${props.source ? documentIdOf(props.source) : ''}`} docId={docId} {...props}
    {...(stream ? stream.textOps ? { allowPrint: false } : { allowCopy: false, allowPrint: false, showSearch: false } : {})} />
}

/**
 * Source releases queued by viewers that unmounted, keyed by source. A viewer releases its source one microtask after its
 * cleanup; a viewer that takes the same source before then (StrictMode's simulated unmount, or a remount on a switch away
 * and back) cancels that release, wherever it was queued.
 */
const pendingSourceReleases = new WeakMap<object, { cancelled: boolean }>()
/** Effect body: holds `source` while mounted; the returned cleanup queues its release. */
function holdSource(source: { release(): Promise<void> | void }): () => void {
  const queued = pendingSourceReleases.get(source)
  if (queued) { queued.cancelled = true; pendingSourceReleases.delete(source) }
  return () => {
    const pending = { cancelled: false }
    pendingSourceReleases.set(source, pending)
    queueMicrotask(() => {
      if (pending.cancelled) return
      pendingSourceReleases.delete(source)
      void source.release()
    })
  }
}

interface SheetEntry {
  sheet: XlsxSheet
  /** Generation of the worker-resolved sparkline map read by the tile painter. */
  sparklineGen: number
  /** Generation of the worker-resolved table-style layer. */
  regionStyleGen: string
  revision: number
  /** Generation of the merged ranges the geometry holds (worker merges; a resident pivot overlay's merges). */
  structureGen: number
  /** The source store's value generation the geometry holds (a committed pivot overlay, spec §7.9). */
  valueGen: number
  /** Worker-backed sheets: the drawing generation the entry's sheet holds (a pivot chart swap changes only this). */
  drawingGen: number
  /** View-only session size generation the geometry holds (spec §5.6). */
  resizeGen: number
  /** The view input this entry shows (rebuilt with it when only sizes change). */
  input: SheetViewInput
  view: SheetView
  geometry: SheetGeometry
  metrics: ProjectedSheetMetrics
  body: SourceRowInterval | null
  layoutCache: LayoutCache
  merges: MergeQueryCache
  /** Authored frozen panes (resident sheet or worker layout). */
  frozen?: XlsxFrozenPane
}
/** Fallback pane when the host has not laid the viewer out (jsdom, hidden tab). */
const FALLBACK_PANE = { width: 640, height: 400 }
/** Prefetch slice: leaves most of a 16.7 ms frame to input and presentation. */
const PREFETCH_SLICE_MS = 6
/** Stage 4b (P12a): a stream's find query is sent this long after the last keystroke. */
const STREAM_FIND_SETTLE_MS = 250
/** GridSemantics renders no gridcells at or over this many cells (its coarse rule): no a11y text is asked then. */
const STREAM_A11Y_COARSE_CELLS = { D: 20_000, M: 10_000 } as const
/** P12a / S3 item 10: a `rate-limited` refusal of a stream op, in the words the stream uses elsewhere. */
const streamFailure = (error: unknown): SheetNotice | undefined => (error as { code?: unknown } | null)?.code === 'rate-limited' ? plain('sheet.streamBusy') : undefined
/** Stage 4a (S4 §6.5): a stream's wheel zoom settles to the nearest step once no wheel event came for this long. */
const STREAM_ZOOM_SETTLE_MS = 150
/** A server tile's image (PNG or lossless WebP) as a tile surface (a 512² canvas; the bitmap is closed once drawn). */
async function decodeStreamTile(png: Uint8Array): Promise<CanvasTile> {
  const bitmap = await createImageBitmap(new Blob([png as BlobPart], { type: rasterMime(png) }))
  try {
    const tile = createCanvasTile()
    tile.canvas.getContext('2d')?.drawImage(bitmap, 0, 0)
    return tile
  } finally { bitmap.close() }
}
/** The server palette a stream's tiles are painted in (R12): the theme mode, `system` resolved by the media query. */
function tilePaletteFor(mode: ThemeMode | undefined): TilePalette {
  if (mode === 'dark' || mode === 'light') return mode
  return typeof window !== 'undefined' && window.matchMedia?.('(prefers-color-scheme: dark)').matches ? 'dark' : 'light'
}
// Ledger owners must stay unique across remounts with the same remote workbook.
let copySerial = 0

function SheetViewer(props: InteractiveSheetDocProps & { docId: string; navigation?: MacroNavigation }): ReactElement {
  // The host's props where given, else the reader's stored choice.
  const look = useAppearance(props.theme, props.accent, props.customAccent)
  const coreText = useText(core), controlText = useText(controlWords), t = useText(sheetText), textSource = useContext(TextContext), interfaceLocale = textSource?.tag
  const latestCoreText = useRef(coreText); latestCoreText.current = coreText
  const latestSource = useRef(textSource); latestSource.current = textSource
  const { doc, docId, views, watermark, fallbackFonts, shaping, officeMath = true, allowCopy = true, allowPrint = true, showSearch = true, showZoomControls = true } = props
  const sheetIds = useMemo(() => doc.sheets.map(sheetIdOf), [doc])
  const sheetTabs = useMemo(() => doc.sheets.map((sheet, index) => ({ id: sheetIds[index], name: sheet.name })), [doc, sheetIds])
  const [activeSheetId, setActiveSheetId] = useState(props.navigation?.active ?? sheetIds[0] ?? '')
  const [, setTick] = useState(0)
  const rerender = useCallback(() => setTick(tick => tick + 1), [])
  const session = useRef(new SheetNavigationSession(docId)).current
  const windows = useRef(new Map<string, ScrollWindow>()).current
  const entries = useRef(new Map<string, SheetEntry>()).current
  const slicerModels = useRef(new Map<string, PivotUi.SlicerModel>()).current
  const slicerSheetIds = useRef(new Map<string, string>()).current
  const slicerDrawingCache = useRef(new Map<string, { generation: number; base: readonly XlsxDrawing[]; drawings: XlsxDrawing[] }>()).current
  // Option A (PR #60 review 4486449664): the sheet-scoped controller transfers
  // its admitted hold here on commit; disposing the controller releases
  // nothing. The single retained-charges instance (the shared pivots-chunk
  // class, created lazily once `pivotUi` is loaded) ends a cache's charge when
  // the model is replaced, the cache evicts it, or the viewer unmounts.
  const slicerRetainedRef = useRef<PivotUi.SlicerRetainedCharges | null>(null)
  // Ledger owners for transferred holds must stay unique across controller
  // instances: the retained charge survives controller disposal, so a
  // per-controller serial restarting at zero reuses the previous owner's key
  // and `mainLedger.set()` overwrites its charge (PR #61 review). These
  // viewer-scoped serials only reset on unmount, which also clears retained.
  const slicerHoldSerial = useRef(0)
  const timelineHoldSerial = useRef(0)
  useEffect(() => () => {
    slicerRetainedRef.current?.clear()
    slicerRetainedRef.current = null
  }, [])
  // A removed sheet no longer needs its retained copies or drawing overrides:
  // evicting here keeps the slicer-model pool bounded across document edits.
  useEffect(() => {
    const live = new Set(sheetIds)
    for (const [name, sheetId] of [...slicerSheetIds]) {
      if (!live.has(sheetId)) {
        slicerSheetIds.delete(name)
        slicerModels.delete(name)
      }
    }
    for (const sheetId of [...slicerDrawingCache.keys()]) if (!live.has(sheetId)) slicerDrawingCache.delete(sheetId)
    for (const [name, sheetId] of [...timelineSheetIds]) {
      if (!live.has(sheetId)) {
        timelineSheetIds.delete(name)
        timelineModels.delete(name)
      }
    }
    for (const sheetId of [...timelineDrawingCache.keys()]) if (!live.has(sheetId)) timelineDrawingCache.delete(sheetId)
    if (slicerModels.size) {
      const retained = slicerRetainedRef.current
      if (retained && pivotUi) {
        const liveGroups = new Set<string>()
        for (const [name, model] of slicerModels) {
          const sheetId = slicerSheetIds.get(name)
          if (sheetId === undefined) continue
          liveGroups.add(pivotUi.slicerRetainedGroupKey(model.cacheName ?? model.name, sheetId))
        }
        for (const groupKey of [...retained.keys()]) if (!liveGroups.has(groupKey)) retained.evict(groupKey)
      }
    } else {
      slicerRetainedRef.current?.clear()
    }
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [sheetIds])
  const timelineModels = useRef(new Map<string, PivotUi.TimelineModel>()).current
  const timelineSheetIds = useRef(new Map<string, string>()).current
  const localDrawingGens = useRef(new Map<string, number>()).current
  const timelineDrawingCache = useRef(new Map<string, { generation: number; base: readonly XlsxDrawing[]; drawings: XlsxDrawing[] }>()).current
  const source = useMemo(() => props.source ?? createObjectWorkbookSource(doc, docId), [doc, docId, props.source])
  useEffect(() => holdSource(source), [source])
  // Worker-backed source: row loads, merges and adopted worker views re-render.
  // S4 §6.1 (R16): `remote` is the paged source (kind 'paged') and every paged-only member is reached through it;
  // `stream` is a tiles-mode stream (kind 'stream', no cell data); `shared` is either, typed to the members both have.
  const { paged: remote, stream } = sheetSourceOf(source)
  const shared: ViewerSheetSource | null = remote ?? stream
  // Stage 4b: a stream whose session serves find, copy, fit and resize (`sheet-view@1`); it selects as local mode does.
  const streamText = stream?.textOps ? stream : null
  // Stage 4b (P10): the grid's text on a stream, by the manifest's a11y mode (one fetcher per mode; a mode change on
  // resume replaces it, dropping its cache, and `off` shows positions only).
  const streamA11yMode: StreamA11yMode = streamText ? props.remoteChrome?.a11y ?? 'off' : 'off'
  const [streamA11y, setStreamA11y] = useState<StreamA11yText | null>(null)
  useEffect(() => {
    if (!streamText || streamA11yMode === 'off') { setStreamA11y(null); return }
    const text = createStreamA11yText({ mode: streamA11yMode, a11y: (sheetId, viewGen, rows, cols) => streamText.a11y(sheetId, viewGen, rows, cols) })
    const off = text.onChange(() => setTick(tick => tick + 1))
    setStreamA11y(text)
    return () => { off(); text.dispose() }
  }, [streamText, streamA11yMode])
  const streamCells = streamA11yMode !== 'off' ? streamA11y : null
  useEffect(() => {
    if (!remote) return
    return remote.subscribeSparklineEvictions(sheetId => {
      const retained = entries.get(sheetId)
      if (retained) retained.sheet = sheetWithoutResolvedSparklines(retained.sheet)
    })
  }, [remote, entries])
  const hasResidentSparklines = useMemo(() => doc.sheets.some(sheet => Boolean(sheet.resolvedSparklines?.size)), [doc])
  const hasActiveWorkerSparklines = Boolean(remote && remote.layout(activeSheetId).hasSparklines)
  const hasResolvedSparklines = hasResidentSparklines || hasActiveWorkerSparklines
  // README / spec §12.4: admission selects D (desktop) or M (phones and tablets,
  // iPadOS included); presentation (bitmap pool, DPR admission, tiles, images)
  // follows the same device profile, not a fixed D. A worker-backed source
  // carries the profile it was admitted with; a resident one is detected here.
  const profile = props.profile ?? remote?.profile ?? detectProfile()
  // S10.2 §12.4: one main-thread ledger per document. A worker-backed workbook
  // owns it (row cache, view buffers, replies); a resident one gets its own.
  const mainLedger = useMemo(() => remote?.mainLedger ?? new MainMemoryLedger(), [remote, source])
  // One budget profile across every main-thread ledger consumer: if a worker-backed
  // remote workbook already established a profile (D 64 MiB / M 32 MiB), sibling or
  // child viewers sharing its mainLedger must respect the remote's budget cap for
  // controls, overflow, and copy admission, while retaining their own props for tile
  // rendering, DPR, and presentation.
  const budgetProfile = remote?.profile ?? profile
  const semanticFormatBudget = useMemo(() => mainFormatBudget(mainLedger, MAIN_THREAD_BUDGETS[budgetProfile]), [mainLedger, budgetProfile])
  const mergeFormatBudget = useMemo(() => mainFormatBudget(mainLedger, MAIN_THREAD_BUDGETS[budgetProfile], 'merges'), [mainLedger, budgetProfile])
  const overflowContext = useMemo(() => ({ cache: undefined as OverflowCache | undefined }), [mainLedger, budgetProfile])
  const overflowFor = (): OverflowCache => {
    if (!overflowContext.cache || overflowContext.cache.closed) overflowContext.cache = remote ? remote.overflowFor(budgetProfile) : createDocumentOverflowCache(mainLedger, budgetProfile)
    return overflowContext.cache
  }
  useEffect(() => {
    if (remote) {
      const lease = remote.retainOverflow(budgetProfile)
      overflowContext.cache = lease.cache
      return () => { lease.release(); overflowContext.cache = undefined }
    }
    return () => { overflowContext.cache?.close(); overflowContext.cache = undefined }
  }, [overflowContext, remote, budgetProfile])
  // View buffers already charged in this ledger (a rebuilt entry may reuse them).
  const viewCharged = useMemo(() => new WeakSet<object>(), [mainLedger])
  // §§10.1, 12.4: each sheet entry holds the charged buffers it shows (view
  // order/mask, row projection) until a committed display no longer shows it;
  // a worker view also stays held by the workbook, sibling viewers and copies.
  const holds = useMemo(() => new DisplayHolds<SheetEntry>(held => [held.view.order, held.view.visibility, held.geometry, held.geometry.sizedDrawings].flatMap(target => target ? mainLedger.hold(target) ?? [] : [])), [mainLedger])
  // Display serials: an entry replaced while rendering display N is released
  // once N (or a later display) commits; one replaced outside a render (an
  // event or publication) once the next display commits.
  const serials = useRef({ render: 0, rendering: false }).current
  const displaySerial = ++serials.render
  serials.rendering = true
  useLayoutEffect(() => { serials.rendering = false })
  useEffect(() => { holds.committed(displaySerial) })
  useEffect(() => { holds.restore(); return () => holds.dispose() }, [holds])
  // §12.4 retained views: every external `views` input in the committed props is
  // charged and held while any sheet's prop still references it, whether or not
  // it is displayed (a newer local view may win). Reconciled after each commit
  // against the committed props, never from a speculative render; a new holder
  // is taken before an old one is released, so a fresh wrapper of the same
  // buffers never drops them.
  const inputOwners = useMemo(() => new Map<SheetViewInput, LedgerHold[]>(), [mainLedger])
  useEffect(() => {
    const provided = new Set(remote ? [] : Object.values(views ?? {}))
    for (const input of provided) if (!inputOwners.has(input)) {
      chargeViewBuffers(input.order ?? null, input.visibility ?? null)
      inputOwners.set(input, [input.order, input.visibility].flatMap(target => target ? mainLedger.hold(target) ?? [] : []))
    }
    for (const [input, held] of inputOwners) if (!provided.has(input)) { for (const hold of held) hold.release(); inputOwners.delete(input) }
  })
  useEffect(() => () => { for (const held of inputOwners.values()) for (const hold of held) hold.release(); inputOwners.clear() }, [inputOwners])
  // The viewer's own pools end with the viewer; lifetime charges (geometry,
  // views, replies, the resident document) end when nothing reaches them.
  // Submitted clipboard jobs retain their own charge until they settle.
  useEffect(() => () => {
    // A shaper's charge ends with its shaper: viewers of one worker-backed workbook share this ledger, and a
    // sibling's shaper outlives this viewer.
    for (const pool of ['dom', 'canvasText', 'layout'] as const) mainLedger.releaseAll(pool, owner => owner.startsWith(SHAPER_OWNER))
    // Adopted merge pages may still have callers after unmount. Only the
    // legacy aggregate ends here; each adopted page ends with its aliases.
    mainLedger.release('merges', 'caches')
  }, [mainLedger])
  // A resident document's parsed model lives on the main thread while reachable.
  useMemo(() => {
    if (remote) return
    mainLedger.chargeWhileReachable('document', [doc], estimatePayloadBytes(doc))
    // Ruling S3-F: the pivot runtime's retained records copy (Ruling S3-E) is charged from mount, not first lease.
    if (doc.sheets.some(sheet => sheet.pivotTables?.length)) pivotRuntimeFor(doc)?.chargeRetained(mainLedger)
  }, [mainLedger, remote, doc])
  const onMainLedger = props.onMainLedger
  useEffect(() => { onMainLedger?.(mainLedger) }, [mainLedger, onMainLedger])
  const [loadTick, setLoadTick] = useState(0)
  // Unsubscribe in the removing commit, before passive source release emits close.
  useLayoutEffect(() => shared?.subscribe(() => setLoadTick(tick => tick + 1)), [shared])
  useEffect(() => {
    if (!remote) return
    return remote.subscribeRegionStyleEvictions(sheetId => {
      const retained = entries.get(sheetId)
      if (retained) retained.sheet = sheetWithoutRegionStyles(retained.sheet)
    })
  }, [remote, entries])
  // Tiles painted under an older worker layout/merge generation are stale (§10.1).
  const structureGens = useRef(new Map<string, number>()).current
  const presentedLease = useRef<{ sheetId: string; lease: SheetAssetsLease } | null>(null)
  // The drawing generation each sheet's cached tiles were painted under: a worker sheet's drawings can change while
  // it is not shown (its pivot chart replaced by a commit on another sheet), and its tiles are then stale.
  const paintedDrawingGens = useRef(new Map<string, number>()).current
  // View-only session sizes per sheet (spec §5.6): they outlive scroll, zoom,
  // sort/filter commits and sheet switches, and end with the viewer.
  const sheetSizes = useRef(new Map<string, SheetSizes>()).current
  const sizesOf = (sheetId: string): SheetSizes => {
    let sizes = sheetSizes.get(sheetId)
    if (!sizes) sheetSizes.set(sheetId, sizes = new SheetSizes())
    return sizes
  }

  // ---- fonts/images: one lease per (fallback fonts, active sheet) ----
  // A font publication bumps fontGen (re-keys tiles, keeps zoom). Leases swap
  // atomically: the current one stays alive, and keeps painting, until its
  // admitted replacement has committed; only then is it disposed (§10.1).
  const fontKey = fallbackFonts ? JSON.stringify(fallbackFonts) : ''
  // What the leased assets were prepared with: tiles painted under another key are stale.
  // ---- shaping: one shaper per (document, options), charged in full while it is held ----
  // The shaper is published with a serial; the asset key carries it, so the lease that lands next was prepared with
  // this shaper and bumps fontGen. Records, tiles and fits switch to it with that lease, never before: text is always
  // painted by what measured it. A shaper over the budget is released at once and reported. A shaper that is replaced
  // (new options, new document) is withdrawn from the asset key at once but kept, still charged, until no committed
  // lease uses it: records it measured are painted by it to the end.
  const shaperSerial = useRef(0)
  const [shaperState, setShaperState] = useState<{ serial: number; shaper?: TextShaper; notice?: PlainKey } | null>(null)
  const retiredShapers = useRef<Array<{ lease: ShaperLease; release: () => void }>>([])
  useEffect(() => {
    // A streamed workbook's tiles are painted by its server: nothing here would use a shaper.
    if (!shaping || stream) { setShaperState(null); return }
    let cancelled = false, held: ShaperLease | undefined
    // Unique on the page: viewers of one worker-backed workbook share a ledger, and a charge replaces its owner's.
    const owner = `${SHAPER_OWNER}${++shaperOwners}`
    shaperSerial.current++
    // Fonts that cannot fit are refused before the engine copies them.
    if (mainLedger.bytes + viewerShaperBytes(shaperFontBytes(shaping, doc.embeddedFonts), 0) > MAIN_THREAD_BUDGETS[budgetProfile]) { setShaperState({ serial: shaperSerial.current, notice: 'sheet.shapingMemory' }); return }
    void loadShaper(shaping, doc.embeddedFonts, VIEWER_SHAPER_CACHE).then(lease => {
      if (cancelled) { lease.dispose(); return }
      const serial = shaperSerial.current
      if (!lease.shaper) { setShaperState({ serial, notice: 'sheet.shapingFailed' }); return }
      const bytes = viewerShaperBytes(lease.fontBytes, lease.faces)
      if (mainLedger.bytes + bytes > MAIN_THREAD_BUDGETS[budgetProfile]) {
        lease.dispose()
        setShaperState({ serial, notice: 'sheet.shapingMemory' })
        return
      }
      mainLedger.set('canvasText', owner, bytes)
      held = lease
      setShaperState({ serial, shaper: lease.shaper })
    })
    return () => {
      cancelled = true
      if (!held) return
      retiredShapers.current.push({ lease: held, release: () => mainLedger.release('canvasText', owner) })
      setShaperState(null)
    }
  }, [doc, shaping, stream, mainLedger, budgetProfile])
  const assetKey = `${fontKey}|${officeMath ? 'math' : ''}|${shaperState?.shaper ? shaperState.serial : ''}`
  const [assets, setAssets] = useState<{ lease: SheetAssetsLease; fontGen: number; fontKey: string; shaper?: TextShaper; sheetId: string; sparklineGen: number; cfLiveKey?: string; cfViewportKey?: string; cfBoxes?: readonly LogicalCellBox[] } | null>(null)
  // Retired shapers go once the committed lease is no longer theirs, and all of them with the viewer.
  // A print being prepared, and the print pages held after it, use the shaper they were started with.
  const leasedShaper = assets?.shaper
  const leasedShaperRef = useRef(leasedShaper)
  leasedShaperRef.current = leasedShaper
  const printShapers = useRef<TextShaper[]>([])
  const sweepRetiredShapers = () => {
    retiredShapers.current = retiredShapers.current.filter(retired => {
      if (retired.lease.shaper === leasedShaperRef.current || printShapers.current.includes(retired.lease.shaper!)) return true
      retired.release(); retired.lease.dispose()
      return false
    })
  }
  // eslint-disable-next-line react-hooks/exhaustive-deps
  useEffect(sweepRetiredShapers, [leasedShaper, shaperState])
  useEffect(() => () => { for (const retired of retiredShapers.current.splice(0)) { retired.release(); retired.lease.dispose() } }, [])
  const [residentDrawingGen, setResidentDrawingGen] = useState(0)
  const fontGenRef = useRef<{ key: string; gen: number }>({ key: assetKey, gen: 0 })
  // Ruling M2: Advance clockGen and invalidate cfLiveKey across local midnight
  const [clockGen, setClockGen] = useState(() => localDaySerial())
  useEffect(() => {
    const now = new Date()
    const nextMidnight = new Date(now.getFullYear(), now.getMonth(), now.getDate() + 1, 0, 0, 0, 50)
    const delay = Math.max(1000, nextMidnight.getTime() - now.getTime())
    const timer = setTimeout(() => {
      setClockGen(localDaySerial())
    }, delay)
    return () => clearTimeout(timer)
  }, [clockGen])
  const loadAssets = props.assetLoader ?? prepareSheetAssets
  // Transferred chart models are charged to this viewer's live main-thread budget (spec 6.4), like its drawings.
  const chartParent = useMemo(() => mainChartParent(mainLedger, MAIN_THREAD_BUDGETS[budgetProfile]), [mainLedger, budgetProfile])
  // One image budget shared by every lease of this viewer (overlapping swaps included).
  const imageCache = useRef<SheetImageCache | null>(null)
  const imageCacheFor = () => {
    if (!imageCache.current || imageCache.current.limitBytes !== imageBudgetFor(profile)) imageCache.current = new SheetImageCache(imageBudgetFor(profile))
    return imageCache.current
  }
  // A sheet switch stops presenting the old sheet at once (no stale raster under the
  // new sheet's headers), so its lease is released before the new sheet decodes.
  useEffect(() => { setAssets(current => current && current.sheetId !== activeSheetId ? null : current) }, [activeSheetId])
  // A worker-backed sheet's drawing content arrives after its structure (S13.2);
  // its pictures are leased like resident ones once it does.
  const activeDrawings = remote && activeSheetId ? remote.drawings(activeSheetId) : null
  const activeSparklines = remote && activeSheetId && remote.layout(activeSheetId).hasSparklines ? remote.sparklines(activeSheetId) : null
  const committedLease = useRef<SheetAssetsLease | null>(null)
  useEffect(() => {
    const previous = committedLease.current
    committedLease.current = assets?.lease ?? null
    if (previous && previous !== committedLease.current) previous.dispose()
  }, [assets])
  useEffect(() => () => { committedLease.current?.dispose(); committedLease.current = null }, [])
  // The published font generation; a sheet switch (lease pending) never resets it.
  const fontGen = fontGenRef.current.gen
  // The shaper the committed lease was prepared with: what records are laid out, painted and fitted with.
  const activeShaper = assets?.shaper

  // ---- pivots (Task 28): committed overlays per resident sheet; the saved definitions the host's document gets back ----
  const pivotOverlays = useRef(new Map<string, ValueOverlay>()).current
  const pivotFormulaContexts = useRef(new Map<string, { sheet: string; def: import('../../xlsx/pivots/model').PivotTableDefinition; cache: import('../../xlsx/pivots/model').PivotCacheDefinition; layout: import('../../xlsx/pivots/engine/place').PivotLayout; layoutCells: Map<string, import('../../xlsx/pivots/engine/place').PivotLayout['cells'][number]>; date1904: boolean; rects: readonly { r0: number; r1: number; c0: number; c1: number }[]; /** A pivot reset to its saved view while others are live (S3-AF): its saved layout answers GETPIVOTDATA; its cells are the sheet's own. */ saved?: true }>()).current
  /** Document-wide dependent generation: a restore of every pivot drops all in-flight dependent work. */
  const pivotLifecycle = useRef(0)
  /** Per-pivot dependent generation (S3-AF): a pivot's newer commit or reset drops only that pivot's in-flight work. */
  const pivotFormulaGens = useRef(new Map<string, number>()).current
  /** Changed rectangles whose recompute a newer commit of the same pivot dropped: the newer one recomputes them too. */
  const pendingDependentRects = useRef(new Map<string, { r0: number; r1: number; c0: number; c1: number }[]>()).current
  /** Which pivots' commits refilled each dependent chart: a reset puts back only the charts no other live pivot feeds. */
  const dependentChartOwners = useRef(new Map<XlsxDrawing, Set<string>>()).current
  /** The resident stale marks each pivot's commits caused, reader key (`sheet!col:row`) → its sheet index:
   * `unsupported` readers keep their saved value (S3-T, S3-Z); `outdated` ones were over the work budget and keep
   * whatever they showed (S3-AE, M-4). Each marked cell shows a subtle indicator with a tooltip (Ruling S3-AM). */
  const dependentStaleMarks = useRef(new Map<string, { unsupported: Map<string, number>; outdated: Map<string, number> }>()).current
  const [pagedDependentNoticeSheets, setPagedDependentNoticeSheets] = useState<ReadonlySet<number>>(() => new Set())
  const [residentDependentNotices, setResidentDependentNotices] = useState<{ unsupported: ReadonlySet<number>; outdated: ReadonlySet<number>; /** By sheet index: the marked cells (`row * MAX_COLS + col`) and why. */ cells: ReadonlyMap<number, ReadonlyMap<number, 'unsupported' | 'outdated'>> }>(() => ({ unsupported: new Set(), outdated: new Set(), cells: new Map() }))
  const publishDependentNotices = () => {
    const unsupported = new Set<number>(), outdated = new Set<number>(), cells = new Map<number, Map<number, 'unsupported' | 'outdated'>>()
    const mark = (key: string, index: number, kind: 'unsupported' | 'outdated') => {
      const at = /!(\d+):(\d+)$/.exec(key)
      if (!at) return
      let sheetCells = cells.get(index)
      if (!sheetCells) cells.set(index, sheetCells = new Map())
      const id = Number(at[2]) * MAX_COLS + Number(at[1])
      // An unsupported reader keeps its saved value whatever later commits do: that reason wins.
      if (kind === 'unsupported' || !sheetCells.has(id)) sheetCells.set(id, kind)
    }
    for (const marks of dependentStaleMarks.values()) {
      for (const [key, index] of marks.unsupported) { unsupported.add(index); mark(key, index, 'unsupported') }
      for (const [key, index] of marks.outdated) { outdated.add(index); mark(key, index, 'outdated') }
    }
    setResidentDependentNotices({ unsupported, outdated, cells })
  }
  const hasPivots = useMemo(() => doc.sheets.some(sheet => sheet.pivotTables?.length || sheet.pivotRegions?.length || sheet.drawings?.some(drawing => drawing.content?.kind === 'slicer' || drawing.content?.kind === 'timeline')) || Boolean(remote && sheetIds.some(id => remote.layout(id).hasPivotDisplay)), [doc, remote, sheetIds])
  const savedPivotDefs = useMemo(() => doc.sheets.map(sheet => sheet.pivotTables), [doc])
  const savedPivotRegions = useMemo(() => doc.sheets.map(sheet => sheet.pivotRegions), [doc])
  // The saved models of pivot charts a commit replaced (Task 30), by pivot name, in installPivotCharts' order.
  const savedPivotCharts = useRef(new Map<string, { sheet: string; name: string; charts: ChartModel[] }>()).current
  // Non-pivot chart models rebuilt from dependent formulas are restored with the
  // saved workbook on pivot-client teardown, just like pivot-linked charts.
  const savedDependentCharts = useRef(new Map<XlsxDrawing, ChartModel>()).current
  /** Back to the file's pivots: the saved definitions on the host's document and no overlay. A live definition never
   * outlives the sessions that made it (unmount, or a new client). */
  /** Columns a pivot autofit sized, per sheet, in characters (Task 29): their widths are the "current" a later
   * autofit compares with, and they go back to the workbook's when the pivots do. */
  const pivotAutofitChars = useRef(new Map<string, Map<number, number>>()).current
  /** Resizes the changed pivot's columns; returns why it did not, when memory refused it (announced by the caller). */
  const autofitPivot = (sheetId: string, sheet: XlsxSheet, before: Parameters<typeof PivotUi.pivotAutofitColumns>[0]['before'], after: Parameters<typeof PivotUi.pivotAutofitColumns>[0]['after'], shownChars?: (col: number) => number | undefined): SheetNotice | undefined => {
    // No laid-out sheet to resize (it is not shown): the change keeps the widths.
    if (!pivotUi || !entries.get(sheetId)) return undefined
    const mdw = sheet.columnMetrics?.maxDigitWidthPx ?? 7, sizes = sizesOf(sheetId)
    let fitted = pivotAutofitChars.get(sheetId)
    if (!fitted) pivotAutofitChars.set(sheetId, fitted = new Map())
    const authored = shownChars ?? ((col: number) => sheet.cols.find(spec => col >= spec.min && col <= spec.max)?.widthChars)
    // The measurement, as a fit gesture's (codex review T29-4): a per-fit context whose texts and shaping are admitted
    // to the main ledger as they grow, released when the fit ends; the context goes with it.
    let heldHeap = 0, heldNative = 0
    const fit = createFitMeasure({ sheet, ...(activeShaper ? { shaper: activeShaper } : {}), admit: ({ heap, native }) => {
      if (mainLedger.bytes - heldHeap - heldNative + heap + native > MAIN_THREAD_BUDGETS[budgetProfile]) return false
      mainLedger.set('layout', 'pivot-autofit-measure', heldHeap = heap)
      mainLedger.set('canvasText', 'pivot-autofit-measure', heldNative = native)
      return true
    } })
    let widths: Map<number, number>
    try {
      widths = pivotUi.pivotAutofitColumns({ sheet, before, after, mdwPx: mdw,
        measure: fit.measure,
        font: style => cellFont(style).font,
        current: col => fitted!.get(col) ?? authored(col),
        userSet: col => sizes.userSet('col', col) })
    } catch (error) {
      if (!(error instanceof AutoFitRefusedError)) throw error
      return plain('sheet.pivotFitMemory')
    } finally { mainLedger.release('layout', 'pivot-autofit-measure'); mainLedger.release('canvasText', 'pivot-autofit-measure') }
    if (!widths.size) return undefined
    // Like a resize (codex review T29-5): the geometry for the new sizes is reserved and admitted before it is built,
    // and published only if it fits; the sizes are never user-set.
    const { sizes: prospective, kept } = sizes.previewMany('col', [...widths].map(([col, chars]) => [col, columnWidthPx(chars, mdw)] as const))
    if (!kept.size) return undefined
    // A hidden column keeps its fitted size for when it is shown; while hidden it projects to 0, which is not a refusal.
    const hiddenBefore = entries.get(sheetId)!.metrics.cols
    let unrepresentable = false
    const candidate = admitCandidate(sheetId, prospective, null, shown => {
      const ok = [...kept].every(([col, px]) => { const size = shown.cols.size(col); return size === px || (size === 0 && hiddenBefore.size(col) === 0) })
      unrepresentable = !ok
      return ok
    })
    if (!candidate) return plain(unrepresentable ? 'sheet.pivotFitCannot' : 'sheet.pivotFitMemory')
    for (const col of kept.keys()) if (sizes.set('col', col, kept.get(col)!, 'autofit')) fitted.set(col, widths.get(col)!)
    publishEntry(candidate, sizes.gen)
    return undefined
  }
  /** A resident autofit's refusal, said with the change's own announcement (it is made during the commit). */
  const autofitNotice = useRef<SheetNotice | undefined>(undefined)
  /** Paged commits waiting for their sheet's refreshed pivot display before the autofit (Task 29). */
  // One per pivot, so a second pivot's commit before the refresh does not drop the first's fit (codex review T29-6).
  const pendingPagedFits = useRef<PivotUi.PendingPivotFits<ReturnType<typeof pivotStyleAt>> | null>(null)
  /** The paged fit cells the main thread keeps (a port's shown layouts, waiting fits), admitted to the main ledger. */
  const pivotFitMemory: PivotUi.PivotFitMemory = {
    set: (owner, bytes) => {
      mainLedger.release('layout', owner)
      if (mainLedger.bytes + bytes > MAIN_THREAD_BUDGETS[budgetProfile]) return false
      mainLedger.set('layout', owner, bytes)
      return true
    },
    release: owner => mainLedger.release('layout', owner),
  }
  useEffect(() => {
    const pending = pendingPagedFits.current
    if (!remote || !pivotUi || !pending?.size) return
    for (const sheetId of pending.sheets()) {
      const shownEntry = entries.get(sheetId)
      if (!shownEntry) continue
      if (!shownEntry.sheet.regionStyles) {
        // The sheet's refreshed styles cannot arrive any more (every read of them failed for good): its waiting fits
        // are dropped with their charges, as a fit past the payload cap is (final review minor 12), not kept until close.
        const layout = remote.layout(sheetId)
        const contents = [...(layout.hasRegionStyles ? [remote.regionStyles(sheetId)] : []), ...(layout.hasPivotDisplay ? [remote.pivotDisplay(sheetId)] : [])]
        if (contents.every(content => content.state === 'failed')) pending.discard(sheetId)
        continue
      }
      const ready = pending.take(sheetId, shownEntry.regionStyleGen)
      if (!ready.length) continue
      const mdw = shownEntry.sheet.columnMetrics?.maxDigitWidthPx ?? 7
      try {
        for (const { fit: { before, after }, styleAt } of ready) {
          const metrics = entries.get(sheetId)!.metrics
          const refused = autofitPivot(sheetId, shownEntry.sheet, { def: before.def, read: pivotCellsReader(before.cells), ...(styleAt ? { styleAt } : {}) },
            { def: after.def, read: pivotCellsReader(after.cells), ...(shownEntry.sheet.regionStyles ? { styleAt: pivotStyleAt(shownEntry.sheet.regionStyles)! } : {}) },
            col => metrics.cols.size(col) / mdw)
          if (refused) announce(refused)
        }
      } finally { for (const fit of ready) fit.release() }   // charged through the fit (codex re-review T29-R2-3)
      dropTiles(sheetId, null)
      rerender()
    }
  })
  const restorePivots = () => {
    pivotLifecycle.current++
    pendingPagedFits.current?.clear()
    // The autofit widths go back to the workbook's, admitted like a reset (codex re-review T29-R2-1): a shown sheet's
    // geometry for the restored sizes is reserved and admitted before it is built; refused, the widths stay (as
    // session sizes "Reset sizes" can restore). Unmounting rebuilds nothing: the sizes go with the viewer.
    if (!unmounting.current) for (const [sheetId, fitted] of pivotAutofitChars) {
      const sizes = sheetSizes.get(sheetId)
      const cols = sizes ? [...fitted.keys()].filter(col => !sizes.userSet('col', col) && sizes.get('col', col) !== undefined) : []
      if (!sizes || !cols.length) continue
      if (entries.get(sheetId)) {
        const candidate = admitCandidate(sheetId, sizes.previewWithout('col', cols), null, () => true)
        if (!candidate) { announce(plain('sheet.pivotWidthsKept')); continue }
        for (const col of cols) sizes.restore('col', col, undefined)
        publishEntry(candidate, sizes.gen)
        dropTiles(sheetId, null)
      } else for (const col of cols) sizes.restore('col', col, undefined)
    }
    pivotAutofitChars.clear()
    restoreAllDependents()
    doc.sheets.forEach((sheet, index) => {
      if (sheet.pivotTables === savedPivotDefs[index]) return
      sheet.pivotTables = savedPivotDefs[index]
      sheet.pivotRegions = savedPivotRegions[index]
      invalidateRegionStyles(sheet)
    })
    for (const sheetId of pivotOverlays.keys()) { try { source.store(sheetId).setValueOverlay?.(undefined) } catch { /* released with the viewer */ } }
    pivotOverlays.clear()
    for (const { sheet, name, charts } of savedPivotCharts.values()) for (const index of installPivotCharts(doc, name, charts, sheet)) { const id = sheetIds[index]; if (id !== undefined) dropTiles(id, null) }
    savedPivotCharts.clear()
  }
  /** The document-wide restore (S3-AF): every saved formula value and dependent chart back, every stale mark gone,
   * every in-flight dependent recompute dropped. Only when every pivot is back to its saved view, or on teardown. */
  const restoreAllDependents = () => {
    pivotLifecycle.current++
    pivotFormulaContexts.clear(); pivotFormulaGens.clear(); pendingDependentRects.clear(); dependentChartOwners.clear(); dependentStaleMarks.clear()
    // The restore may put back or remove rows a dependent spill changed: those sheets take their row inventory again.
    for (const index of restoreDependentFormulaValues(doc)) { const id = sheetIds[index]; if (id !== undefined) valuesChanged(id, true) }
    dropDependentChartTiles(restoreDependentCharts(savedDependentCharts))
    if (!unmounting.current) setResidentDependentNotices({ unsupported: new Set(), outdated: new Set(), cells: new Map() })
  }
  /** A reader sheet's formula values changed in place (recomputed, or put back): its value generation moves, so every
   * value-keyed consumer of it re-reads (its filter value lists, find, copy, geometry), and its tiles go. */
  const valuesChanged = (sheetId: string, rows?: boolean) => {
    try { source.store(sheetId).noteValuesChanged?.(rows ? { rows: true } : undefined) } catch { /* released with the viewer */ }
    dropTiles(sheetId, null)
  }
  const dropDependentChartTiles = (restored: readonly XlsxDrawing[]) => {
    if (!restored.length) return
    for (const [index, sheet] of doc.sheets.entries()) if (restored.some(node => sheet.drawings?.includes(node))) {
      const id = sheetIds[index]
      if (id !== undefined) dropTiles(id, null)
    }
    if (!unmounting.current) setResidentDrawingGen(generation => generation + 1)
  }
  /** One pivot back to its saved view while others stay live (S3-AF): its stale marks go, and the dependent charts only
   * it fed get their saved models back; charts another live pivot also feeds are refilled by the reset's recompute. */
  const releaseDependentsOf = (key: string) => {
    if (dependentStaleMarks.delete(key)) publishDependentNotices()
    const restored: XlsxDrawing[] = []
    for (const [node, owners] of [...dependentChartOwners]) {
      owners.delete(key)
      if (owners.size) continue
      dependentChartOwners.delete(node)
      const saved = savedDependentCharts.get(node)
      savedDependentCharts.delete(node)
      if (saved && node.content?.kind === 'xlsxChart') { node.content.chart = saved; restored.push(node) }
    }
    dropDependentChartTiles(restored)
  }

  // ---- per-sheet committed views and geometry (one geometry per viewGen) ----
  const localViews = useRef(new Map<string, SheetViewInput>()).current
  const viewInput = (sheetId: string): SheetViewInput => {
    if (shared) {
      // The worker owns a paged sheet's view; its revision is the worker viewGen (a stream's: the server's viewGen).
      const view = shared.view(sheetId)
      // P15: after a refetch a 4c stream's filter names its columns only; the view holds a placeholder rule per column.
      const filter = view.filter ?? (stream?.sortOps ? streamFilterPlaceholder(stream, sheetId) : null)
      return { revision: view.revision, order: view.order, ...(view.visibility ? { visibility: view.visibility } : {}), filter, sort: view.sort }
    }
    const local = localViews.get(sheetId), external = views?.[sheetId]
    return local && (!external || local.revision >= external.revision) ? local : external ?? { revision: 0 }
  }
  const chargeViewBuffers = (order: SheetView['order'] | null, visibility: SheetView['visibility'] | null) => {
    const targets: object[] = []
    let bytes = 0
    const orderBytes = (order as { diagnostics?: { typedArrayBytes?: number } } | null)?.diagnostics?.typedArrayBytes ?? 0
    if (order && orderBytes > 0 && !viewCharged.has(order) && !mainLedger.hasLifetime(order)) { targets.push(order, ...order.bands.flatMap(band => [band.sourceAtOffset, band.sourceAtOffset.buffer, band.displayOffsetOfSource, band.displayOffsetOfSource.buffer])); bytes += orderBytes; viewCharged.add(order) }
    if (visibility instanceof CompactRowVisibility && !viewCharged.has(visibility) && !mainLedger.hasLifetime(visibility)) { targets.push(visibility, visibility.words, visibility.words.buffer, visibility.summaries, visibility.summaries.buffer); bytes += visibility.words.byteLength + visibility.summaries.byteLength; viewCharged.add(visibility) }
    if (targets.length) mainLedger.chargeWhileHeld('viewBuffers', targets, bytes)
  }
  /** Bytes of order/visibility buffers this view would newly charge. */
  const viewBufferBytes = (order: SheetView['order'] | null, visibility: SheetView['visibility'] | null): number => {
    let bytes = 0
    const orderBytes = (order as { diagnostics?: { typedArrayBytes?: number } } | null)?.diagnostics?.typedArrayBytes ?? 0
    if (order && orderBytes > 0 && !viewCharged.has(order) && !mainLedger.hasLifetime(order)) bytes += orderBytes
    if (visibility instanceof CompactRowVisibility && !viewCharged.has(visibility) && !mainLedger.hasLifetime(visibility)) bytes += visibility.words.byteLength + visibility.summaries.byteLength
    return bytes
  }
  /** A sheet entry built off to the side: nothing is charged, held or published. */
  interface Candidate {
    sheetId: string; sheet: XlsxSheet; sparklineGen: number; regionStyleGen: string; input: SheetViewInput; structureGen: number; valueGen: number; drawingGen: number; previous: SheetEntry | undefined
    order: SheetView['order']; baseHidden: SheetView['baseHidden']; visibility: SheetView['visibility']
    built: SheetGeometry & { readonly chargeBytes?: number }
    /** Exactly what publishing charges (the entry charge functions). */
    bytes: number
  }
  const sameInput = (a: SheetViewInput, b: SheetViewInput) => a === b || (a.revision === b.revision && a.order === b.order && a.visibility === b.visibility && a.filter === b.filter && a.sort === b.sort)
  /** The current entry, or a candidate for a new one. `sizes` forces a
   * candidate with those session sizes (a resize or reset being admitted). */
  const prepareEntry = (sheetId: string, override?: SessionSizes): { entry: SheetEntry } | { candidate: Candidate } => {
    const index = sheetIds.indexOf(sheetId)
    let sheet = remote ? sheetWithDrawings(doc.sheets[index], remote.drawings(sheetId)) : doc.sheets[index]
    const layout = remote?.layout(sheetId)
    const regionStyleContents = remote && layout ? [
      ...(layout.hasRegionStyles ? [remote.regionStyles(sheetId)] : []),
      ...(layout.hasPivotDisplay ? [remote.pivotDisplay(sheetId)] : []),
    ] : []
    const regionStyleGen = JSON.stringify(regionStyleContents.map(content => content.gen))
    for (const content of regionStyleContents) sheet = sheetWithRegionStyles(sheet, content)
    const sparklineContent = remote && remote.layout(sheetId).hasSparklines ? remote.sparklines(sheetId) : null
    const sparklineGen = sparklineContent?.gen ?? 0
    if (sparklineContent) sheet = sheetWithSparklines(sheet, sparklineContent)
    const timelineGeneration = localDrawingGens.get(sheetId) ?? 0
    const cachedTimelineDrawings = timelineDrawingCache.get(sheetId)
    if (cachedTimelineDrawings && cachedTimelineDrawings.generation === timelineGeneration && cachedTimelineDrawings.base === sheet.drawings) {
      if (cachedTimelineDrawings.drawings !== sheet.drawings) sheet = { ...sheet, drawings: cachedTimelineDrawings.drawings }
    } else if (timelineModels.size && sheet.drawings?.some(drawing => drawing.content?.kind === 'timeline' && timelineModels.has(drawing.content.timeline.name))) {
      let changed = false
      const drawings = sheet.drawings.map(drawing => {
        if (drawing.content?.kind !== 'timeline') return drawing
        const model = timelineModels.get(drawing.content.timeline.name)
        if (!model || model === drawing.content.timeline) return drawing
        changed = true
        return { ...drawing, content: { ...drawing.content, timeline: model } }
      })
      if (changed) {
        timelineDrawingCache.set(sheetId, { generation: timelineGeneration, base: sheet.drawings, drawings })
        sheet = { ...sheet, drawings }
      }
    }
    const cachedSlicerDrawings = slicerDrawingCache.get(sheetId)
    if (cachedSlicerDrawings && cachedSlicerDrawings.generation === timelineGeneration && cachedSlicerDrawings.base === sheet.drawings) {
      if (cachedSlicerDrawings.drawings !== sheet.drawings) sheet = { ...sheet, drawings: cachedSlicerDrawings.drawings }
    } else if (slicerModels.size && sheet.drawings?.some(drawing => drawing.content?.kind === 'slicer' && slicerModels.has(drawing.content.slicer.name))) {
      let changed = false
      const drawings = sheet.drawings.map(drawing => {
        if (drawing.content?.kind !== 'slicer') return drawing
        const model = slicerModels.get(drawing.content.slicer.name)
        if (!model || model === drawing.content.slicer) return drawing
        changed = true
        return { ...drawing, content: { ...drawing.content, slicer: model } }
      })
      if (changed) {
        slicerDrawingCache.set(sheetId, { generation: timelineGeneration, base: sheet.drawings, drawings })
        sheet = { ...sheet, drawings }
      }
    }
    let input = viewInput(sheetId)
    const previous = entries.get(sheetId)
    // A resident pivot overlay (Task 28) moves the store's value and merge generations: the geometry is rebuilt over it.
    const structureGen = shared ? shared.merges(sheetId).gen : source.store(sheetId).structureGen ?? 0
    const valueGen = shared ? 0 : source.store(sheetId).stamp.valueGen
    const drawingGen = (remote ? remote.drawings(sheetId).gen : 0) + timelineGeneration
    const sized = sheetSizes.get(sheetId), resizeGen = sized?.gen ?? 0
    const same = (entry: SheetEntry) => entry.structureGen === structureGen && entry.valueGen === valueGen && entry.drawingGen === drawingGen && entry.resizeGen === resizeGen && entry.sparklineGen === sparklineGen && entry.regionStyleGen === regionStyleGen
    if (!override && previous && previous.revision === input.revision && same(previous)) return { entry: previous }
    if (previous && input.revision < previous.revision) {
      // Stale commit: never publish an older view. Session sizes or structure
      // that changed since are still applied, to the view already shown.
      if (!override && same(previous)) return { entry: previous }
      input = previous.input
    }
    // A rebuild for session sizes alone keeps the view buffers it already shows
    // (charged and held). A structure change (a worker layout publication)
    // refreshes the authored-hidden set and the mask derived from it.
    const sameView = Boolean(previous && previous.revision === input.revision && (shared !== null || sameInput(previous.input, input)))
    const sameStructure = sameView && previous!.structureGen === structureGen
    const order = sameView ? previous!.view.order : input.order ?? createIdentityOrder()
    const baseHidden = sameStructure ? previous!.view.baseHidden : shared ? shared.geometry(sheetId).baseHidden : sheetBaseHidden(sheet)
    const authored = () => visibilityFromHidden(createIntervalSet(displayIntervals(baseHidden.intervals, order)))
    // An adopted worker (filter) mask predates a newer authored-hidden set: the
    // shown mask is that mask AND NOT authored-hidden (it never revives a
    // filtered row; source identities are unchanged).
    const visibility = sameStructure ? previous!.view.visibility
      // A stream's mask is the server's (it applies C1, and a 'full' filter may show authored-hidden rows): taken as sent.
      : input.visibility ? (shared && !stream && sameView ? intersectVisibility(input.visibility, authored()) : input.visibility)
        : authored()
    const sizes = override ?? (sized && !sized.empty ? sized.snapshot() : NO_SESSION_SIZES)
    const overlay = shared ? undefined : pivotOverlays.get(sheetId)
    // A stream sheet's geometry is the server's layout alone (no cells, no drawings: they are pixels in the tiles).
    const built = remote ? pagedSheetGeometry(remote, sheetId, order, visibility, overflowFor(), sizes, true) : stream ? streamSheetGeometry(stream.wireLayout(sheetId), input.visibility ? { order, visibility } : undefined) : buildSheetGeometry(sheet, { order, ...(input.visibility ? { visibility } : {}), sizes, ...(overlay ? { overlay } : {}) })
    if (built.kind !== 'ready') throw new Error(built.diagnostics.map(d => d.message).join('; ') || 'This sheet cannot be laid out')
    const geometryBytes = remote ? (built as unknown as { chargeBytes: number }).chargeBytes : projectionBytes(built.metrics) + axisBytes(built.metrics.cols) + (built.cellIndexBytes ?? 0) + built.merges.estimatedBytes
    const bytes = geometryBytes + (built.sizedDrawings?.length ?? 0) * SIZED_DRAWING_BYTES + viewBufferBytes(shared ? null : order, shared && visibility === input.visibility ? null : visibility)
    return { candidate: { sheetId, sheet, sparklineGen, regionStyleGen, input, structureGen, valueGen, drawingGen, previous, order, baseHidden, visibility, built, bytes } }
  }
  /** Publishes a candidate: charges exactly its measured owners, holds it and
   * retires the previous entry on the next display commit. */
  const publishEntry = (candidate: Candidate, resizeGen: number): SheetEntry => {
    const { sheetId, sheet, sparklineGen, regionStyleGen, input, structureGen, valueGen, drawingGen, previous, order, baseHidden, visibility, built } = candidate
    bindOverflowCache(built, overflowFor())
    // A resident geometry is charged for its lifetime: the row projection (it
    // keeps its own copied segments; the build's row axis is dropped), the
    // column axis, the per-row cell index and merges. A paged one: its
    // projection, merge index and rebuilt axes (chargeBytes).
    if (remote) remote.mainLedger.chargeWhileHeld('geometry', [built], built.chargeBytes ?? 0)
    else mainLedger.chargeWhileHeld('geometry', [built], projectionBytes(built.metrics) + axisBytes(built.metrics.cols) + (built.cellIndexBytes ?? 0) + built.merges.estimatedBytes)
    // Drawings repositioned for session sizes (§5.6) are this geometry's own copies.
    if (built.sizedDrawings) mainLedger.chargeWhileReachable('drawings', [built.sizedDrawings], built.sizedDrawings.length * SIZED_DRAWING_BYTES)
    // Order and visibility buffers built on the main thread are charged once each,
    // while a view holds them: a resident sort/filter's, and the base visibility
    // words built here for any sheet (1,048,576 rows: ~132 KiB). A worker-backed
    // view's adopted buffers are charged by the workbook (adopt).
    chargeViewBuffers(shared ? null : order, shared && visibility === input.visibility ? null : visibility)
    const selection = previous?.view.selection ?? emptyGridSelection()
    const view: SheetView = { sheetId, revision: input.revision, order, baseHidden, visibility, sort: input.sort ?? null, filter: input.filter ?? null, selection }
    const used = shared?.layout(sheetId).used
    const entry: SheetEntry = {
      sheet, sparklineGen, regionStyleGen, revision: input.revision, structureGen, valueGen, drawingGen, resizeGen, input, view, geometry: built, metrics: built.metrics, body: input.filter || input.sort ? { r0: (input.filter?.range ?? input.sort!.range).r0 + (input.filter?.range ?? input.sort!.range).headerRows, r1: (input.filter?.range ?? input.sort!.range).r1 - (input.filter?.range ?? input.sort!.range).totalsRows } : shared ? used ? { r0: used.r0, r1: used.r1 } : null : usedBody(sheet),
      // Layout records are keyed by complete identity; a new view gets its own merge cache.
      // A worker layout/merge publication changes record boxes: fresh layouts then.
      layoutCache: previous && previous.structureGen === structureGen ? previous.layoutCache : new LayoutCache(), merges: new MergeQueryCache(64, mergeFormatBudget),
      ...((shared ? shared.layout(sheetId).frozen : sheet.frozen) ? { frozen: shared ? shared.layout(sheetId).frozen : sheet.frozen } : {}),
    }
    entries.set(sheetId, entry)
    holds.own(entry)
    if (previous) holds.retire(previous, serials.rendering ? serials.render : serials.render + 1)
    if (!previous) session.register(sheetId, { ...props.navigation?.sheets.get(sheetId), view, projection: entry.metrics, body: entry.body })
    else session.updateProjection(sheetId, entry.metrics, entry.body, view)
    return entry
  }
  const entryFor = (sheetId: string): SheetEntry => {
    const prepared = prepareEntry(sheetId)
    if ('entry' in prepared) { bindOverflowCache(prepared.entry.geometry, overflowFor()); return prepared.entry }
    return publishEntry(prepared.candidate, sheetSizes.get(sheetId)?.gen ?? 0)
  }
  // The committed revision: a stale (lower) prop revision never regresses the
  // owner that keys tiles, find and hit geometry; a newer one is built on use.
  const revisionOf = (sheetId: string): number => Math.max(entries.get(sheetId)?.revision ?? 0, viewInput(sheetId).revision)
  const identityOf = (sheetId: string): CacheIdentity => ({ docId, sheetId, valueGen: source.store(sheetId).stamp.valueGen, fontGen, viewGen: revisionOf(sheetId) })
  const globalViewGen = sheetIds.reduce((sum, id) => sum + revisionOf(id), 0)
  const ownerOf = (): WorkbookOwner => ({
    docId, globalViewGen: remote?.workbookOwner().globalViewGen ?? globalViewGen, workbookValueGen: remote?.workbookOwner().workbookValueGen ?? 0, fontGen,
    sheetVector: sheetIds.map(sheetId => ({ sheetId, revision: revisionOf(sheetId), valueGen: source.store(sheetId).stamp.valueGen })),
  })
  const ownerRef = useRef(ownerOf)
  ownerRef.current = ownerOf
  // Value generations too: a committed pivot change re-runs find (and every owner-keyed consumer) over the new values.
  const ownerKey = JSON.stringify([globalViewGen, fontGen, sheetIds.map(revisionOf), sheetIds.map(sheetId => source.store(sheetId).stamp.valueGen)])
  const sparklineViewKey = hasResolvedSparklines ? ownerKey : ''
  const sparklineViewKeyRef = useRef(sparklineViewKey)

  const entry = activeSheetId ? entryFor(activeSheetId) : null
  const activeSlicerDrawings = useMemo(() => slicerDrawingsOf(entry?.sheet.drawings), [entry?.sheet.drawings])
  const activeTimelineDrawings = useMemo(() => timelineDrawingsOf(entry?.sheet.drawings), [entry?.sheet.drawings])
  const identity = identityOf(activeSheetId)
  const identityKey = JSON.stringify([identity.docId, identity.sheetId, identity.valueGen, identity.fontGen, identity.viewGen])

  // ---- pane size and device scale ----
  const paneRef = useRef<HTMLDivElement | null>(null)
  // Restoring a far-edge origin against a larger fallback viewport would
  // clamp it before the first measurement. Seed both pane and row gutter
  // from the committed view, then let normal resize handling take over.
  const [pane, setPane] = useState(props.navigation?.pane ?? FALLBACK_PANE)
  const live = useLive()
  // A layout effect: its cleanup disconnects the observer inside the commit
  // that removes the pane, before the browser can report the removal. A report
  // already queued for a detached pane is ignored, so no update is ever queued
  // for an unmounted viewer (React would keep it, and the tree, until the
  // host's root renders again).
  useLayoutEffect(() => {
    const el = paneRef.current
    if (!el) return
    const update = () => {
      if (!live.current || !el.isConnected) return
      const width = el.clientWidth || FALLBACK_PANE.width, height = el.clientHeight || FALLBACK_PANE.height
      setPane(current => current.width === width && current.height === height ? current : { width, height })
    }
    update()
    if (typeof ResizeObserver === 'undefined') {
      window.addEventListener('resize', update)
      return () => window.removeEventListener('resize', update)
    }
    const ro = new ResizeObserver(update)
    ro.observe(el)
    return () => ro.disconnect()
  }, [live])
  const touchControls = useControlMedia('(pointer: coarse)')
  const [addressSpace, setAddressSpace] = useState<'display' | 'source'>('display')
  const [statusSlot, setStatusSlot] = useState<HTMLDivElement | null>(null)
  // The column headers grow a touch action lane only where GridSemantics draws one (it gets the sort and filter
  // menus): a local sheet, or a stream that sorts and filters. Otherwise the pane would keep a blank lane's height.
  const headerActions = !stream || Boolean(streamText && stream.sortOps)
  const headerHeight = columnHeaderHeight(touchControls, headerActions, headerActions)
  // The row gutter fits the largest row number shown (it widens past row 9999),
  // measured on the window this sheet last presented.
  const viewportHeight = Math.max(1, pane.height - headerHeight)
  const gutterOf = (sheetEntry: SheetEntry, win: ScrollWindow | undefined) => win ? rowGutterWidth(lastVisibleRowLabel(sheetEntry.metrics, win, viewportHeight)) : GRID_HEADER_SIZE
  const presented = entry ? windows.get(activeSheetId) : undefined
  const gutter = entry && presented ? gutterOf(entry, presented)
    : props.navigation?.sheets.get(activeSheetId)?.gutter ?? GRID_HEADER_SIZE
  // Stream F: on a coarse pointer or a narrow pane the zoom controls dock into the
  // toolbar; floating, they covered visible cells on a phone.
  const dockZoom = touchControls || pane.width < NARROW_PANE_PX
  // The corner the floating zoom pill covers: scrolling the active cell into view keeps it clear of that corner.
  const scrollInset = useMemo(() => showZoomControls && !dockZoom ? Object.freeze({ right: ZOOM_PILL.width + 2 * ZOOM_PILL.margin, bottom: ZOOM_PILL.height + ZOOM_PILL.margin }) : undefined, [showZoomControls, dockZoom])
  const viewportOf = (g: number): ViewportSize => ({ width: Math.max(1, pane.width - g), height: viewportHeight, ...(scrollInset ? { inset: scrollInset } : {}) })
  const viewport: ViewportSize = useMemo(() => viewportOf(gutter), [pane, headerHeight, gutter, scrollInset]) // eslint-disable-line react-hooks/exhaustive-deps
  // Live ratio: a display move re-renders here, re-admits the pool and re-keys tiles (S13 D-DPR).
  const liveDpr = Math.min(useDevicePixelRatio(), 3)
  // Stage 4a (S4 §6.5): a stream's tiles exist at the dpr buckets {1, 2} only, so its pane surface is laid out at the
  // bucket and the canvas's CSS size scales the whole pane once (no single tile is ever resampled).
  const nativeDpr = stream ? dprBucket(liveDpr) : liveDpr
  // Admit the pane surfaces before sizing any canvas; a lower device scale keeps
  // the pane within the bitmap budget, and nothing fits → a visible resource outcome.
  // Live print stores (while a print is prepared/open) are reserved beside the panes.
  const [printReserved, setPrintReserved] = useState(0)
  const fittedDpr = admitDeviceScale(viewport, nativeDpr, profile, printReserved)
  // A stream keeps to the buckets: 2 if it fits, else 1, else the resource outcome.
  const admittedDpr = stream && fittedDpr !== null ? (fittedDpr >= 2 ? 2 : fittedDpr >= 1 ? 1 : null) : fittedDpr
  const dpr = admittedDpr ?? nativeDpr
  const resourceNotice = admittedDpr === null ? t('sheet.viewTooLarge') : admittedDpr < nativeDpr ? t('sheet.lowResolution') : ''

  // ---- scroll window per sheet; zoom is retained per sheet in the session ----
  const windowFor = (sheetId: string, sheetEntry: SheetEntry): ScrollWindow => {
    // A stream's zoom is always one of the steps the server paints at.
    const zoom = stream ? nearestZoomStep(session.get(sheetId).zoom) : session.get(sheetId).zoom
    const frozen = sheetEntry.frozen ? { frozen: { rows: sheetEntry.frozen.rows, cols: sheetEntry.frozen.cols } } : {}
    let current = windows.get(sheetId)
    if (!current) {
      const offset = props.navigation?.sheets.get(sheetId)?.offset
      const created = createScrollWindow(sheetEntry.metrics, viewport, { zoom, deviceScale: dpr, offset, ...frozen })
      // The authored top-left cell of the scrolling pane is the first position.
      current = !offset && sheetEntry.frozen ? setScrollOffset(created, sheetEntry.metrics, viewport, initialOrigin(sheetEntry.frozen, created.frozen, sheetEntry.metrics)) : created
    } else if (current.deviceScale !== dpr || !sameFreeze(current.frozen, sheetEntry.frozen)) current = createScrollWindow(sheetEntry.metrics, viewport, { zoom: current.zoom, deviceScale: dpr, offset: current.logicalOrigin, ...frozen })
    else current = refreshScrollWindow(current, sheetEntry.metrics, viewport)
    windows.set(sheetId, current)
    return current
  }
  // Refresh against the CURRENT projection/viewport (a view commit or resize keeps
  // the logical origin and zoom; refresh only clamps).
  const windowKey = useRef('')
  const nextWindowKey = JSON.stringify([activeSheetId, entry?.revision, entry?.structureGen, entry?.resizeGen, viewport.width, viewport.height, dpr, Boolean(scrollInset)])
  if (entry && windowKey.current !== nextWindowKey) { windowKey.current = nextWindowKey; windowFor(activeSheetId, entry) }
  const scroll = entry ? windows.get(activeSheetId) ?? windowFor(activeSheetId, entry) : null
  const setWindow = (sheetId: string, next: ScrollWindow) => {
    // A stream's window never leaves the steps (every gesture settles; this is the backstop for any other entry).
    const sheetEntry = stream && !SHEET_ZOOM_STEPS.includes(next.zoom) ? entries.get(sheetId) : undefined
    if (sheetEntry) next = setScrollZoom(next, sheetEntry.metrics, viewport, nearestZoomStep(next.zoom), { x: viewport.width / 2, y: viewport.height / 2 })
    windows.set(sheetId, next)
    session.setZoom(sheetId, next.zoom)
    rerender()
  }
  const selection: GridSelection = entry ? session.get(activeSheetId).selection : emptyGridSelection()
  // Stage 4b (P10, Open item 2): unit mode asks for the shown window once it rests, focused mode for the resting
  // active cell. Keyed on what is shown, never on the re-render a reply triggers (the fetcher dedupes a same window).
  const streamViewGen = streamText && activeSheetId ? streamText.wireLayout(activeSheetId).viewGen : 0
  const streamLoaded = Boolean(streamText && activeSheetId && streamText.loadState(activeSheetId).completeness === 'complete')
  const activeCell = selection.active
  useLayoutEffect(() => {
    if (!props.navigation || !scroll) return
    props.navigation.active = activeSheetId
    props.navigation.pane = pane
    props.navigation.sheets.set(activeSheetId, { selection, zoom: scroll.zoom, gutter, offset: scroll.logicalOrigin })
  }, [props.navigation, activeSheetId, selection, scroll, pane, gutter])
  // Do not turn separate areas or a reordered display into a bounding box.
  const macroPart = entry && !entry.view.filter && !entry.view.sort && entry.view.order.kind === 'identity' &&
    selection.ranges.length === 1 && (!selection.gesture || selection.gesture.kind === 'cells')
    ? selection.ranges[0] : undefined
  useLayoutEffect(() => {
    props.macroCursor?.(sheetIds.indexOf(activeSheetId), activeCell?.row, activeCell?.col, macroPart)
  }, [props.macroCursor, sheetIds, activeSheetId, activeCell?.row, activeCell?.col, macroPart])
  useEffect(() => {
    if (!streamCells || !streamLoaded || !entry || !scroll || !activeSheetId) return
    if (streamA11yMode === 'focused') { if (activeCell) streamCells.focus(activeSheetId, streamViewGen, activeCell); return }
    const spans = visibleSpans(scroll.frozen, scroll.logicalOrigin, scroll.zoom, viewport)
    const sourceRows: number[] = []
    for (const [a, b] of spans.y) for (const run of entry.metrics.rows.visibleBetween(a, b).runs) for (let slot = run.start; slot <= run.end; slot++) sourceRows.push(entry.metrics.order.displayToSource(slot))
    const cols: Array<[number, number]> = []
    for (const [a, b] of spans.x) for (const run of entry.metrics.cols.visibleBetween(a, b).runs) cols.push([run.start, run.end])
    const width = cols.reduce((n, [a, b]) => n + b - a + 1, 0)
    if (!sourceRows.length || !width || sourceRows.length * width >= STREAM_A11Y_COARSE_CELLS[profile]) return
    sourceRows.sort((a, b) => a - b)
    const rows: Array<[number, number]> = []
    for (const r of sourceRows) { const last = rows[rows.length - 1]; if (last && r <= last[1] + 1) last[1] = Math.max(last[1], r); else rows.push([r, r]) }
    streamCells.showWindow(activeSheetId, streamViewGen, rows, cols)
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [streamCells, streamLoaded, activeSheetId, streamViewGen, scroll, viewport, entry, streamA11yMode, activeCell?.row, activeCell?.col, profile])

  // No CF sheet: only the optional-field check. CF blank coverage follows the
  // actual projected panes; the existing asset-swap path invalidates their tiles.
  const cfRules = entry?.sheet.conditionalFormatting
  const cfTextGen = useMemo(() => (!remote && cfRules ? cfRulesVersion(cfRules) : 0), [remote, cfRules])
  const hasRemoteCf = !!remote && !!activeSheetId && remote.layout(activeSheetId).hasConditionalFormatting === true
  // Ruling S5-M (M2): the midnight tick reaches only a sheet whose rules may read the clock. The parse publishes the fact on the
  // rules (`clockFree`, resident) and each ready worker reply carries it (remote); absent means "may read it". Every sheet holds the
  // day its keys and stamps name; a sheet not (yet) known to be clock-free follows the clock, a clock-free one keeps its day, so
  // learning the fact moves nothing and the tick reaches only the others.
  const appliedDays = useRef(new Map<string, number>()).current
  // The across-midnight follow-up: a sheet whose clock-free rules may read a cell that moves with the clock (a `ca` TODAY()
  // cell, `formula/loadClock.ts`) follows the tick too, so its preparation is judged on the new day.
  const clockFree = cfRules ? cfRules.clockFree === true && !documentClockTainted(entry!.sheet) : hasRemoteCf && remote!.cfClockFree(activeSheetId)
  const dayKey = activeSheetId ?? ''
  if (!clockFree || !appliedDays.has(dayKey)) appliedDays.set(dayKey, clockGen)
  const tickGen = appliedDays.get(dayKey)!
  const scopedCf = cfRules ? cfNeedsViewport(entry!.sheet) : false
  const cfViewport = (scopedCf || hasRemoteCf) && entry && scroll ? { metrics: entry.metrics, boxes: paneLogicalBoxes(scroll.frozen, scroll.logicalOrigin, scroll.zoom, viewport).map(box => {
    const range = tileRangeFor({origin:box,viewport:{width:box.width*scroll.zoom,height:box.height*scroll.zoom},zoom:scroll.zoom,dpr,extent:{width:entry.metrics.cols.totalCss(),height:entry.metrics.rows.totalCss()}},TILE_PREFETCH_RING)
    const first=tileLogicalBox(range.c0,range.r0,scroll.zoom,dpr),last=tileLogicalBox(range.c1,range.r1,scroll.zoom,dpr)
    return {x:first.x,y:first.y,width:last.x+last.width-first.x,height:last.y+last.height-first.y}
  }) } : undefined
  // S5-K: the referenced sheets' value generations (resident), or the cache's dependency epoch (remote), join the key.
  // S5-K: the lazy CF runtime (kept once loaded) builds the resident dependency key on every render; resident CF is withheld
  // until it is loaded.
  // Only a sheet whose rules name another sheet needs it; any other sheet's key part is empty, as before.
  const cfCross = cfRules?.rules.some(r => r.definition.kind !== 'unresolved' && r.definition.dependencySheets?.length)
  const [cfRuntime, setCfRuntime] = useState<typeof import('../../xlsx/cf/render')>()
  useEffect(() => { if (cfCross && !cfRuntime) void ensureConditionalFormatting([entry!.sheet]).then(cf => cf && setCfRuntime(cf)) }, [cfCross, cfRuntime])
  const cfDepGen = cfRules ? cfCross ? cfRuntime?.cfResidentDependencyKey(cfRules, entry!.sheet.name, source.sheets, id => source.store(id)) : '' : hasRemoteCf ? remote!.cfDependencyEpoch(activeSheetId) : 0
  const cfLiveKey = cfRules ? cfDepGen === undefined ? undefined : JSON.stringify([source.store(activeSheetId).stamp.docId, activeSheetId, source.store(activeSheetId).stamp.valueGen, entry?.structureGen, cfTextGen, scopedCf ? entry?.revision : 0, tickGen, cfDepGen]) : hasRemoteCf ? JSON.stringify([identity.docId, activeSheetId, identity.valueGen, identity.viewGen, entry?.structureGen, remote!.merges(activeSheetId).gen, remote!.isClosed, tickGen, cfDepGen]) : undefined
  const cfViewportKey = cfViewport ? JSON.stringify([cfLiveKey, cfViewport.boxes]) : cfLiveKey
  const [viewportCf,setViewportCf]=useState<{key:string;generation:string|undefined;boxes?:readonly LogicalCellBox[];batch:import('../../xlsx/cf/render').CfPaintBatch|undefined}|null>(null)
  const heldViewportCf=useRef<import('../../xlsx/cf/render').CfPaintBatch|undefined>(undefined)
  useEffect(()=>{const old=heldViewportCf.current;heldViewportCf.current=viewportCf?.batch;if(old!==heldViewportCf.current)old?.dispose()},[viewportCf])
  useEffect(() => () => {
    heldViewportCf.current?.dispose()
    for (const s of doc.sheets) {
      void ensureConditionalFormatting([s]).then(cf => cf?.disposeSheetCfStatistics(s))
    }
  }, [doc])
  useEffect(()=>{
    if(!cfViewportKey || assets?.cfViewportKey===cfViewportKey && assets?.cfLiveKey===cfLiveKey) { setViewportCf(null); return }
    if(!cfRules || !entry || !assets || assets.sheetId!==activeSheetId) { setViewportCf(null); return }
    let cancelled=false
    const sheet=entry.sheet
    void ensureConditionalFormatting([sheet]).then(async cf=>{
      const batch=await cf?.prepareCfPaint(sheet,{store:source.store(activeSheetId!),workbook:source,memory:cf.paintMemoryFor(doc,chartParent),valuePolicy:doc.valuePolicy??'engine',evaluation:cf.cfDocumentEvaluationOf(doc),viewport:cfViewport})
      if(cancelled){batch?.dispose();return}
      setViewportCf({key:cfViewportKey,generation:cfLiveKey,boxes:batch ? cfViewport?.boxes : undefined,batch})
    })
    return()=>{cancelled=true}
    // CF-only work: font/image/chart leases do not depend on scroll position.
    // eslint-disable-next-line react-hooks/exhaustive-deps
  },[assets,cfViewportKey,doc,chartParent])
  const currentViewportCf=viewportCf?.generation===cfLiveKey ? viewportCf : undefined

  // ---- Task 9 derived text: one prepared current-generation effective format
  // for the visible source cells (plus the active cell). Find/copy prepare their
  // own batch scopes through the same helpers; display holds one scope here.
  // Resident sheets gate on their parsed rules; remote sheets gate on the
  // worker-published CF presence flag, so plain sheets never take a receiver
  // grant. A missing or refused scope always means base formatting, never a guess.
  const prepareResidentScope = async (sheet: XlsxSheet, rects: readonly SourceRect[], batchSignal: AbortSignal, budget: FormatBudget, hosts?: import('../../xlsx/cf/text').CfFrameHostSource): Promise<EffectiveFormatScope | undefined> => {
    if (!sheet.conditionalFormatting?.rules.length || !rects.length || batchSignal.aborted) return undefined
    const text = await import('../../xlsx/cf/text')
    if (batchSignal.aborted) return undefined
    return text.prepareCfTextScope(sheet, {
      rects,
      store: source.store(sheet.sheetId ?? sheetIds[doc.sheets.findIndex(candidate => candidate.name === sheet.name)]!),
      workbook: source,
      signal: batchSignal,
      budget,
      evaluation: text.cfDocumentEvaluationOf(doc),
      ...(hosts ? { hosts } : {}),
    })
  }
  /**
   * Rulings S3-A11Y-PAGED and S4-L: the paged grid semantics' scope never paints, so it reads the frame's own hosts
   * (`createFrameHostSource`): each cell's logical box from the sheet metrics, its screen base style (`styleForCell`),
   * the cell itself, and its un-inset text width measured by the frame's own layout host on the CF-effective cell. Read
   * at call time from the committed entry; a cell not loaded yet, hidden or outside the metrics has no host, which
   * withholds its bar or icon (fail closed). Nothing is retained per cell.
   */
  const frameHostSource = (sheetId: string): import('../../xlsx/cf/text').CfFrameHostSource => createFrameHostSource(() => {
    const sheetEntry = entries.get(sheetId)
    // Final review I3: resident display semantics read the same live hosts (no remote session needed).
    if (!sheetEntry || (remote && remote.isClosed)) return undefined
    return {
      metrics: sheetEntry.metrics,
      cellAt: at => cellAt(sheetEntry, at),
      styleOf: cell => styleForCell(sheetEntry, cell),
      layoutHost: () => layoutHost(sheetEntry.sheet),
    }
  })
  const prepareRemoteScope = async (sheetId: string, rects: readonly SourceRect[], batchSignal: AbortSignal, budget: FormatBudget, base?: import('../../xlsx/tableStyles/regionLayer').RegionStyleLayer, onEmpty?: () => void, hosts?: import('../../xlsx/cf/text').CfFrameHostSource): Promise<EffectiveFormatScope | undefined> => {
    if (!remote || !rects.length || batchSignal.aborted) return undefined
    // A paged worker read that never settles (no failure, no notification)
    // must not hang the preparation forever. 15s covers slow healthy loads
    // (large viewports) and only fires on genuinely stuck requests.
    const CF_PREPARE_SETTLE_TIMEOUT_MS = 15000
    const identity = remote.identity(sheetId)
    const structureGen = remote.merges(sheetId).gen
    // Scope liveness is generations-only: the per-run abort signal cancels
    // in-flight waits (checked explicitly), but must not kill a built scope
    // when a bail-out re-run (same key, scope already claimed) cleans up.
    // Otherwise the claimed scope goes stale with no recovery (same key, no
    // new prepare). Explicit disposal (key change, unmount) ends scopes.
    const depEpoch = remote.cfDependencyEpoch(sheetId)
    const live = () => !remote.isClosed && remote.identity(sheetId).docId === identity.docId && remote.identity(sheetId).valueGen === identity.valueGen && remote.identity(sheetId).viewGen === identity.viewGen && remote.merges(sheetId).gen === structureGen && remote.cfDependencyEpoch(sheetId) === depEpoch
    const current = () => live() && !batchSignal.aborted
    const text = await import('../../xlsx/cf/text')
    if (!current()) return undefined
    return text.prepareCfWireScope(
      async chunk => {
        if (!current()) return { result: undefined, release: () => {} }
        const stamp = {
          owner: identity.docId, sheetId, workbookValueGen: identity.valueGen, cfGen: 0, viewGen: identity.viewGen, structureGen, clockGen: tickGen,
        }
        let held = remote.acquireCfPreparation(sheetId, chunk, stamp, batchSignal)
        // A failed entry never reloads on its own, so a churn-time refusal
        // (stale stamp while the worker races ahead) would stick past
        // quiescence: drop the suspect generation once and re-read fresh.
        // Bounded to one retry — a persistent failure fails closed below.
        if (held.state.state === 'failed') {
          held.release()
          remote.invalidateCf(sheetId, chunk)
          if (!current()) return { result: undefined, release: () => {} }
          held = remote.acquireCfPreparation(sheetId, chunk, stamp, batchSignal)
        }
        // The entry mutates under the loader: always re-read, never narrow.
        // A read that never settles (no failure, no notification — e.g. a
        // paged text read racing page loads) times out once, drops the stuck
        // entry and re-reads fresh. Bounded: a second timeout fails closed.
        const settled = (): boolean => held.state.state === 'ready' || held.state.state === 'failed' || !current()
        const waitSettled = async (): Promise<boolean> => {
          if (settled() || batchSignal.aborted) return true
          const outcome = await text.awaitSettled(settled, notify => remote.subscribe(notify), batchSignal, CF_PREPARE_SETTLE_TIMEOUT_MS)
          return outcome === 'settled' || settled()
        }
        try {
          if (!(await waitSettled()) && current() && !batchSignal.aborted) {
            held.release()
            remote.invalidateCf(sheetId, chunk)
            if (!current()) return { result: undefined, release: () => {} }
            held = remote.acquireCfPreparation(sheetId, chunk, stamp, batchSignal)
            await waitSettled()
          }
          // States are copied synchronously by the scope builder; the entry is
          // always released here, so the scope never holds provider leases.
          const release = (): void => held.release()
          if (!current() || !settled() || held.state.result?.kind !== 'ready') return { result: undefined, release }
          return { result: held.state.result, release }
        } catch {
          held.release()
          return { result: undefined, release: () => {} }
        }
      },
      rects,
      // Ruling S4-ROW-EXACT: the authored row heights the paged layout holds (pt), for the icon frame.
      { budget, current: live, identityOf: id => remote.identity(id).valueGen, retainDependencies: deps => remote.retainCfDependencies(sheetId, deps), base, onEmpty, ...(hosts ? { hosts } : {}), rowPtOf: text.cfRowPtOfOverrides(remote.layout(sheetId).rowOverrides, remote.layout(sheetId).defaultRowPt), rowUniformOf: text.cfRowUniformOfLayout(remote.layout(sheetId).nonUniformFontRows), colors: remote.formatting().colors ?? { theme: doc.sheets[sheetIds.indexOf(sheetId)]?.drawingTheme?.palette }},
    )
  }
  const residentBatch = currentViewportCf?.batch ?? (assets?.cfLiveKey === cfLiveKey ? assets?.lease.assets.conditionalFormatting : undefined)
  const residentCoverage = currentViewportCf?.batch ? currentViewportCf.boxes : residentBatch ? assets?.cfBoxes : undefined
  const residentFrameAssets = !cfRules ? assets?.lease.assets : assets ? {...assets.lease.assets, conditionalFormatting: residentBatch} : undefined
  useEffect(()=>{
    if(assets?.cfLiveKey && assets.cfLiveKey!==cfLiveKey) assets.lease.assets.conditionalFormatting?.dispose()
  },[assets,cfLiveKey])
  const paintedCf=useRef<string|undefined>(undefined)
  useLayoutEffect(() => {
    if (!remote || !activeSheetId || !remote.layout(activeSheetId).hasConditionalFormatting) return
    remote.takeCfDirtyRects(activeSheetId) // completed scopes repaint uncached tiles; generation changes invalidate below
  }, [remote, activeSheetId, loadTick])

  useEffect(() => {
    if (!activeSheetId) return
    let cancelled = false
    const sheetIndex = sheetIds.indexOf(activeSheetId)
    let assetDoc = activeDrawings ? documentWithDrawings(doc, sheetIndex, activeDrawings) : doc
    if (activeSparklines) assetDoc = documentWithSparklines(assetDoc, sheetIndex, activeSparklines)
    const leaseShaper = shaperState?.shaper
    void loadAssets(assetDoc, { ...(fontKey ? { fallbackFonts } : {}), ...(leaseShaper ? { shaper: leaseShaper } : {}), ...(officeMath ? { officeMath } : {}), sheetIndex, profile, imageCache: imageCacheFor(), chartOwner: doc, chartParent, ...(cfRules ? {cfStore:source.store(activeSheetId),cfWorkbook:source} : {}), ...(cfViewport ? { cfViewport } : {}) }).then(next => {
      if (cancelled) { next.dispose(); return }
      if (fontGenRef.current.key !== assetKey || fontGenRef.current.gen === 0) fontGenRef.current = { key: assetKey, gen: fontGenRef.current.gen + 1 }
      setAssets({ lease: next, fontGen: fontGenRef.current.gen, fontKey, ...(leaseShaper ? { shaper: leaseShaper } : {}), sheetId: activeSheetId, sparklineGen: activeSparklines?.gen ?? 0, cfLiveKey, cfViewportKey, cfBoxes:cfViewport?.boxes })
    })
    return () => { cancelled = true }
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [doc, assetKey, activeSheetId, profile, activeDrawings?.gen, activeSparklines?.gen, chartParent, residentDrawingGen])

  // ---- layers ----
  // Visible source cells for the display text scope: what the grid actually
  // presents (plus the active cell), in source coordinates. Exact cover, never
  // a dense hull; over-count inputs skip preparation here (the batch engines
  // still cover their own scopes).
  const cfTextRects = ((): SourceRect[] | undefined => {
    if (!entry || !scroll || !activeSheetId) return undefined
    // Presence gate before any admission: resident sheets carry their parsed
    // rules; remote sheets use the worker-published CF presence flag (worker
    // tiles already paint remote CF; this only gates derived text).
    const hasCf = remote
      ? remote.layout(activeSheetId).hasConditionalFormatting === true
      : !!entry.sheet.conditionalFormatting?.rules.length
    if (!hasCf) return undefined
    const spans = visibleSpans(scroll.frozen, scroll.logicalOrigin, scroll.zoom, viewport)
    let count = 0
    for (const [a, b] of spans.y) {
      for (const run of entry.metrics.rows.visibleBetween(a, b).runs) count += run.end - run.start + 1
    }
    let cols = 0
    for (const [a, b] of spans.x) {
      for (const run of entry.metrics.cols.visibleBetween(a, b).runs) cols += run.end - run.start + 1
    }
    if (count === 0 || cols === 0 || count * cols > CF_PAINT_BATCH_CELLS) return selection.active ? [{r0:selection.active.row,r1:selection.active.row,c0:selection.active.col,c1:selection.active.col}] : undefined
    const cells: { row: number; col: number }[] = []
    for (const [a, b] of spans.y) {
      for (const run of entry.metrics.rows.visibleBetween(a, b).runs) {
        for (let slot = run.start; slot <= run.end; slot++) {
          const row = entry.view.order.displayToSource(slot)
          for (const [c, d] of spans.x) {
            for (const colRun of entry.metrics.cols.visibleBetween(c, d).runs) {
              for (let col = colRun.start; col <= colRun.end; col++) cells.push({ row, col })
            }
          }
        }
      }
    }
    if (selection.active) cells.push({ row: selection.active.row, col: selection.active.col })
    if (!cells.length) return undefined
    return coverCellsToRects(cells)
  })()
  // Live CF generation for the display key: a changed rule set must invalidate
  // the held scope even when value generations and rects are unchanged.
  // The dependency generation (cross-sheet reads) is part of it too, as in the paint key (PR #81 bot P2): a
  // referenced sheet's commit must not leave a scope the dependency-liveness check rejects held under a matching key.
  // Memoized on the parsed rules object so the JSON normalization runs only
  // when rules actually change (per render it would dominate scrolling).

  const cfTextKey = cfTextRects && entry && activeSheetId
    ? JSON.stringify([ownerKey, identityKey, nextWindowKey, cfTextKeyFor({ sheetId: activeSheetId, valueGen: identityOf(activeSheetId).valueGen, cfGen: cfTextGen, rects: cfTextRects }), remote?.merges(activeSheetId).gen ?? -1, tickGen, cfDepGen ?? null])
    : undefined
  const [cfText, setCfText] = useState<{ key: string; scope: EffectiveFormatScope | undefined; empty?: boolean } | null>(null)
  const heldCfText = useRef<EffectiveFormatScope | undefined>(undefined)
  // Bounded recovery budget per key: a scopeless preparation retries on worker
  // notifications and settle timeouts, but a persistently refused key gives
  // up instead of re-reading forever. A new key resets the budget.
  const cfTextRetries = useRef<{ key: string; count: number }>({ key: '', count: 0 })
  // In-flight ownership: one explicitly owned operation per key, independent
  // of the published cfText state (which is null while a preparation is
  // pending). The op id is minted when the preparation starts and is the
  // single authority for cancellation and publication; a superseded or
  // stale operation can never publish or clear a newer one.
  interface CfTextOp { id: number; key: string; abort: AbortController }
  const cfTextOp = useRef<CfTextOp | null>(null)
  const cfTextOpSeq = useRef(0)
  const cfTextMounted = useRef(true)
  useEffect(() => {
    cfTextMounted.current = true
    return () => {
      cfTextMounted.current = false
      const op = cfTextOp.current
      if (op) { op.abort.abort(); cfTextOp.current = null }
    }
  }, [])
  const latestCfTextKey = useRef<string | undefined>(undefined)
  latestCfTextKey.current = cfTextKey
  useEffect(() => { const old = heldCfText.current; heldCfText.current = cfText?.scope; if (old !== heldCfText.current) old?.dispose() }, [cfText])
  useEffect(() => () => heldCfText.current?.dispose(), [])
  useEffect(() => {
    if (!entry || !scroll || !cfTextRects || !cfTextKey || !activeSheetId) {
      if (cfText !== null) setCfText(null)
      return
    }
    // Already holding matching CF text — or a deterministically empty sheet —
    // for this key: nothing to do. Otherwise a new preparation starts; the key
    // is claimed only by a published scope, so a canceled or superseded run
    // always retries instead of sticking. A worker notification (loadTick)
    // re-runs a scopeless, non-empty preparation, which is how a refused first
    // attempt recovers once the worker can serve it (the loader drops a failed
    // entry and re-reads fresh). Recovery is bounded per key so a persistent
    // refusal fails closed instead of re-reading forever. The bound covers
    // load churn plus viewport changes (zoom/scroll keep the same key but
    // need fresh attempts as pages load for the new viewport). Concurrent
    // duplicates are suppressed by operation ownership, independent of the
    // published cfText state (which is null while a preparation is pending).
    if (cfText?.key === cfTextKey && (cfText.scope || (cfText as { empty?: boolean } | null)?.empty)) return
    const cleanup = () => {
      if (cfTextKey !== latestCfTextKey.current) {
        const op = cfTextOp.current
        if (op?.key === cfTextKey) {
          op.abort.abort()
          cfTextOp.current = null
        }
      }
    }
    const op = cfTextOp.current
    if (op && op.key === cfTextKey && cfTextOpSeq.current === op.id) return cleanup
    if (cfTextOp.current && cfTextOp.current.key !== cfTextKey) {
      cfTextOp.current.abort.abort()
      cfTextOp.current = null
    }
    if (cfText?.key === cfTextKey) {
      if (cfTextRetries.current.key !== cfTextKey) cfTextRetries.current = { key: cfTextKey, count: 0 }
      if (++cfTextRetries.current.count > 10) return
    } else {
      cfTextRetries.current = { key: cfTextKey, count: 0 }
    }
    const runId = ++cfTextOpSeq.current
    const abort = new AbortController()
    const ownedOp: CfTextOp = { id: runId, key: cfTextKey, abort }
    cfTextOp.current = ownedOp
    const sheet = entry.sheet, sheetId = activeSheetId
    void (async () => {
      // A refused preparation (budget pressure) leaves base text rather than
      // failing the render; a canceled one is simply dropped.
      let scope: EffectiveFormatScope | undefined
      let empty = false
      try {
        scope = remote
          ? await prepareRemoteScope(sheetId, cfTextRects, abort.signal, semanticFormatBudget, undefined, () => { empty = true }, frameHostSource(sheetId))
          : await prepareResidentScope(sheet, cfTextRects, abort.signal, semanticFormatBudget, frameHostSource(sheetId))
      } catch {
        scope = undefined
      }
      // Only the owning operation may clear itself or publish; a superseded
      // (key-changed/unmounted) or stale operation discards its result.
      if (cfTextOp.current?.id !== runId) { scope?.dispose(); return }
      cfTextOp.current = null
      if (abort.signal.aborted || !cfTextMounted.current || cfTextKey !== latestCfTextKey.current) {
        scope?.dispose()
        return
      }
      // Equivalent states commit nothing: without this guard every failed
      // preparation would re-render and immediately re-prepare in a hot loop.
      // Deterministically empty sheets are marked so notifications stop
      // re-preparing them; anything else retries on the next notification.
      const next = empty ? { key: cfTextKey, scope, empty: true as const } : { key: cfTextKey, scope }
      setCfText(previous => (previous?.key === next.key && previous?.scope === next.scope && (previous as typeof next).empty === next.empty) ? previous : next)
    })()
    return cleanup
    // CF-only work: helpers are render-scoped closures over the same inputs.
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [entry, scroll, viewport, cfTextKey, cfText, activeSheetId, loadTick])
  // Gate scope consumption by identity: while a replacement preparation is
  // pending, the previous sheet/generation scope must not format new cells.
  const liveCfScope = liveScopeFor(cfText, cfTextKey)
  type RemotePaintState = { key: string; generation: string; scope?: EffectiveFormatScope; empty?: boolean; coverage?: ReturnType<typeof collectCfCoverage> }
  const [remotePaintState, setRemotePaintState] = useState<RemotePaintState | null>(null)
  const heldRemotePaint = useRef<RemotePaintState | null>(null)
  useEffect(() => {
    const old=heldRemotePaint.current; heldRemotePaint.current=remotePaintState
    if(old!==remotePaintState){old?.scope?.dispose();old?.coverage?.dispose()}
  },[remotePaintState])
  useEffect(()=>()=>{heldRemotePaint.current?.scope?.dispose();heldRemotePaint.current?.coverage?.dispose()},[])
  useEffect(()=>{
    if(!remote || !hasRemoteCf || !cfViewport || !cfViewportKey || !cfLiveKey || !entry || remote.isClosed){setRemotePaintState(null);return}
    let cancelled=false
    const abort=new AbortController(),key=cfViewportKey,generation=cfLiveKey,sheetId=activeSheetId
    const identity=remote.identity(sheetId),structureGen=remote.merges(sheetId).gen
    const current=()=>!cancelled && !abort.signal.aborted && !remote.isClosed && remote.identity(sheetId).docId===identity.docId && remote.identity(sheetId).valueGen===identity.valueGen && remote.identity(sheetId).viewGen===identity.viewGen && remote.merges(sheetId).gen===structureGen
    let coverage:ReturnType<typeof collectCfCoverage>|undefined
    void(async()=>{
      let empty=false
      let scope:EffectiveFormatScope|undefined
      try {
        coverage=collectCfCoverage(entry.metrics,cfViewport.boxes,semanticFormatBudget)
        scope=await prepareRemoteScope(sheetId,coverage.rects,abort.signal,semanticFormatBudget,regionStylesFor(entry.sheet),()=>{empty=true})
        if(!scope && !empty) throw new Error('Conditional formatting is unavailable for these tiles; base formatting is shown.')
      } catch {
        coverage?.dispose();coverage=undefined
        if(current())announce(plain('sheet.cfUnavailable'))
      }
      if(!current()){scope?.dispose();coverage?.dispose();return}
      setRemotePaintState({key,generation,scope,empty,coverage})
    })()
    return()=>{cancelled=true;abort.abort()}
    // Coverage changes only on tile-ring, committed view, source or geometry changes.
    // eslint-disable-next-line react-hooks/exhaustive-deps
  },[remote,cfViewportKey,cfLiveKey,entry?.regionStyleGen])
  const currentRemotePaint = remotePaintState?.generation===cfLiveKey && !remote?.isClosed ? remotePaintState : undefined
  const remotePaint = useMemo(() => {
    const scope=currentRemotePaint?.scope
    if(!remote || !scope || !activeSheetId || !cfLiveKey || remote.isClosed)return undefined
    const id=remote.identity(activeSheetId)
    return {key:cfLiveKey,stamp:{owner:id.docId,sheetId:activeSheetId,workbookValueGen:id.valueGen,cfGen:scope.gen,viewGen:id.viewGen,structureGen:remote.merges(activeSheetId).gen,clockGen:tickGen},
      layer:scope.paintLayer ?? {rects:scope.regions??[],retainedBytes:0,styleAt:scope.effectiveStyle},
      // The lazy scope's bar painter (Task 22): the paged view paints exactly the bars the wire carried.
      barAt:(row:number,col:number)=>scope.barAt?.(row,col),
      paintBars:(ctx:CanvasRenderingContext2D,cellRect:Parameters<NonNullable<typeof scope.paintBars>>[1],visible:{r0:number;c0:number;r1:number;c1:number},scale:{zoom:number;dpr:number;output?:'logical'|'device'})=>scope.paintBars?.(ctx,cellRect,visible,scale)??true,
      hidesTextAt:(row:number,col:number,host:Parameters<NonNullable<typeof scope.hidesTextAt>>[2],scale:{zoom:number;dpr:number;output?:'logical'|'device'})=>scope.hidesTextAt?.(row,col,host,scale)??false,
      // Its icon painter (Task 29): the paged view paints, insets and hides text exactly where the wire icon paints.
      iconAt:(row:number,col:number)=>scope.iconAt?.(row,col),
      paintIcons:(ctx:CanvasRenderingContext2D,cellRect:Parameters<NonNullable<typeof scope.paintIcons>>[1],visible:{r0:number;c0:number;r1:number;c1:number},scale:{zoom:number;dpr:number;output?:'logical'|'device'})=>scope.paintIcons?.(ctx,cellRect,visible,scale)??true,
      textInsetAt:(row:number,col:number,host:Parameters<NonNullable<typeof scope.textInsetAt>>[2],scale:{zoom:number;dpr:number;output?:'logical'|'device'})=>scope.textInsetAt?.(row,col,host,scale),
      layoutCell:(...args:Parameters<NonNullable<typeof scope.layoutCell>>)=>scope.layoutCell!(...args),dispose(){}}
  },[remote,currentRemotePaint,liveCfScope,activeSheetId,cfLiveKey])
  const frameAssets=remote && hasRemoteCf && residentFrameAssets ? {...residentFrameAssets,conditionalFormatting:remotePaint} : residentFrameAssets

  const baseRef = useRef<HTMLCanvasElement | null>(null)
  const wrapperRef = useRef<HTMLDivElement | null>(null)
  const palette = useCanvasColors(wrapperRef, look.theme)
  useTooltips(wrapperRef)
  const overlayRef = useRef<HTMLCanvasElement | null>(null)
  const scrollerRef = useRef<HTMLDivElement | null>(null)
  const device = { width: Math.ceil(viewport.width * dpr), height: Math.ceil(viewport.height * dpr) }
  const surfaceBytes = paneSurfaceBytes(viewport, dpr) + printReserved
  const latestGeometry = useRef({ viewport, dpr })
  latestGeometry.current = { viewport, dpr }
  const rendererRef = useRef<SheetTileRenderer | null>(null)
  // Created lazily in effects: an unmount (or StrictMode's dev re-mount) disposes
  // it, and the next effect run starts a fresh pool instead of a closed one.
  const rendererFor = (): SheetTileRenderer => {
    const current = rendererRef.current
    if (current && current.surfaceBytes === surfaceBytes && current.profile === profile) return current
    current?.dispose()
    return rendererRef.current = new SheetTileRenderer(profile, surfaceBytes)
  }
  useEffect(() => () => { rendererRef.current?.dispose(); rendererRef.current = null }, [])
  // Stage 4a (S4 §6.5): the active stream sheet's tile source, created lazily like the renderer (an unmount, or
  // StrictMode's dev re-mount, disposes it and the next frame starts a fresh one). Arrivals coalesce into one repaint.
  // Local mode reads no media query and keeps a constant here (it is in the base effect's dependencies).
  const tilePalette: TilePalette = stream ? tilePaletteFor(look.theme) : 'light'
  const tilePaletteRef = useRef(tilePalette)
  tilePaletteRef.current = tilePalette
  const [streamTick, setStreamTick] = useState(0)
  const streamTilesRef = useRef<{ stream: NonNullable<typeof stream>; sheetId: string; source: StreamTileSource; stop(): void } | null>(null)
  const streamTilesFor = (): StreamTileSource | null => {
    if (!stream || !activeSheetId) return null
    const current = streamTilesRef.current
    if (current && current.stream === stream && current.sheetId === activeSheetId) return current.source
    current?.stop()
    const sheetId = activeSheetId
    const source = createStreamTileSource({ sheetId, viewGen: () => stream.identity(sheetId).viewGen, palette: () => tilePaletteRef.current, tiles: stream.tiles(), decode: decodeStreamTile })
    let raf = 0
    const off = source.onArrive(() => { if (!raf) raf = requestAnimationFrame(() => { raf = 0; setStreamTick(tick => tick + 1) }) })
    streamTilesRef.current = { stream, sheetId, source, stop: () => { off(); if (raf) cancelAnimationFrame(raf); source.dispose() } }
    return source
  }
  useEffect(() => () => { streamTilesRef.current?.stop(); streamTilesRef.current = null }, [])
  const markKey = watermark ? JSON.stringify(watermark) : ''
  const mark = useMemo(() => normalizeWatermark(watermark), [markKey]) // eslint-disable-line react-hooks/exhaustive-deps
  const biasRef = useRef({ x: 0, y: 0 })
  const overlayPaints = useRef(0)
  // Published by the overlay pass as state, so the status follows it (a declared
  // coarse state); an empty selection always clears it.
  const [selectionIncomplete, setSelectionIncomplete] = useState(false)
  const workerPlans = useMemo(() => remote ? new WorkerViewportPlans(remote) : null, [remote])
  // Repaint memory admitted per record at construction (spec §§5.6, 12.4): O(1)
  // per record against the hard main budget; the cache charge follows each
  // insertion/eviction at once, and the paint batch holds what it keeps alive.
  const layoutAdmission = useMemo<LayoutAdmission>(() => {
    let held = 0
    const publish = () => mainLedger.set('layout', 'paint-records', held)
    return {
      admit: bytes => { if (mainLedger.bytes + bytes > MAIN_THREAD_BUDGETS[budgetProfile]) return false; held += bytes; publish(); return true },
      release: bytes => { held = Math.max(0, held - bytes); publish() },
      hold: bytes => { held += bytes; publish() },
      cacheChanged: delta => mainLedger.set('layout', 'caches', Math.max(0, mainLedger.ownerBytes('layout', 'caches') + delta)),
      nativeChanged: delta => mainLedger.set('canvasText', 'tiles', Math.max(0, mainLedger.ownerBytes('canvasText', 'tiles') + delta)),
      measureChanged: delta => mainLedger.set('canvasText', 'measure', Math.max(0, mainLedger.ownerBytes('canvasText', 'measure') + delta)),
    }
  }, [mainLedger, budgetProfile])
  // One shared, admitted measurement context for every record layout (§12.4).
  const measure = useMemo(() => new SharedMeasureContext(() => layoutAdmission), [layoutAdmission])
  measure.setFontGen(fontGen)
  measure.setShaper(activeShaper)
  const layoutHostFor = useMemo(() => new WeakMap<XlsxSheet, CellLayoutHost>(), [measure])
  const presentCell = useSemanticPresentations(entry?.sheet, identity.valueGen, semanticFormatBudget, liveCfScope)
  const layoutHost = (sheet: XlsxSheet): CellLayoutHost => {
    let host = layoutHostFor.get(sheet)
    if (!host) layoutHostFor.set(sheet, host = measure.host(sheet))
    return host
  }
  useEffect(() => () => workerPlans?.dispose(), [workerPlans])
  // Two sources: the base present and the find overlay each own (and clear)
  // only their own refusal, so an unrelated present never hides a find one.
  const [overflowNotice, setOverflowNotice] = useState('')
  const overflowNoticeRef = useRef('')
  const [findOverflowNotice, setFindOverflowNotice] = useState('')
  // Without a language or texts from the host, the painted notices stay as the engine writes them.
  const words = textSource === EN ? undefined : paintWords(t, textSource)
  const wordsKey = words && [words.drawn?.tag, words.loading, words.coarse, words.noLayout, words.failed].join('\n')
  const frameOf = (): SheetFrame | null => {
    // Not redundant with entryFor(): a sibling viewer unmounting or a workbook
    // reset may have closed the shared cache between this render and its layout
    // effect. Rebinding at frame-time ensures entry.geometry paints against a
    // live, open owner instead of a closed one.
    if (entry) bindOverflowCache(entry.geometry, overflowFor())
    if (!entry || !scroll) return null
    const streamTiles = streamTilesFor()
    if (stream && streamTiles) {
      // A stream frame (S4 §6.5): the server's tiles under the server's identity (valueGen and fontGen fixed at 0), the
      // wire palette as the palette key, and nothing that paints a cell locally (no plan, assets, CF or watermark).
      return {
        sheet: entry.sheet, geometry: entry.geometry, identity: stream.identity(activeSheetId), colors: palette.colors, paletteKey: tilePalette,
        origin: scroll.logicalOrigin, viewport, zoom: scroll.zoom, dpr, extent: { width: entry.metrics.cols.totalCss(), height: entry.metrics.rows.totalCss() },
        layoutCache: entry.layoutCache, merges: entry.merges, structureGen: entry.structureGen, ...(scroll.frozen ? { frozen: scroll.frozen } : {}), stream: streamTiles,
      }
    }
    let sparklineViews: Map<string, import('../../xlsx/view/renderViewport').SparklineViewState> | undefined
    if (hasResolvedSparklines) {
      sparklineViews = new Map()
      for (const dataSheet of doc.sheets) {
        const sheetId = dataSheet.sheetId ?? dataSheet.name
        const sheetEntry = entries.get(sheetId)
        const input = viewInput(sheetId)
        // A stale external prop cannot regress a view the workbook has already
        // committed for this source sheet.
        const committedView = sheetEntry && sheetEntry.revision >= input.revision ? sheetEntry.view : undefined
        const visibility = committedView?.visibility ?? input.visibility
        if (!visibility) continue
        let baseHidden = committedView?.baseHidden
        if (!baseHidden) {
          if (remote) { try { baseHidden = remote.geometry(sheetId).baseHidden } catch { continue } }
          else baseHidden = sheetBaseHidden(dataSheet)
        }
        sparklineViews.set(dataSheet.name.toLowerCase(), {
          order: committedView?.order ?? input.order ?? createIdentityOrder(),
          visibility,
          baseHidden,
        })
      }
    }
    return {
      sheet: entry.sheet, geometry: entry.geometry, ...(sparklineViews ? { sparklineViews } : {}), identity, colors: palette.colors, ...(words ? { words } : {}), paletteKey: palette.key, origin: scroll.logicalOrigin, viewport, zoom: scroll.zoom, dpr,
      extent: { width: entry.metrics.cols.totalCss(), height: entry.metrics.rows.totalCss() },
      assets: frameAssets, ...(activeShaper ? { shaper: activeShaper } : {}), ...((cfRules && !residentBatch) || (hasRemoteCf && !currentRemotePaint?.scope && !currentRemotePaint?.empty) ? {cfPending:true} : {}), ...(hasRemoteCf ? {cfCoverage:currentRemotePaint?.coverage?.contains ?? (()=>false)} : scopedCf ? {cfCoverage:(box:LogicalCellBox)=>(residentCoverage??[]).some(b=>box.x>=b.x-1e-7&&box.y>=b.y-1e-7&&box.x+box.width<=b.x+b.width+1e-7&&box.y+box.height<=b.y+b.height+1e-7)} : {}), layoutCache: entry.layoutCache, layoutAdmission, layoutHost: layoutHost(entry.sheet), merges: entry.merges, ...(mark ? { watermark: mark } : {}),
      structureGen: entry.structureGen,
      ...(scroll.frozen ? { frozen: scroll.frozen } : {}),
      // Row-cache proof gates worker requests: tiles the cache already proves
      // paint from the main-thread planner with no worker wait and no worker
      // command; worker plans are only for unknown or oversized tiles, and the
      // row reads `pending` requests keep blank cells known (S13.3).
      // While the sheet has view-only session sizes the main-thread planner is
      // authoritative: worker plans are laid out in the workbook geometry (§5.6).
      ...(workerPlans && remote ? { plan: tilePlanSource({ store: remote.store(activeSheetId), metrics: entry.metrics, scale: scroll.zoom * dpr, identity, extent: { width: entry.metrics.cols.totalCss(), height: entry.metrics.rows.totalCss() }, plans: workerPlans, resized: !sizesOf(activeSheetId).empty }) } : {}),
      ...(remote ? { pending: (box: LogicalCellBox, visible: boolean) => remote.store(activeSheetId).pendingIn(entry.metrics, box, scroll.zoom * dpr, !visible) } : {}),
    }
  }
  // Viewer-owned main pools (layout/merge caches, controls caches, owned DOM),
  // re-measured after every present and render; the row cache, view buffers,
  // replies and copy sessions charge themselves where they allocate.
  const chargeMain = () => {
    let layout = 0, merges = 0
    for (const sheetEntry of entries.values()) { layout += sheetEntry.layoutCache.stats.bytes; if (!sheetEntry.merges.budgetOwned) merges += sheetEntry.merges.bytes }
    let sized = 0
    for (const sizes of sheetSizes.values()) sized += sizes.bytes
    const updates: Array<[MainPool, string, number]> = [
      ['layout', 'caches', layout], ['merges', 'caches', merges], ['layout', 'resize-sizes', sized],
      // Every element the viewer renders (its toolbar, navigation, headers and
      // status as well as the pane), each with its React fiber and props.
      ['dom', 'grid', heldDomBytes(domClassBytes(domClassCounts(rootRef.current ?? paneRef.current)))],
      ['canvasText', 'tiles', rendererRef.current?.textCacheBytes() ?? 0],
    ]
    if (domReservation.current) { domReservation.current = 0; updates.push(['dom', 'resize-reservation', 0]) }
    // Releases before growth: a re-measure never passes through a transient
    // peak above what it settles at (§12.4 hard limit).
    updates.sort((x, y) => (x[2] - mainLedger.ownerBytes(x[0], x[1])) - (y[2] - mainLedger.ownerBytes(y[0], y[1])))
    for (const [pool, owner, bytes] of updates) mainLedger.set(pool, owner, bytes)
  }
  useEffect(() => { chargeMain() })
  // Purely observational: it never creates or resizes the pool.
  const report = () => {
    chargeMain()
    const renderer = rendererRef.current
    if (!props.onFrame || !scroll || !renderer) return
    const stats = renderer.stats
    props.onFrame({
      basePaints: stats.basePaints, tileHits: stats.tileHits, prefetched: stats.prefetched, refused: stats.refused,
      overlayPaints: overlayPaints.current, lastRequests: stats.lastRequests.map(request => ({ ...request.box })),
      tiles: renderer.cache.stats(), bitmapBytes: renderer.bitmapBytes(), peakBitmapBytes: stats.peakBitmapBytes,
      budgetBytes: renderer.budgetBytes, frameRecords: stats.frameRecords, frameGridlines: stats.frameGridlines, prefetchRecords: stats.prefetchRecords, maxTileRecords: stats.maxTileRecords, pendingTiles: stats.pendingTiles, activeSheetId, zoom: scroll.zoom, identity,
    })
  }

  // Base layer: keyed by owner/position/zoom/DPR/pane only; overlay changes never re-run it.
  useLayoutEffect(() => {
    const canvas = baseRef.current, frame = frameOf()
    if (!canvas || !frame || admittedDpr === null) return
    // Tile planning lifecycle runs here, post-commit: frameOf itself only
    // describes the frame, so a render that never commits cannot cancel
    // requests for frames that do.
    measure.trim()
    if (scroll) {
      // Pinned strips paint from origin 0 on their axis: their plans stay alive,
      // but only the visible regions themselves (never their enclosing hull).
      workerPlans?.beginFrame(identity, { box: { ...scroll.logicalOrigin, width: viewport.width / scroll.zoom, height: viewport.height / scroll.zoom }, zoom: scroll.zoom, deviceScale: dpr }, paneLogicalBoxes(scroll.frozen, scroll.logicalOrigin, scroll.zoom, viewport), entry?.resizeGen ?? 0)
    }
    // A worker sparkline generation is paintable only after its lazy painter
    // has joined that generation's asset lease. Keep host invalidations queued
    // until then; otherwise an unavailable-painter tile would be cached blank.
    const sparklineAssetsReady = !hasActiveWorkerSparklines || assets?.sparklineGen === (activeSparklines?.gen ?? 0)
    // A stream frame needs no local assets, only the sheet's layout (no tile is requested before it is complete).
    const waiting = stream ? stream.loadState(activeSheetId).completeness !== 'complete' : !assets || assets.sheetId !== activeSheetId || !sparklineAssetsReady
    if (waiting) {
      // The active sheet's lease is pending: present a declared loading state, never
      // another sheet's (or an unleased) raster. The pool is re-admitted for the
      // current surfaces (releasing tiles that no longer fit) before any sizing.
      rendererFor()
      sizeCanvas(canvas, device.width, device.height)
      const ctx = canvas.getContext('2d')
      if (!ctx) return
      ctx.setTransform(1, 0, 0, 1, 0, 0)
      ctx.fillStyle = '#ffffff'
      ctx.fillRect(0, 0, canvas.width, canvas.height)
      ctx.setTransform(dpr, 0, 0, dpr, 0, 0)
      ctx.fillStyle = palette.colors['pending-text'] ?? '#666666'
      ctx.font = '12px sans-serif'
      paintNoticeText(ctx, t('sheet.loadingCells'), 8, 20, viewport.width, words !== undefined)
      return
    }
    // The pool (and its admission) exists before the pane surface is sized.
    const renderer = rendererFor()
    const changedSparkHosts = remote?.takeSparklineChanges(activeSheetId) ?? []
    if (changedSparkHosts.length && entry) {
      // Resolve paged merge extents once per changed host, outside the per-tile
      // predicate; shell sheet.mergeRanges is empty on the worker path.
      const changedBoxes = changedSparkHosts.map(host => {
        const merge = entry.geometry.merges.query({ r0: host.row, r1: host.row, c0: host.col, c1: host.col }, { limit: 1 }).items[0]
        const anchored = merge?.minRow === host.row && merge.minCol === host.col ? merge : undefined
        const r0 = anchored?.minRow ?? host.row, r1 = anchored?.maxRow ?? host.row
        const c0 = anchored?.minCol ?? host.col, c1 = anchored?.maxCol ?? host.col
        if (r1 - r0 > 10_000) return null
        const x0 = Math.min(entry.metrics.cols.start(c0), entry.metrics.cols.start(c1))
        const x1 = Math.max(entry.metrics.cols.start(c0) + entry.metrics.cols.size(c0), entry.metrics.cols.start(c1) + entry.metrics.cols.size(c1))
        const visibleRows: Array<{ top: number; bottom: number }> = []
        for (let sourceRow = r0; sourceRow <= r1; sourceRow++) {
          const slot = entry.metrics.order.sourceToDisplay(sourceRow)
          const top = entry.metrics.rows.start(slot), bottom = top + entry.metrics.rows.size(slot)
          if (bottom > top) visibleRows.push({ top, bottom })
        }
        return sparklineInvalidationBox(x0, x1, visibleRows, r1 - r0)
      })
      renderer.cache.invalidate(key => {
        if (key.identity.sheetId !== activeSheetId) return false
        const tile = tileLogicalBox(key.col, key.row, key.zoom, key.dpr)
        return changedBoxes.some(box => box === null || (box !== undefined && tile.x < box.x + box.width && box.x < tile.x + tile.width && tile.y < box.y + box.height && box.y < tile.y + tile.height))
      })
    }
    if (sparklineViewKeyRef.current !== sparklineViewKey) {
      renderer.cache.invalidate(key => key.identity.sheetId === activeSheetId)
      sparklineViewKeyRef.current = sparklineViewKey
    }
    const seenGen = structureGens.get(activeSheetId)
    if (seenGen !== undefined && seenGen !== frame.structureGen) renderer.cache.invalidate(key => key.identity.sheetId === activeSheetId)
    // A new asset lease for the same sheet (a worker sheet's drawings arrived, a pivot's charts were replaced) may paint
    // what an older one could not (the lazy chart painter, pictures): tiles painted under the older lease are stale.
    const drawingGen = entry?.drawingGen ?? 0, paintedGen = paintedDrawingGens.get(activeSheetId)
    if (paintedGen !== undefined && paintedGen !== drawingGen) renderer.cache.invalidate(key => key.identity.sheetId === activeSheetId)
    paintedDrawingGens.set(activeSheetId, drawingGen)
    const leased = presentedLease.current
    // A stream's tiles never read the local asset lease (the shell document's), so a new lease leaves them valid.
    if (!stream && assets && leased && leased.sheetId === activeSheetId && leased.lease !== assets.lease) renderer.cache.invalidate(key => key.identity.sheetId === activeSheetId)
    // A CF generation change that keeps the asset lease (clock rollover, text generation) keeps the tile identity too,
    // and CF paint reaches beyond a rule's own cells (merged surfaces, overflowing text, sorted display rows), so the
    // whole sheet's tiles repaint. Lease-replacing paths already invalidate the sheet above.
    if (paintedCf.current !== cfLiveKey) renderer.cache.invalidate(key => key.identity.sheetId === activeSheetId)
    paintedCf.current = cfLiveKey
    if (assets) presentedLease.current = { sheetId: activeSheetId, lease: assets.lease }
    structureGens.set(activeSheetId, frame.structureGen ?? 0)
    sizeCanvas(canvas, device.width, device.height)
    const ctx = canvas.getContext('2d')
    if (!ctx) return
    const presented = renderer.present(ctx, frame)
    biasRef.current = presented.bias
    overflowNoticeRef.current = presented.resourceNotice ?? ''
    setOverflowNotice(overflowNoticeRef.current)
    report()
    // Bounded adjacent prefetch after the visible frame is up, in slices of at
    // most PREFETCH_SLICE_MS so a costly ring never blocks a frame; the batch
    // (and its single detail budget) resumes until done or superseded.
    const batch = renderer.beginPrefetch(frame)
    let timer: ReturnType<typeof setTimeout>
    const step = () => {
      const until = performance.now() + PREFETCH_SLICE_MS
      const done = renderer.prefetchSlice(batch, () => performance.now() >= until)
      report()
      if (!done) timer = setTimeout(step, 0)
    }
    timer = setTimeout(step, 0)
    return () => clearTimeout(timer)
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [identityKey, ownerKey, sparklineViewKey, activeSparklines?.gen, scroll, viewport, dpr, assets, viewportCf, cfViewportKey, cfTextKey, liveCfScope, remotePaintState, cfLiveKey, surfaceBytes, profile, mark, palette.key, loadTick, entry?.structureGen, entry?.resizeGen, streamTick, tilePalette, wordsKey, textSource?.over])
  // A restored 2D context starts blank, and the cached tile canvases may have
  // been lost with it: drop the tiles and repaint both layers at once.
  const surfacesMounted = Boolean(entry && scroll)
  useEffect(() => {
    const surfaces = [baseRef.current, overlayRef.current].filter((canvas): canvas is HTMLCanvasElement => canvas !== null)
    const restored = () => { rendererRef.current?.cache.invalidate(() => true); setLoadTick(tick => tick + 1) }
    for (const canvas of surfaces) canvas.addEventListener('contextrestored', restored)
    return () => { for (const canvas of surfaces) canvas.removeEventListener('contextrestored', restored) }
  }, [surfacesMounted])

  // ---- find (workbook-wide, bounded pages) ----
  const [query, setQuery] = useState('')
  const [page, setPage] = useState<FindPublication | null>(null)
  const [activeHit, setActiveHit] = useState(-1)
  const [searching, setSearching] = useState(false)
  // The find generation (searchGen) whose search last published a page or failed: the controller's "settled".
  const [settledGeneration, setSettledGeneration] = useState(-1)
  const [announcement, announce] = useState<SheetNotice | null>(null)
  const queried = statusQueryNotice(remote, typeof announcement === 'string' ? undefined : announcement?.id)
  const [inspection, setInspection] = useState<HiddenCellInspection | undefined>(undefined)
  const inspectHidden = (sheetId: string, target: SourceCell, hiddenReason: HiddenCellInspection['hiddenReason']) =>
    setInspection({ target, hiddenReason, source: source.store(sheetId) })
  const inputRef = useRef<HTMLInputElement | null>(null)
  // Stage 4b (F15): the pages of a stream find whose answer was truncated, by their hits array (FindController
  // publishes the session's page hits as they are).
  const truncatedHits = useRef(new WeakSet<readonly FindHit[]>()).current
  const finder = useMemo(() => new FindController({ currentOwner: () => ownerRef.current(),
    ...(remote ? { createSession: (input, query, options) => remote.findSession(input.owner, query, options) } : streamText ? {
      // No local text index on a stream (parent §8.3): the server's `sheet-find` answers, positions only.
      createSession: (input, query, options) => {
        const session = streamText.findSession(input.owner, query, options)
        return { close: () => session.close(), nextPage: async () => {
          const page = await session.nextPage()
          if (page.truncated) truncatedHits.add(page.hits)
          return page
        } }
      },
    } : {}),
  }), [remote, streamText])
  useEffect(() => () => finder.dispose(), [finder])
  const cellAt = (sheetEntry: SheetEntry, at: SourceCell): XlsxCell | undefined => sheetEntry.geometry.cellsOf(at.row)?.find(cell => cell.col === at.col)
  const styleForCell = (sheetEntry: SheetEntry, cell: Pick<XlsxCell, 'row' | 'col' | 'styleIndex'> & { style?: XlsxCell['style'] }): import('../../xlsx/types').XlsxCellStyle | undefined => {
    const own = remote ? remote.styleOf(cell.styleIndex) : cell.style
    return sheetEntry.sheet.regionStyles?.styleAt(cell.row, cell.col, own, 'screen') ?? own
  }
  const findInput = (): FindInput => ({
    owner: ownerOf(),
    sheets: shared ? [] : sheetIds.map(sheetId => {
      const sheetEntry = entryFor(sheetId)
      return {
        sheetId, store: withUnavailableFormulas(source.store(sheetId)), identity: identityOf(sheetId), order: sheetEntry.view.order, visibility: sheetEntry.view.visibility,
        // Authored-hidden (zero-width) columns are outside the visible search domain (§11.4).
        isColumnVisible: (col: number) => sheetEntry.metrics.cols.size(col) > 0,
      }
    }),
  })
  // The arguments of the current search, so a backward/wrapping step can restart it.
  const runArgs = useRef<{ input: FindInput; query: string; options: FindOptions } | null>(null)
  useEffect(() => {
    // Only an empty query cancels: whitespace is a literal search (core/search parity).
    if (query.length === 0) { finder.cancel(); runArgs.current = null; setPage(null); setActiveHit(-1); setSearching(false); return }
    let cancelled = false, run: Promise<FindPublication | null> | undefined, searched: Array<() => void> = []
    const generation = searchGen.current
    setSearching(true)
    const start = () => {
      const input = findInput()
      const byId = new Map(shared ? [] : sheetIds.map(id => [id, entryFor(id)]))
      const options: FindOptions = {
        formatBudget: mainFormatBudget(mainLedger, MAIN_THREAD_BUDGETS[budgetProfile]),
        // The same canonical display text the cell paints (authored formats, semantics,
        // and the prepared current-generation CF effective format when in scope).
        textOf: (cell, sheetId, allocation, scope) => {
          const sheetEntry = byId.get(sheetId)
          if (!sheetEntry) return String(cell.value ?? '')
          const styled = cellAt(sheetEntry, cell)
          // The style paint and copy use: a styled table or pivot region resolved over the cell's own.
          const base = styleForCell(sheetEntry, { row: cell.row, col: cell.col, styleIndex: cell.styleIndex, style: styled?.style })
          const style = scope?.effectiveStyle(cell.row, cell.col, base) ?? base
          return cellDisplayText(sheetEntry.sheet, { value: (styled ?? cell).value, style }, allocation)
        },
        // Resident batches prepare their own scope; the worker prepares its own.
        prepareScope: shared ? undefined : (sheetId, rects, batchSignal) => {
          const sheetEntry = byId.get(sheetId)
          if (!sheetEntry) return Promise.resolve(undefined)
          return prepareResidentScope(sheetEntry.sheet, rects, batchSignal, mainFormatBudget(mainLedger, MAIN_THREAD_BUDGETS[budgetProfile]))
        },
      }
      runArgs.current = { input, query, options }
      // A resident search reads every sheet's order and mask across awaits: its
      // run holds those entries until it is replaced and has settled (§12.4).
      searched = [...byId.values()].map(sheetEntry => holds.extra(sheetEntry))
      run = finder.run(input, { text: query, caseSensitive: false }, options)
      void run.then(published => {
        if (cancelled) return
        pageRef.current = published
        activeRef.current = published && published.hits.length ? 0 : -1
        setPage(published)
        setActiveHit(activeRef.current)
        setSearching(false)
        setSettledGeneration(generation)
      }).catch(error => {
        if (cancelled) return
        setSearching(false)
        setSettledGeneration(generation)
        pageRef.current = null
        activeRef.current = -1
        setPage(null)
        setActiveHit(-1)
        const notice = (streamText ? streamFailure(error) : undefined) ?? errorNotice(error, 'sheet.findFailed')
        setFindFailure({ generation: searchGen.current, notice })
        announce(notice)
      })
    }
    // P12a: a stream's query is sent once typing has rested; a newer one supersedes it.
    const timer = streamText ? setTimeout(start, STREAM_FIND_SETTLE_MS) : undefined
    if (!streamText) start()
    return () => { cancelled = true; clearTimeout(timer); if (run) void run.catch(() => {}).finally(() => { for (const release of searched) release() }) }
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [query, ownerKey])
  // A finished page over sheets that were still importing says so instead of
  // pretending completeness ("some sheets still loading"). Re-run it once its
  // listed sheets complete, so the results catch up with the import (NIT-1).
  // Sheet IDs are arbitrary strings: the key is a lossless JSON array.
  const incompleteKey = page && page.complete && page.incomplete.length ? JSON.stringify([...page.incomplete].sort()) : ''
  const refreshAttempt = useRef<{ args: object; key: string } | null>(null)
  useEffect(() => {
    if (!remote || !incompleteKey || !runArgs.current) return
    const args = runArgs.current
    const listed = JSON.parse(incompleteKey) as string[]
    // Cleared on cleanup (unmount, a new page or owner): a refresh that settles
    // later publishes nothing, and one still running is cancelled.
    let live = true, refreshing = false
    const check = () => {
      if (!live || runArgs.current !== args || finder.running) return
      const done = listed.filter(sheetId => remote.loadState(sheetId).completeness === 'complete')
      if (!done.length) return
      const key = JSON.stringify([listed, done])
      if (refreshAttempt.current?.args === args && refreshAttempt.current.key === key) return
      refreshAttempt.current = { args, key }
      refreshing = true
      setSearching(true)
      const input = findInput()
      void finder.run(input, { text: args.query, caseSensitive: false }, args.options).then(published => {
        refreshing = false
        // Unmounted, superseded, or a newer search (or a cleared query) owns the results now.
        if (!live || runArgs.current !== args) return
        pageRef.current = published
        activeRef.current = published && published.hits.length ? 0 : -1
        setPage(published)
        setActiveHit(activeRef.current)
        setSearching(false)
      }).catch(error => {
        refreshing = false
        if (!live || runArgs.current !== args) return
        setSearching(false)
        const notice = errorNotice(error, 'sheet.findFailed')
        setFindFailure({ generation: searchGen.current, notice })
        announce(notice)
      })
    }
    // The import may already have finished before this page was published.
    const unsubscribe = remote.subscribe(check)
    check()
    return () => {
      live = false
      unsubscribe()
      // Only the refresh this effect started, and only while it still owns the search.
      if (refreshing && runArgs.current === args) finder.cancel()
    }
    // Re-bound to every published page and query: a new search with the same
    // incomplete-sheet list must be refreshed with ITS arguments, and a page
    // published after its sheets completed is checked at once.
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [remote, incompleteKey, ownerKey, query, page])
  const pageOffset = page ? page.pageIndex * FIND_PAGE_HITS : 0
  const matchCount = page ? page.totalKnown ?? pageOffset + page.hits.length : 0
  // Partial results present a lower bound, never a final-looking count (§10.4).
  // A total learned by an earlier complete traversal of the same run stays final.
  const knownTotal = useRef<{ key: string; total: number } | null>(null)
  if (page?.complete && page.totalKnown !== undefined) knownTotal.current = { key: page.key, total: page.totalKnown }
  const learned = page && knownTotal.current?.key === page.key ? knownTotal.current.total : undefined
  const countLabel = page && !page.complete ? (learned !== undefined ? String(learned) : `${pageOffset + page.hits.length}+`) : undefined
  // Navigation is serialized: each step starts from the position the previous
  // step committed (refs, not render closures), and a step whose search was
  // replaced meanwhile publishes nothing (§10.1).
  const pageRef = useRef(page), activeRef = useRef(activeHit), searchGen = useRef(0), navQueue = useRef<Promise<void>>(Promise.resolve())
  pageRef.current = page
  activeRef.current = activeHit
  useLayoutEffect(() => { searchGen.current++; setFindFailure(null) }, [query, ownerKey])
  // A paging failure of the CURRENT search (e.g. FindError resource-limit) is shown
  // with the results; the queue stays usable for later steps (§§10.4, 11.4).
  const [findFailure, setFindFailure] = useState<{ generation: number; notice: SheetNotice } | null>(null)
  const stopped = findFailure?.generation === searchGen.current ? findFailure.notice : undefined
  // The status line already says why when the source's own notice is the same one.
  const saidAlready = stopped && remote?.queryNotice ? messageNotice(remote.queryNotice).id === stopped.id : false
  const searchFailureIn = (words: T<typeof sheetText>) => !stopped ? undefined : saidAlready ? words('sheet.findStopped') : words('sheet.findStoppedWhy', { why: stopped.line(words) })
  const searchFailure = searchFailureIn(t)
  const searchNote = [page ? findNote(t, page) : undefined, searchFailure].filter(Boolean).join('; ') || undefined
  /** Bring page `target` (or the last page) in, one bounded page at a time: forward
   * pulls continue the run; anything earlier restarts it from page 0. */
  const loadPage = async (from: FindPublication, target: number | 'last'): Promise<FindPublication | null> => {
    let current: FindPublication | null = from
    const done = (candidate: FindPublication | null) => !candidate || (target === 'last' ? candidate.complete : candidate.pageIndex === target)
    if (done(current)) return current
    if (!current || (target !== 'last' && current.pageIndex > target) || !finder.running) {
      const args = runArgs.current
      if (!args) return null
      current = await finder.run(args.input, { text: args.query, caseSensitive: false }, args.options)
    }
    while (current && !done(current) && finder.running) current = await finder.next()
    return current
  }
  const step = async (direction: 1 | -1, generation: number) => {
    const current = pageRef.current, active = activeRef.current
    if (!current || !current.hits.length) return
    const next = active + direction
    if (next >= 0 && next < current.hits.length) { activeRef.current = next; setActiveHit(next); return }
    let target: FindPublication | null
    if (direction > 0) target = current.complete ? await loadPage(current, 0) : await loadPage(current, current.pageIndex + 1)
    else target = current.pageIndex > 0 ? await loadPage(current, current.pageIndex - 1) : await loadPage(current, 'last')
    if (generation !== searchGen.current || !target || !target.hits.length) return
    const index = direction > 0 ? 0 : target.hits.length - 1
    pageRef.current = target
    activeRef.current = index
    setPage(target)
    setActiveHit(index)
  }
  const stepHit = (direction: 1 | -1) => {
    // Ownership is captured when the step is ENQUEUED: a step queued for a search
    // that has since been replaced is dropped before it runs.
    const generation = searchGen.current
    const run = navQueue.current.then(async () => {
      if (generation !== searchGen.current) return
      try {
        setFindFailure(null)
        await step(direction, generation)
      } catch (error) {
        if (generation !== searchGen.current) return
        setFindFailure({ generation, notice: errorNotice(error, 'sheet.findPageFailed') })
      }
    })
    navQueue.current = run
    return run
  }
  /** The `onSelection` seam: called after each committed selection change. */
  const selectionCommitted = (sheetId: string) => props.onSelection?.(sheetId, session.get(sheetId).selection)
  // The query last asked for (committed or not) and how many edits asked for one: the controller's query revision.
  const typed = useRef({ text: '', rev: 0 })
  /** The find bar's input: steps queued for the old query are dropped at once. */
  const typeQuery = (text: string) => { searchGen.current++; typed.current = { text, rev: typed.current.rev + 1 }; setQuery(text) }
  const goToHit = (hit: FindHit) => {
    if (!sheetIds.includes(hit.sheetId)) return
    cancelCopy()
    // P15: a stream hit in a filtered-out row is said, never inspected (the client holds no cell to show).
    if (stream && (hit as StreamFindHit).hidden === 'filter') {
      setInspection(undefined)
      session.activate(hit.sheetId)
      setActiveSheetId(hit.sheetId)
      announce(plain('sheet.streamFilterHidden'))
      rerender()
      return
    }
    const sheetEntry = entryFor(hit.sheetId)
    if (!windows.has(hit.sheetId)) windowFor(hit.sheetId, sheetEntry)
    let result = navigateToHit({ session, windows, viewport, frozen: sheetId => entries.get(sheetId)?.frozen }, hit)
    if (result.kind === 'visible') {
      const nextGutter = gutterOf(sheetEntry, result.window)
      if (nextGutter !== gutter) result = navigateToHit({ session, windows, viewport: viewportOf(nextGutter), frozen: sheetId => entries.get(sheetId)?.frozen }, hit)
    }
    if (result.kind === 'needs-projection') return
    // A stream has no cell to inspect (its store rejects every read).
    if (result.kind === 'hidden' && !stream) inspectHidden(hit.sheetId, hit.source, result.hiddenReason)
    else setInspection(undefined)
    session.activate(hit.sheetId)
    setActiveSheetId(hit.sheetId)
    announce(result.kind === 'hidden' && streamText ? plain('sheet.streamHiddenCells') : selectionNotice(result.announcement))
    selectionCommitted(hit.sheetId)
    rerender()
  }
  useEffect(() => {
    const hit = page?.hits[activeHit]
    if (hit) goToHit(hit)
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [page, activeHit])

  // ---- atomic control transport and copy ownership ----
  const current = useRef({ entryFor, identityOf, activeSheetId, allowCopy, allowPrint })
  current.current = { entryFor, identityOf, activeSheetId, allowCopy, allowPrint }
  const snapshot = (sheetId: string): ControlSnapshot => {
    const e = current.current.entryFor(sheetId), body = e.body
    return { owner: current.current.identityOf(current.current.activeSheetId), filter: e.view.filter, sort: e.view.sort, records: { ...recordCounts(e.metrics, body), completeness: 'complete' } }
  }
  // Only the active sheet keeps a worker row cache (§12.4).
  // A stream fetches the sheet's layout here (once per activation); it never rejects (failures show through loadState).
  useEffect(() => { void shared?.activate(activeSheetId) }, [shared, activeSheetId])
  const [controls, setControls] = useState<ViewerControls | null>(null)
  const controlsReady = useRef<Promise<ViewerControls> | null>(null)
  const controlPorts = useRef(new Map<string, ViewerControls>()).current
  const controlResources = useRef<ViewerControlResources | null>(null)
  useEffect(() => {
    const reused = controlPorts.get(activeSheetId)
    setControls(reused ?? null)
    if (reused) {
      controlPorts.delete(activeSheetId); controlPorts.set(activeSheetId, reused)
      controlsReady.current = Promise.resolve(reused)
      return
    }
    const abort = new AbortController()
    const sheetId = activeSheetId
    const view = () => ({ ...current.current.entryFor(sheetId).view, selection: session.get(sheetId).selection })
    // Stage 4c (P16): a `sheetSort` stream's controls are the server's (its view is adopted from the server's order);
    // nothing local is indexed or staged.
    const ready = stream?.sortOps ? Promise.resolve(streamControls({ stream, sheetId, snapshot: () => snapshot(sheetId), view,
      publish: () => { cancelCopy(); current.current.entryFor(sheetId); rerender(); return snapshot(sheetId) } }))
      : viewerControls({ doc, source, resources: controlResources.current ??= createViewerControlResources(budgetProfile, undefined, mainLedger), sheetId, ledger: mainLedger, snapshot: () => snapshot(sheetId),
      view,
      publish: draft => {
        cancelCopy()
        // A worker-owned view was already adopted from the worker's delta.
        if (!shared) localViews.set(sheetId, { revision: current.current.identityOf(sheetId).viewGen + 1, ...draft })
        current.current.entryFor(sheetId)
        rerender()
        return snapshot(sheetId)
      },
      ...(remote ? { styleOf: (index: number) => remote.styleOf(index) } : {}),
      // A stream's sort and filter reject stream-no-cell-data until 4c (sheet-sort / sheet-filter).
      ...(shared ? { remote: {
        sort: (spec, signal, progress) => shared.sort(shared.identity(sheetId), spec, signal, progress),
        filter: (spec, keySets, signal, progress) => shared.filter(shared.identity(sheetId), spec, keySets, signal, progress),
      } } : {}),
    }, abort.signal)
    controlsReady.current = ready
    void ready.then(port => {
      if (abort.signal.aborted) { port.dispose(); return }
      controlPorts.set(activeSheetId, port)
      // Retain the active port and one recent sheet, not a full index per visit.
      while (controlPorts.size > 2) {
        const oldest = controlPorts.keys().next().value!
        controlPorts.get(oldest)!.dispose(); controlPorts.delete(oldest)
      }
      setControls(port)
    })
      .catch(error => { if (!abort.signal.aborted) announce(errorNotice(error, 'sheet.controlsFailed')) })
    return () => abort.abort()
  }, [activeSheetId, source])
  useEffect(() => () => { for (const port of controlPorts.values()) port.dispose(); controlPorts.clear(); controlResources.current?.dispose(); controlResources.current = null }, [])
  const [popup, setPopup] = useState<{ kind: 'filter' | 'sort'; col: number; invoker: HTMLElement } | { kind: 'pivot'; request: PivotUi.PivotMenuRequest; invoker: HTMLElement } | null>(null)
  const closePopup = () => setPopup(null)

  // ---- pivot controls (Task 28): a lazy chunk with the client, the button layer and the menus ----
  const [pivotUi, setPivotUi] = useState<typeof PivotUi | null>(null)
  // A paged shell's pivots arrive with the worker's display parts: the active sheet's entry says so.
  const wantsPivotUi = hasPivots || Boolean(entry?.sheet.pivotTables?.length || activeSlicerDrawings.length || activeTimelineDrawings.length)
  useEffect(() => {
    if (!wantsPivotUi) return
    let live = true
    import('./pivot/PivotButtonLayer').then(module => { if (live) setPivotUi(module) }, () => { /* buttons stay painted, display only */ })
    return () => { live = false }
  }, [wantsPivotUi])
  /** Each sheet's committed composite overlay, by lower-cased sheet name, as installed now (every pivot of the sheet). */
  const overlaysByName = () => {
    const out = new Map<string, ValueOverlay>()
    doc.sheets.forEach((owner, index) => { const id = sheetIds[index], overlay = id === undefined ? undefined : pivotOverlays.get(id); if (overlay) out.set(owner.name.toLocaleLowerCase(), overlay) })
    return out
  }
  const overlayValue = (cell: NonNullable<ReturnType<ValueOverlay['cell']>>) => cell.valueIsError ? formulaError(String(cell.value) as Parameters<typeof formulaError>[0]) : cell.value
  /** Task 31 resident dependents of one pivot commit (Ruling S3-AF). A change recomputes the readers of the pivot's
   * saved and shown areas against every pivot's live layout. A reset does the same with this pivot's overlay gone (its
   * cells are the sheet's own again; its saved layout answers GETPIVOTDATA) while the other pivots stay live: only
   * the charts and stale marks this pivot caused go, and no other pivot's in-flight work is dropped. When every pivot
   * is back to its saved view, the document-wide restore runs instead. */
  const installDependents = (commit: PivotUi.PivotCommit, sheet: XlsxSheet, layout: NonNullable<PivotUi.PivotCommit['layout']>, cache: NonNullable<PivotUi.PivotCommit['cache']>, changedRects: NonNullable<PivotUi.PivotCommit['changedRects']>) => {
    const contextKey = `${commit.sheetId}:${commit.pivot}`
    const generation = (pivotFormulaGens.get(contextKey) ?? 0) + 1
    pivotFormulaGens.set(contextKey, generation)
    if (commit.reset && commit.allSaved) { restoreAllDependents(); return }
    pivotFormulaContexts.set(contextKey, { sheet: sheet.name, def: commit.def, cache, layout, layoutCells: new Map(layout.cells.map(cell => [`${cell.row}:${cell.col}`, cell])), date1904: commit.date1904 ?? false, rects: changedRects, ...(commit.reset ? { saved: true as const } : {}) })
    if (commit.reset) releaseDependentsOf(contextKey)
    // A superseded commit's rectangles stay owed until a recompute of this pivot runs: one canonical set, without
    // duplicates or contained rectangles, so repeated over-budget retries stay bounded (codex r5 finding 1).
    const rects = mergeOwedRects(pendingDependentRects.get(contextKey) ?? [], changedRects)
    pendingDependentRects.set(contextKey, rects)
    const changed = rects.map(rect => ({ sheetId: commit.sheetId, rect: { minRow: rect.r0, minCol: rect.c0, maxRow: rect.r1, maxCol: rect.c1 } }))
    const lifecycle = pivotLifecycle.current
    const current = () => lifecycle === pivotLifecycle.current && pivotFormulaGens.get(contextKey) === generation
    // The viewer's pivot chunk is already loaded here; keep formula support out
    // of the eager graph by resolving its adapter from a lazy import.
    void import('../../xlsx/pivots/session/getpivotdata').then(({ getPivotData }) => {
      if (!current()) return
      pendingDependentRects.delete(contextKey)
      // The pivots as they are when this runs (a later commit of another pivot included).
      const contexts = [...pivotFormulaContexts.values()], live = contexts.filter(context => !context.saved), overlays = overlaysByName()
      const overlayEntries = live.flatMap(context => context.layout.cells.map(cell => ({ sheetName: context.sheet, col: cell.col, row: cell.row, value: cell.value.kind === 'error' ? formulaError(cell.value.value as Parameters<typeof formulaError>[0]) : cell.value.kind === 'empty' ? null : cell.value.value })))
      const result = recomputeDependents(doc, changed, {
        getPivotData: (args, evaluate, currentSheet, markStale) => getPivotData(contexts, args, evaluate, currentSheet, markStale),
        overlayEntries,
        readCellValue: (name, col, row) => {
          const lower = name.toLocaleLowerCase()
          // The sheet's composite overlay, sheet-scoped: never a same-coordinate cell of another worksheet (R2-1).
          const shown = overlays.get(lower)?.cell(row, col)
          if (shown !== undefined) return shown === null ? null : overlayValue(shown)
          for (const context of live) {
            if (context.sheet.toLocaleLowerCase() !== lower) continue
            const cell = context.layoutCells.get(`${row}:${col}`)
            if (!cell) {
              if (context.rects.some(rect => row >= rect.r0 && row <= rect.r1 && col >= rect.c0 && col <= rect.c1)) return null
              continue
            }
            if (cell.value.kind === 'empty') return null
            if (cell.value.kind === 'error') return formulaError(cell.value.value as Parameters<typeof formulaError>[0])
            return cell.value.value
          }
          return undefined
        },
      })
      // Over the budget nothing ran: the rectangles stay owed to this pivot's next recompute. Nothing was owed meanwhile
      // (the recompute is synchronous after the delete above), so this is the same canonical set, not a copy appended.
      if (result.overBudget) pendingDependentRects.set(contextKey, mergeOwedRects(pendingDependentRects.get(contextKey) ?? [], rects))
      const sheetOf = (key: string) => {
        const bang = key.lastIndexOf('!')
        return doc.sheets.findIndex(candidate => candidate.name.toLocaleLowerCase() === key.slice(0, bang))
      }
      let marksChanged = false
      // A recompute within budget ran every reader it covered against every live pivot: whichever pivot's over-budget
      // commit marked those readers out of date, they are current now (codex r5 finding 2). Readers it did not cover
      // keep their marks.
      if (!result.overBudget) for (const [owner, marks] of dependentStaleMarks) {
        for (const key of result.readers) if (marks.outdated.delete(key)) marksChanged = true
        if (!marks.unsupported.size && !marks.outdated.size) dependentStaleMarks.delete(owner)
      }
      // Stale marks are this pivot's: a change adds them; a reset recomputes against saved cells, so only an
      // over-budget reset leaves readers out of date (an unsupported reader keeps its saved value, which is right now).
      if (result.stale.length && (result.overBudget || !commit.reset)) {
        const marks = dependentStaleMarks.get(contextKey) ?? { unsupported: new Map<string, number>(), outdated: new Map<string, number>() }
        for (const key of result.stale) {
          const index = sheetOf(key)
          if (index < 0) continue
          if (result.overBudget) marks.outdated.set(key, index); else marks.unsupported.set(key, index)
          marksChanged = true
        }
        if (marks.unsupported.size || marks.outdated.size) dependentStaleMarks.set(contextKey, marks)
      }
      if (marksChanged) publishDependentNotices()
      if (result.recomputed) for (const index of result.sheets) { const id = sheetIds[index]; if (id !== undefined) valuesChanged(id, result.spillSheets?.includes(index)) }
      if (result.charts.length) void import('../../charts/fill').then(({ fillChartRanges, refillChartModel }) => {
        if (!current()) return
        const wanted = new Set(result.charts), changedSheets = new Set<number>(), chartOverlays = overlaysByName()
        let chartIndex = 0
        const refill = (nodes: XlsxSheet['drawings'], sheetIndex: number) => {
          for (const node of nodes ?? []) {
            if (node.content?.kind === 'xlsxChart' && node.content.chart) {
              const owners = dependentChartOwners.get(node)
              // A reset refills only the charts another live pivot still feeds; the rest show their saved models.
              if (wanted.has(chartIndex) && (!commit.reset || owners?.size)) {
                const ownerSheet = doc.sheets[sheetIndex]!
                const sourceChart = node.content.chart
                const pendingChart = { ...sourceChart,
                  categoryPending: sourceChart.categoryRef ?? sourceChart.categoryPending,
                  groups: sourceChart.groups.map(group => ({ ...group, series: group.series.map(series => ({ ...series, pending: series.refs ?? series.pending })) })),
                }
                const refilled = refillChartModel(sourceChart, () => fillChartRanges(pendingChart, ownerSheet.name, (name, row, col, needsText) => {
                  const target = doc.sheets.find(candidate => candidate.name.toLocaleLowerCase() === name.toLocaleLowerCase())
                  const shown = chartOverlays.get(name.toLocaleLowerCase())?.cell(row, col)
                  if (shown === null) return { value: null }
                  const cell = target?.rows.find(entry => entry.index === row)?.cells.find(entry => entry.col === col)
                  if (shown && target) {
                    return overlayChartCell(target, row, col, shown.value, shown.valueIsError ? String(shown.value) : undefined, needsText)
                  }
                  if (!cell) return undefined
                  const style = cell.style
                  return { value: cell.value, ...(cell.valueIsError ? { error: String(cell.value) } : {}),
                    ...(style?.formatCode ? { formatCode: style.formatCode } : {}),
                    ...(needsText ? { text: cellDisplayText(target!, { value: cell.value, style }) } : {}) }
                }))
                rememberDependentChart(savedDependentCharts, node, sourceChart)
                if (!commit.reset) { if (owners) owners.add(contextKey); else dependentChartOwners.set(node, new Set([contextKey])) }
                mainLedger.chargeWhileReachable('drawings', [refilled], estimatePayloadBytes(refilled))
                node.content.chart = refilled
                changedSheets.add(sheetIndex)
              }
              chartIndex++
            }
            if (node.children?.length) refill(node.children, sheetIndex)
          }
        }
        doc.sheets.forEach((owner, index) => refill(owner.drawings, index))
        for (const index of changedSheets) { const id = sheetIds[index]; if (id !== undefined) dropTiles(id, null) }
        if (changedSheets.size) setResidentDrawingGen(generation => generation + 1)
        rerender()
      }).catch(() => announce(plain('sheet.pivotChartsSaved')))
      rerender()
    }).catch(() => announce(plain('sheet.pivotFormulasSaved')))
  }
  /** The rectangles pivot definitions cover (their locations), for the sheet-level formula notice. */
  const pivotRectsOf = (defs: readonly import('../../xlsx/pivots/model').PivotTableDefinition[]) => defs.flatMap(def => {
    const rect = parseA1Range(def.location.ref)
    return rect ? [{ minRow: rect.r0, maxRow: rect.r1, minCol: rect.c0, maxCol: rect.c1 }] : []
  })
  /** Whether any sheet of a resident saved-values-only workbook has a formula outside its pivots (computed once). */
  const cachedFormulaFlagRef = useRef<boolean | undefined>(undefined)
  const cachedFormulaFlag = () => cachedFormulaFlagRef.current ??= doc.sheets.some((candidate, index) => markPagedDependentsStale(new Set(), index, candidate, pivotRectsOf(candidate.pivotTables ?? [])).size > 0)
  /** The active paged sheet's pivot definitions as last shown, for the time its pivot display is being read again. */
  const heldPivots = useRef<{ remote: NonNullable<typeof remote>; sheetId: string; defs: NonNullable<XlsxSheet['pivotTables']> } | null>(null)
  const pivotDisplayPending = (sheetId: string) => {
    if (!remote?.layout(sheetId).hasPivotDisplay) return false
    const { state } = remote.pivotDisplay(sheetId)
    return state === 'waiting' || state === 'loading'
  }
  /** Installs a committed pivot change (spec §7.9): 1. the sheet's live definition; 2. its region styles rebuilt;
   * 3. the overlay on the source store (resident), which 4. bumps the store's valueGen (tiles, find, copy and the
   * geometry re-key); 5. the sheet's tiles dropped. The paged path's overlay is the worker's (Task 27). */
  const installPivot = (commit: PivotUi.PivotCommit) => {
    const sheet = doc.sheets[commit.sheetId], sheetId = sheetIds[commit.sheetId]
    if (sheetId === undefined) return
    // Paged: the workbook already published the worker's commit (merges, extent, valueGen, pivot display and charts).
    if (remote) {
      const defs = [...(sheet?.pivotTables ?? [])]
      defs[commit.pivot] = commit.def
      const held = heldPivots.current
      if (held?.remote === remote && held.sheetId === sheetId) heldPivots.current = { ...held, defs: held.defs.map((def, index) => index === commit.pivot ? commit.def : def) }
      if (sheet) setPagedDependentNoticeSheets(current => markPagedDependentsStale(current, commit.sheetId, sheet, pivotRectsOf(defs), remote.hasFormulaCellsOutsidePivots ?? false))
      // §7.8 (Task 29): autofit once the worker's new pivot display (its styles) has arrived; the old styles now.
      const shownEntry = entries.get(sheetId)
      if (pivotUi && commit.fit && shownEntry) (pendingPagedFits.current ??= pivotUi.pendingPivotFits(pivotFitMemory)).add(sheetId, { pivot: commit.pivot, fit: commit.fit, styleAt: pivotStyleAt(shownEntry.sheet.regionStyles), styleGen: shownEntry.regionStyleGen })
      cancelCopy(); dropTiles(sheetId, null); rerender(); return
    }
    if (!sheet?.pivotTables) return
    // §7.8 (Task 29): the cells and pivot styles shown before the change, read before they go.
    const beforeFit = pivotUi ? { def: sheet.pivotTables[commit.pivot]!, read: pivotShownReader(sheet, pivotOverlays.get(sheetId)), styleAt: pivotStyleAt(regionStylesFor(sheet)) } : undefined
    const defs = sheet.pivotTables.map((def, index) => index === commit.pivot ? commit.def : def), saved = savedPivotDefs[commit.sheetId]
    // Every pivot of the sheet back to its saved definition (a reset): the sheet gets the saved arrays themselves, so
    // print and teardown see it as saved again (final review minor 13).
    const allSaved = saved !== undefined && defs.length === saved.length && defs.every((def, index) => def === saved[index])
    sheet.pivotTables = allSaved ? saved : defs
    // The pivot's region (gridlines hidden inside it, regionGrid) follows its live location.
    if (sheet.pivotRegions) sheet.pivotRegions = allSaved ? savedPivotRegions[commit.sheetId] : sheet.pivotRegions.map(region => region.partPath === commit.def.partPath ? { ...region, ref: commit.def.location.ref } : region)
    invalidateRegionStyles(sheet)
    regionStylesFor(sheet)
    // Task 30: the refilled pivot charts replace their saved models (charts may sit on other sheets: their tiles go too).
    if (commit.charts?.length) {
      const name = String(commit.def.name ?? ''), key = JSON.stringify([commit.def.sheet, name])
      if (!savedPivotCharts.has(key)) savedPivotCharts.set(key, { sheet: commit.def.sheet, name, charts: linkedPivotCharts(doc, commit.def.sheet, name) })
      for (const index of installPivotCharts(doc, name, commit.charts, commit.def.sheet)) { const id = sheetIds[index]; if (id !== undefined && id !== sheetId) dropTiles(id, null) }
    }
    if (!remote && commit.overlay !== undefined) {
      if (commit.overlay) pivotOverlays.set(sheetId, commit.overlay); else pivotOverlays.delete(sheetId)
      source.store(sheetId).setValueOverlay?.(commit.overlay ?? undefined)
    }
    if (pivotUi && beforeFit) autofitNotice.current = autofitPivot(sheetId, sheet, beforeFit, { def: commit.def, read: pivotShownReader(sheet, pivotOverlays.get(sheetId)), styleAt: pivotStyleAt(regionStylesFor(sheet)) })
    // A saved-values-only workbook never evaluates its formulas (final review minor 4): no recompute, which would refuse,
    // but the sheet notice, as on the paged path, when the workbook has formulas outside its pivots.
    if (commit.layout && commit.cache && commit.changedRects?.length) {
      if (workbookValuePolicy(doc) === 'cached') setPagedDependentNoticeSheets(current => current.has(commit.sheetId) ? current
        : markPagedDependentsStale(current, commit.sheetId, sheet, pivotRectsOf(sheet.pivotTables ?? []), cachedFormulaFlag()))
      else installDependents(commit, sheet, commit.layout, commit.cache, commit.changedRects)
    }
    cancelCopy()
    dropTiles(sheetId, null)
    rerender()
  }
  const [fieldListPivot, setFieldListPivot] = useState<number | null>(null)
  const [fieldListInvoker, setFieldListInvoker] = useState<HTMLElement | null>(null)
  const openFieldList = (sheet: number, pivot: number, invoker?: HTMLElement) => {
    if (sheet !== sheetIds.indexOf(activeSheetId)) return
    setFieldListPivot(pivot); setFieldListInvoker(invoker ?? null)
  }
  const pivotHost = useRef({ installPivot, restore: restorePivots, announce: (_message: string) => {}, openMenu: (request: PivotUi.PivotMenuRequest) => setPopup({ kind: 'pivot', request, invoker: request.invoker }), closeMenu: closePopup, openFieldList })
  pivotHost.current = { installPivot, restore: restorePivots, announce: message => { const note = autofitNotice.current; autofitNotice.current = undefined; if (!pivotUi) return; const said = pivotUi.pivotNotice(message); announce(note ? pivotUi.joinNotices(said, note) : said) }, openMenu: request => setPopup({ kind: 'pivot', request, invoker: request.invoker }), closeMenu: closePopup, openFieldList }
  // Declared before the pivot controller's effect, so on unmount this cleanup runs first (restorePivots reads it).
  const unmounting = useRef(false)
  useEffect(() => { unmounting.current = false; return () => { unmounting.current = true } }, [])
  const pivotKinds = props.pivotVerifiedKinds
  // One controller (and client, with its sessions) per mount of these inputs; created in an effect so a StrictMode
  // re-run gets a fresh one instead of a disposed one.
  const [pivotController, setPivotController] = useState<PivotUi.PivotController | null>(null)
  useEffect(() => {
    if (!pivotUi) return
    // A resident workbook parsed on this thread has its runtime; a paged or worker-parsed one runs its sessions in
    // the worker (Task 27's RemotePivotSessions, addressed by the worker's numeric sheet id).
    const client = remote ? pivotUi.createRemotePivotClient(pivotUi.remotePivotPort(remote.pivots, {
      id: index => { const id = Number(sheetIds[index]); return Number.isSafeInteger(id) ? id : undefined },
      sheet: index => doc.sheets[index],
    }, pivotFitMemory), commit => pivotHost.current.installPivot(commit))
      : pivotUi.createResidentPivotClient({ doc, saved: savedPivotDefs, ledger: mainLedger, profile: budgetProfile, install: commit => pivotHost.current.installPivot(commit), ...(pivotKinds ? { verifiedKinds: pivotKinds } : {}) })
    const controller = new pivotUi.PivotController({ client, announce: message => pivotHost.current.announce(message), openMenu: request => pivotHost.current.openMenu(request), closeMenu: () => pivotHost.current.closeMenu(), openFieldList: (sheet, pivot, invoker) => pivotHost.current.openFieldList(sheet, pivot, invoker) })
    setPivotController(controller)
    return () => {
      controller.dispose()
      heldPivots.current = null   // they carry this controller's changes, which go with its sessions
      pivotHost.current.restore()
      setPivotController(current => current === controller ? null : current)
    }
  }, [pivotUi, doc, remote, mainLedger, budgetProfile, pivotKinds])
  const [slicerController, setSlicerController] = useState<PivotUi.SlicerController | null>(null)
  const slicerControllerOwner = useRef<{ sheetId: string; doc: XlsxDocument; pivotController: unknown; pivotUi: unknown; controller: PivotUi.SlicerController } | null>(null)
  useEffect(() => {
    const previous = slicerControllerOwner.current
    if (!pivotUi || !pivotController || !activeSlicerDrawings.length) {
      if (previous && (previous.sheetId !== activeSheetId || previous.doc !== doc || previous.pivotController !== pivotController || previous.pivotUi !== pivotUi || !activeSlicerDrawings.length)) {
        previous.controller.dispose()
        slicerControllerOwner.current = null
        setSlicerController(current => current === previous.controller ? null : current)
      }
      return
    }
    if (previous && previous.sheetId === activeSheetId && previous.doc === doc && previous.pivotController === pivotController && previous.pivotUi === pivotUi) {
      previous.controller.register(activeSlicerDrawings.map(item => item.model))
      for (const { model } of activeSlicerDrawings) slicerSheetIds.set(model.name, activeSheetId)
      setSlicerController(previous.controller)
      return
    }
    previous?.controller.dispose()
    for (const { model } of activeSlicerDrawings) slicerSheetIds.set(model.name, activeSheetId)
    // The sheet this controller's admissions cover. Retained charges are
    // keyed per cache per sheet (PR #61 review): same-cache drawings on
    // another sheet commit from another controller with its own admission,
    // so replacing this sheet's group must never release that sheet's hold.
    const controllerSheetId = activeSheetId
    const controller = new pivotUi.SlicerController(activeSlicerDrawings.map(item => item.model), {
      announce: message => pivotHost.current.announce(message),
      onChange: (model, hold) => {
        slicerModels.set(model.name, model)
        // Option A: take over the transferred admission. Replacing a model
        // releases the previous group hold exactly once; a failure never
        // throws out of render (the notice path already announced).
        if (hold) {
          try {
            const retained = slicerRetainedRef.current ??= new pivotUi.SlicerRetainedCharges()
            const cacheKey = model.cacheName ?? model.name
            const sheetId = slicerSheetIds.get(model.name) ?? controllerSheetId
            retained.retain(pivotUi.slicerRetainedGroupKey(cacheKey, sheetId), hold)
          } catch { try { hold.release() } catch { /* fail closed */ } }
        }
        const sheetId = slicerSheetIds.get(model.name)
        if (sheetId !== undefined) localDrawingGens.set(sheetId, (localDrawingGens.get(sheetId) ?? 0) + 1)
      },
      admit: bytes => {
        const owner = `slicer-selection:${identityKey}:${++slicerHoldSerial.current}`
        if (mainLedger.bytes + bytes > MAIN_THREAD_BUDGETS[budgetProfile]) return undefined
        mainLedger.set('controls', owner, bytes)
        let held = true
        return { release: () => { if (!held) return; held = false; mainLedger.release('controls', owner) } }
      },
      apply: async (model, action, signal) => {
        if (signal.aborted) return { kind: 'cancelled' }
        const drives = model.drives ?? []
        if (drives.length !== 1 || !drives[0]?.pivotTable || drives[0].table) return { kind: 'refused', message: 'This slicer has multiple or unsupported targets; its selection is not available.' }
        const name = drives[0].pivotTable
        const activeSheetIndex = sheetIds.indexOf(activeSheetId)
        const matches = doc.sheets.flatMap((savedSheet, sheetId) => {
          // The active sheet prefers its live entry (a post-commit map entry
          // can lag it); other sheets prefer their loaded entries, because
          // paged shells carry no pivot definitions, over bare shells.
          const sheet = sheetId === activeSheetIndex
            ? entry?.sheet ?? entries.get(sheetIds[sheetId] ?? '')?.sheet ?? savedSheet
            : entries.get(sheetIds[sheetId] ?? '')?.sheet ?? savedSheet
          return (sheet.pivotTables ?? []).flatMap((def, pivot) => def.name === name && def.cacheId === model.cacheId ? [{ sheetId, pivot, def }] : [])
        })
        if (matches.length !== 1) return { kind: 'refused', message: 'This slicer target is missing or ambiguous; its selection is not available.' }
        const target = matches[0]!, fieldIndex = model.sourceFieldIndex
        if (!Number.isSafeInteger(fieldIndex) || fieldIndex! < 0 || target.def.cacheId !== model.cacheId) return { kind: 'refused', message: 'This slicer field does not match its pivot cache.' }
        const opened = await pivotController.open(target.sheetId, target.pivot)
        if (opened.status !== 'open') return { kind: 'refused', message: opened.status === 'refused' ? opened.diagnostic.message : 'This pivot cannot be opened for a slicer change.' }
        const field = opened.model.fields.find(candidate => candidate.index === fieldIndex)
        const pivotItems = target.def.fields[fieldIndex!]!.items
        if (!field || !Array.isArray(pivotItems) || pivotItems.length > 10_000 || pivotItems.some(item => item.type === 'data' && item.x === undefined)) return { kind: 'refused', message: 'This slicer field has an unsupported item mapping.' }
        // An items delta preserves the field's pivot filters while the engine
        // keeps applying them: accepting would report success yet leave the
        // pivot restricted (PR #60 review 4485866932). Refuse like the timeline
        // adapter does for its overlapping date filters.
        if (field.filters.length) return { kind: 'refused', message: 'This pivot field has an overlapping filter that the slicer cannot safely replace.' }
        // A report-filter slicer field holding a specific page selection would
        // keep restricting the pivot after an items selection commits: the
        // items delta preserves view.pages[].selected (PR #60 review 4486449655).
        // Clear reconciles via slicerClearDelta, so only selection refuses here.
        if (action.kind !== 'clear' && pivotUi.slicerPageSelectionConflicts(field)) return { kind: 'refused', message: 'This slicer field has a report-filter selection that the slicer cannot safely replace.' }
        const current = new Set(model.selectedItemIds ?? model.items.filter(item => item.selected).map(item => item.id))
        const expectedHidden = pivotItems.flatMap((item, index) => item.type === 'data' && !current.has(item.x!) ? [index] : [])
        const actualHidden = field.items.filter(item => item.hidden).map(item => item.index)
        if (!pivotUi.sameSlicerHiddenItems(expectedHidden, actualHidden)) {
          // A pivot reset clears the field: reconcile when nothing is hidden;
          // any other mismatch is an overlapping filter and stays refused.
          if (actualHidden.length !== 0) return { kind: 'refused', message: 'This pivot field has an overlapping filter that the slicer cannot safely replace.' }
        }
        const selected = action.kind === 'clear' ? new Set(model.allItemIds ?? []) : new Set(action.selectedItemIds)
        const hidden = pivotItems.flatMap((item, index) => item.type === 'data' && !selected.has(item.x!) ? [index] : [])
        const cacheName = model.cacheName ?? model.name
        const selection: import('../../xlsx/view/contracts').LinkedControlSelection = action.kind === 'clear'
          ? { kind: 'slicerClear', name: cacheName }
          : { kind: 'slicerSelection', name: cacheName, selectedItemIds: action.selectedItemIds }
        const delta = action.kind === 'clear'
          ? pivotUi.slicerClearDelta(fieldIndex!, opened.model.pages.includes(fieldIndex!))
          : { kind: 'items', field: fieldIndex!, hidden } as const
        const outcome = await pivotController.applyLinked(selection, [{ sheetId: target.sheetId, pivot: target.pivot, delta }])
        if (outcome.kind === 'committed') return { kind: 'committed', revision: outcome.targets[0]?.revision ?? outcome.revision }
        return outcome.kind === 'refused' ? outcome : { kind: outcome.kind }
      },
    })
    slicerControllerOwner.current = { sheetId: activeSheetId, doc, pivotController, pivotUi, controller }
    setSlicerController(controller)
  }, [pivotUi, pivotController, activeSlicerDrawings, activeSheetId, doc, entries, sheetIds])
  useEffect(() => () => {
    slicerControllerOwner.current?.controller.dispose()
    slicerControllerOwner.current = null
  }, [])
  const [timelineController, setTimelineController] = useState<PivotUi.TimelineController | null>(null)
  useEffect(() => {
    if (!pivotUi || !pivotController) { setTimelineController(null); return }
    const savedTimelines = doc.sheets.flatMap(sheet => timelineDrawingsOf(sheet.drawings).map(item => item.model))
    const controller = new pivotUi.TimelineController(savedTimelines, {
      announce: message => pivotHost.current.announce(message),
      onChange: model => {
        timelineModels.set(model.name, model)
        const sheetId = timelineSheetIds.get(model.name)
        if (sheetId !== undefined) localDrawingGens.set(sheetId, (localDrawingGens.get(sheetId) ?? 0) + 1)
      },
      admit: bytes => {
        const owner = `timeline-selection:${identityKey}:${++timelineHoldSerial.current}`
        if (mainLedger.bytes + bytes > MAIN_THREAD_BUDGETS[budgetProfile]) return undefined
        mainLedger.set('controls', owner, bytes)
        let held = true
        return { release: () => { if (!held) return; held = false; mainLedger.release('controls', owner) } }
      },
      apply: async (model, action, signal) => {
        if (signal.aborted) return { kind: 'cancelled' }
        const drives = model.drives ?? []
        if (drives.length !== 1 || !drives[0]?.pivotTable) return { kind: 'refused', message: 'This timeline has multiple or unsupported targets; its selection is not available.' }
        const name = drives[0].pivotTable
        const matches = pivotUi.resolveControlPivotTargets(doc.sheets, sheetIds, entries, name, model.cacheId)
        if (matches.length !== 1) return { kind: 'refused', message: 'This timeline target is missing or ambiguous; its selection is not available.' }
        const target = matches[0]!
        if (!Number.isSafeInteger(model.cacheId) || target.def.cacheId !== model.cacheId) return { kind: 'refused', message: 'This timeline does not match its pivot cache.' }
        const opened = await pivotController.open(target.sheetId, target.pivot)
        if (opened.status !== 'open') return { kind: 'refused', message: opened.status === 'refused' ? opened.diagnostic.message : 'This pivot cannot be opened for a timeline change.' }
        let field: typeof opened.model.fields[number] | undefined
        for (const candidate of opened.model.fields) if (candidate.values === 'date') {
          if (field) return { kind: 'refused', message: 'This timeline has an ambiguous date-field mapping and is not available.' }
          field = candidate
        }
        if (!field) return { kind: 'refused', message: 'This timeline has an ambiguous date-field mapping and is not available.' }
        const savedItems = target.def.fields[field.index]?.items
        if (!savedItems || savedItems.length > 10_000) return { kind: 'refused', message: 'This timeline date field has an incomplete or unsupported item mapping.' }
        if (opened.model.date1904) return { kind: 'refused', message: 'Date timelines in a 1904-date-system workbook are not available yet.' }
        for (const item of savedItems) if (item.type === 'data' && item.hidden) return { kind: 'refused', message: 'This date field has hidden items that the timeline cannot safely replace.' }
        if (field.filters.some(filter => filter.type !== 'dateBetween') || field.filters.length > 1) {
          return { kind: 'refused', message: 'This date field has an overlapping filter that the timeline cannot safely replace.' }
        }
        const dateSerial = (utcMs: number) => {
          const date = new Date(utcMs), day = Date.UTC(date.getUTCFullYear(), date.getUTCMonth(), date.getUTCDate())
          const epoch = opened.model.date1904 ? Date.UTC(1904, 0, 1) : Date.UTC(1899, 11, 30)
          return (day - epoch) / 86_400_000
        }
        const ownedFilter = model.filterId === undefined ? undefined : field.filters.find(filter => filter.id === model.filterId && filter.type === 'dateBetween')
        let filterId = model.filterId
        if (filterId !== undefined && (!ownedFilter || field.filters.length !== 1)) {
          // A pivot reset removes the owned filter: reconcile only when the
          // field carries no filters at all, then install fresh (selection) or
          // drop the dangling ownership (clear). Anything else stays refused.
          if (field.filters.length !== 0) return { kind: 'refused', message: 'The timeline filter changed meanwhile; its selection is not available.' }
          if (action.kind === 'clear') return { kind: 'committed', revision: 0 }
          filterId = undefined
        }
        const matchesSavedSelection = (filter: typeof field.filters[number]): boolean => {
          if (!model.selection || filter.type !== 'dateBetween' || filter.autoFilter.columns.length !== 1) return false
          let lower: string | undefined, upper: string | undefined, count = 0
          for (const rule of filter.autoFilter.columns[0]?.customFilters?.filters ?? []) {
            count++
            if (rule.operator === 'greaterThanOrEqual') lower = rule.val
            else if (rule.operator === 'lessThanOrEqual') upper = rule.val
            else return false
          }
          return count === 2 && lower === String(dateSerial(model.selection.start)) && upper === String(dateSerial(model.selection.end))
        }
        const savedFilter = model.filterId === undefined && field.filters.length === 1 ? field.filters.find(matchesSavedSelection) : undefined
        const timelineFilter = ownedFilter ?? savedFilter
        if (field.filters.length && !timelineFilter) return { kind: 'refused', message: 'This date field already has a filter that the timeline cannot safely replace.' }
        if (action.kind === 'clear' && !timelineFilter) return { kind: 'refused', message: 'The saved timeline selection does not match a safely identifiable date filter.' }
        // A report-filter date field holding a specific page selection would
        // keep restricting the pivot after the month commits: the filter delta
        // preserves view.pages[].selected (PR #60 review 4486162364). Clear
        // reconciles via clearFilters, so only selection refuses here.
        if (action.kind !== 'clear' && pivotUi.timelinePageSelectionConflicts(field)) return { kind: 'refused', message: 'This date field has a report-filter selection that the timeline cannot safely replace.' }
        const id = timelineFilter?.id ?? opened.model.nextFilterId
        const delta = action.kind === 'clear' ? { kind: 'clearFilters' as const, field: field.index }
          : { kind: 'filter' as const, field: field.index, filter: pivotUi.dateFilter(field.index, id, 'between', dateSerial(action.start), dateSerial(action.end)) }
        const selection: import('../../xlsx/view/contracts').LinkedControlSelection = action.kind === 'clear'
          ? { kind: 'timelineClear', name: model.name }
          : { kind: 'timelineSelection', name: model.name, start: action.start, end: action.end }
        const outcome = await pivotController.applyLinked(selection, [{ sheetId: target.sheetId, pivot: target.pivot, delta }])
        if (outcome.kind === 'committed') return { kind: 'committed', revision: outcome.targets[0]?.revision ?? outcome.revision, ...(action.kind === 'clear' ? {} : { filterId: id }) }
        return outcome.kind === 'refused' ? outcome : { kind: outcome.kind }
      },
    })
    setTimelineController(controller)
    return () => { controller.dispose(); setTimelineController(current => current === controller ? null : current) }
  }, [pivotUi, pivotController, doc, docId, budgetProfile, mainLedger, entries, sheetIds, rerender])
  useEffect(() => {
    if (!timelineController) return
    for (const { model } of activeTimelineDrawings) {
      timelineSheetIds.set(model.name, activeSheetId)
      timelineController.register([model])
    }
  }, [timelineController, activeTimelineDrawings, activeSheetId])
  useEffect(() => slicerController?.subscribe(rerender), [slicerController, rerender])
  useEffect(() => timelineController?.subscribe(rerender), [timelineController, rerender])
  useEffect(() => pivotController?.subscribe(rerender), [pivotController, rerender])
  const controlJob = useRef<AbortController | null>(null)
  // The header sort in flight (spec §12.2 acknowledgment): shown with the click,
  // cleared when its own job ends; any newer job or a sheet switch replaces it.
  const [sortPending, setSortPending] = useState<{ col: number; job: AbortController } | null>(null)
  const domHold = useRef<{ job: AbortController; bytes: number } | null>(null)
  const heldDomBytes = (measured: number) => Math.max(measured, domHold.current?.bytes ?? 0)
  useEffect(() => { closePopup(); setFieldListPivot(null); controlJob.current?.abort(); setSortPending(null) }, [activeSheetId])
  // A job's hold ends in the commit that no longer shows its pending glyph
  // (completion, refusal, cancellation or a sheet switch), never when the job
  // merely settles: until React commits, the DOM still holds the smaller
  // spinner and a re-measure would publish the dip. A newer job keeps its own
  // hold. Layout phase: before the observer's microtask and chargeMain, which
  // then measure the restored DOM.
  useLayoutEffect(() => {
    const hold = domHold.current
    if (!hold || sortPending?.job === hold.job) return
    domHold.current = null
    const el = rootRef.current ?? paneRef.current
    if (live.current && el) mainLedger.set('dom', 'grid', domClassBytes(domClassCounts(el)))
  }, [sortPending, mainLedger, live])
  useEffect(() => () => controlJob.current?.abort(), [])
  const sortCycle = async (col: number, shift: boolean) => {
    const sheetId = activeSheetId
    controlJob.current?.abort()
    const abort = new AbortController(); controlJob.current = abort
    // The pending glyph has fewer elements than the resting one, and the DOM
    // charge is unconditional: hold it at its current bytes until this job
    // ends, so admitted work (a ring-tile prefetch) cannot take the dip and the
    // restored glyph never re-measures the ledger past the hard budget (§12.4).
    domHold.current = { job: abort, bytes: Math.max(domHold.current?.bytes ?? 0, mainLedger.ownerBytes('dom', 'grid')) }
    // Acknowledge before any await: admission over a large paged range can take long.
    setSortPending({ col, job: abort })
    try {
      const client = (controls ?? await controlsReady.current)?.client
      if (!client || abort.signal.aborted || current.current.activeSheetId !== sheetId) return
      const owner = client.owner(), previous = current.current.entryFor(sheetId).view.sort
      const resolved = await client.resolve(owner, 'sort', abort.signal, undefined, col)
      if (resolved.kind !== 'complete') { if (!abort.signal.aborted) announce(resolved.kind === 'refused' ? failureNotice(resolved) : plain('sheet.rangeIncomplete')); return }
      const key = previous?.keys.find(key => key.col === col)
      const order = !key ? 'asc' : key.order === 'asc' ? 'desc' : null
      const keys = shift ? [...previous?.keys.filter(key => key.col !== col) ?? []] : []
      if (order) keys.push({ col, order })
      const result = await client.sort(owner, keys.length ? { range: resolved.range, keys, caseSensitive: previous?.caseSensitive ?? false } : null, abort.signal)
      if (!abort.signal.aborted) announce('snapshot' in result ? plain('sheet.sorted') : failureNotice(result))
    } catch (error) { if (!abort.signal.aborted) announce(errorNotice(error, 'sheet.sortFailed')) }
    // The DOM hold ends in the commit that clears this pending state (above).
    finally { setSortPending(pending => (pending?.job === abort ? null : pending)) }
  }
  const copyJob = useRef<AbortController | null>(null), copyToken = useRef(0)
  const [copyPending, setCopyPending] = useState(false)
  const cancelCopy = () => { copyToken.current++; copyJob.current?.abort(); setCopyPending(false) }
  useEffect(() => { cancelCopy() }, [identityKey, allowCopy, selection])
  useEffect(() => () => { copyToken.current++; copyJob.current?.abort() }, [])
  /** Stage 4b: a stream's copy is the server's display text (`sheet-copy`), written to the clipboard here. Nothing is
   * read or serialized locally (parent §8.3). */
  const copyStream = async (ops: NonNullable<typeof streamText>) => {
    cancelCopy()
    const token = ++copyToken.current, abort = new AbortController(); copyJob.current = abort
    const sheetId = activeSheetId
    setCopyPending(true)
    try {
      const text = await ops.copy(sheetId, selection)
      if (!live.current || token !== copyToken.current) return
      const outcome = await copyText(text, { allowed: () => current.current.allowCopy && current.current.activeSheetId === sheetId, signal: abort.signal })
      if (live.current && token === copyToken.current) announce(plain(outcome === 'failed' ? 'sheet.copyFailed' : 'sheet.copied'))
    } catch (error) {
      if (live.current && token === copyToken.current) announce(props.remoteChrome?.copyFailure ? { id: 'stream.copy', failed: true, line: props.remoteChrome.copyFailure(error) } : errorNotice(error, 'sheet.copyRetry'))
    } finally { if (live.current && token === copyToken.current) setCopyPending(false) }
  }
  const copyGrid = async () => {
    if (!current.current.allowCopy || !entry) return
    if (stream) { if (streamText) await copyStream(streamText); return }
    cancelCopy()
    const token = ++copyToken.current, abort = new AbortController(); copyJob.current = abort
    // The copy reads this entry's order, mask and projection across awaits.
    const releaseEntry = holds.extra(entry)
    const copyOwner = `session:${++copySerial}`
    let held = 0, closed = false, columnBytes = 0
    const admit = (next: number): boolean => {
      if (closed || !Number.isSafeInteger(next) || next < 0 || next > copySessionBudget(budgetProfile)) return false
      if (next > held && mainLedger.bytes - held + next > MAIN_THREAD_BUDGETS[budgetProfile]) return false
      mainLedger.set('copy', copyOwner, next)
      held = next
      return true
    }
    const reserveColumns = (next: number) => {
      if (!admit(next)) throw new Error('Copy is too large. Select a smaller range.')
      columnBytes = next
    }
    // Aggregate formatting budget for CF text scopes: every scope reserves its
    // admitted envelope here and releases it on disposal.
    const copyFormatBudget = mainFormatBudget(mainLedger, MAIN_THREAD_BUDGETS[budgetProfile])
    setCopyPending(true)
    try {
      // Column visibility is compact authored geometry, not the selected cell product.
      const hiddenCols: SourceRowInterval[] = []
      const pushHidden = (r0: number, r1: number) => {
        reserveColumns((hiddenCols.length + 1) * 64)
        hiddenCols.push({ r0, r1 })
      }
      let start: number | null = null
      for (let col = 0; col < entry.metrics.cols.logicalCount; col++) {
        if (entry.metrics.cols.size(col) === 0) { start ??= col }
        else if (start !== null) { pushHidden(start, col - 1); start = null }
      }
      if (start !== null) pushHidden(start, entry.metrics.cols.logicalCount - 1)
      const count = entry.metrics.cols.logicalCount
      let columns: RowVisibility
      if (!hiddenCols.length) {
        const slot = (at: number) => { validateCoordinate(at, 0); if (at >= count) throw new RangeError('Display slot outside mask') }
        columns = { visible: at => { slot(at); return true },
          rank: end => { if (!Number.isSafeInteger(end) || end < 0 || end > count) throw new RangeError('Invalid rank endpoint'); return end },
          select: rank => Number.isSafeInteger(rank) && rank >= 0 && rank < count ? rank : null,
          next: (at, direction) => { slot(at); if (direction !== 1 && direction !== -1) throw new RangeError('Invalid traversal direction'); const next = at + direction; return next >= 0 && next < count ? next : null } }
      } else {
        const words = Math.ceil(count / 32), summaries = Math.ceil(words / 32) + 1
        // Input intervals + cloned/sorted intervals + snapshot slots, sorting
        // scratch, two word arrays and summaries are simultaneously live.
        reserveColumns(hiddenCols.length * 160 + 8 * words + 4 * summaries)
        columns = visibilityFromHidden(createIntervalSet(hiddenCols), count)
        hiddenCols.length = 0
        reserveColumns(4 * words + 4 * summaries)
      }
      const result = await copySelection({ store: source.store(activeSheetId), owner: { ...identity }, currentOwner: () => current.current.identityOf(current.current.activeSheetId),
        sessionBudgetBytes: copySessionBudget(budgetProfile) - columnBytes,
        selection, order: entry.view.order, visibility: entry.view.visibility, columns,
        allowed: () => current.current.allowCopy, signal: abort.signal, admitBytes: bytes => admit(columnBytes + bytes),
        retainBytes: (targets, bytes, commit) => { mainLedger.adoptWhileReachable('copy', copyOwner, 'document', targets, bytes, commit); held -= bytes }, onPending: () => { if (live.current && token === copyToken.current) announce(plain('sheet.copyWaiting')) },
        format: (cell, allocation, scope) => {
          const base = styleForCell(entry, { ...cell, style: cellAt(entry, cell)?.style })
          return cellDisplayText(entry.sheet, { value: cell.value, style: scope?.effectiveStyle(cell.row, cell.col, base) ?? base }, allocation)
        },
        prepareScope: (rects, batchSignal) => {
          // Same presence gate as display: no rules/flag, no receiver grant.
          const hasCf = remote
            ? remote.layout(activeSheetId).hasConditionalFormatting === true
            : !!entry.sheet.conditionalFormatting?.rules.length
          if (!hasCf) return Promise.resolve(undefined)
          return remote
            ? prepareRemoteScope(activeSheetId, rects, batchSignal, copyFormatBudget)
            : prepareResidentScope(entry.sheet, rects, batchSignal, copyFormatBudget)
        },
      })
      if (!live.current || token !== copyToken.current) return
      announce(result.kind === 'copied' ? plain('sheet.copied') : result.kind === 'refused' ? result.code === 'clipboard-error' ? plain('sheet.copyFailed') : messageNotice(result.message, result.code)
        : plain(result.kind === 'stale' ? 'sheet.copyChanged' : 'sheet.copyCanceled'))
    } catch (error) {
      if (live.current && token === copyToken.current) announce(errorNotice(error, 'sheet.copyRetry'))
    } finally {
      closed = true
      held = 0
      mainLedger.release('copy', copyOwner)
      releaseEntry()
      if (live.current) {
        if (token === copyToken.current) setCopyPending(false)
        // A stale native write still releases memory when it settles. Repaint a
        // refused frame without changing a newer copy's pending indicator.
        if (overflowNoticeRef.current) setLoadTick(tick => tick + 1)
      }
    }
  }
  const [valueNotice, setValueNotice] = useState(() => savedValuesMessage(source.valueStatus?.()))
  useEffect(() => {
    const refresh = () => {
      if (!live.current) return false
      const status = source.valueStatus?.()
      setValueNotice(savedValuesMessage(status))
      return status?.policy === 'cached' && status.formulas === undefined && !status.ended
    }
    if (!refresh()) return
    const timer = setInterval(() => { if (!refresh()) clearInterval(timer) }, 100)
    return () => clearInterval(timer)
  }, [source, live])
  const notices = [...new Set([...(doc.diagnostics ?? []).filter(d => d.feature !== SAVED_VALUES_DIAGNOSTIC && ['alternate-content-data', 'large-file-compatibility', 'possibly-damaged'].includes(d.feature)).map(d => d.text ? loaderNotice(textSource, d.text, d.message) : t('sheet.notice', { detail: d.message })), ...(source.openDiagnostics ?? []).filter(d => d.code !== SAVED_VALUES_DIAGNOSTIC).map(d => t('sheet.notice', { detail: d.message })), ...(valueNotice ? [savedValuesText(textSource, valueNotice)] : []), ...(props.macroNotice !== false && doc.macros?.length ? [coreText('core.macros')] : []), ...(props.pythonNotice !== false && doc.python?.cellCount ? [coreText('core.python')] : [])])]
  // A worker-backed sheet is complete only once its import finished (LIFE-03).
  const loadState = shared?.loadState(activeSheetId)
  // Retained font diagnostics (§9.1): bounded and deduplicated by family.
  const pagedDrawingNotices = activeDrawings ? drawingNotices(activeDrawings).map(detail => t('sheet.notice', { detail })) : []
  const activeCharts = entry ? sheetCharts(entry.sheet.drawings) : []
  const fontNotices = fontNotice(t, assets && assets.sheetId === activeSheetId ? assets.lease.fontDiagnostics : [])
  // Pivots on the active sheet (Task 28): load-time pivot-* diagnostics, and one notice per pivot not interactive.
  const activeIndex = sheetIds.indexOf(activeSheetId)
  // A worker commit withdraws the sheet's pivot display until its new one is read. The controls stay on the definitions
  // shown before it, with each commit's own put in (installPivot), so a used button keeps its element and its focus.
  const displayedPivots = entry?.sheet.pivotTables
  if (displayedPivots) heldPivots.current = remote ? { remote, sheetId: activeSheetId, defs: displayedPivots } : null
  else if (heldPivots.current && !(heldPivots.current.remote === remote && heldPivots.current.sheetId === activeSheetId && pivotDisplayPending(activeSheetId))) heldPivots.current = null
  const activePivots = displayedPivots ?? heldPivots.current?.defs
  const firstFieldListPivot = Math.max(0, activePivots?.findIndex(def => !def.disableFieldList) ?? 0)
  const activePivotDataCell = useMemo(() => {
    const at = selection.active
    return at ? pivotCellMatch(activePivots, at.row, at.col) : null
  }, [selection.active, activePivots])
  const selectedFieldListPivot = fieldListPivot ?? firstFieldListPivot
  const fieldListState = fieldListPivot !== null && pivotController ? pivotController.state(activeIndex, fieldListPivot) : null
  const activeStaleCells = remote ? undefined : residentDependentNotices.cells.get(activeIndex)
  const pivotCellText = (row: number, col: number): string => { if (!entry) return ''; const cell = cellAt(entry, { row, col }); return cell ? presentCell(cell).text : '' }
  /** The filter menu's title: a cell's displayed text when the view already holds it. A stream reads only the text its
   * accessibility cache holds (no request); undefined otherwise, and the menu falls back to the column letter. */
  const filterHeaderText = (row: number, col: number): string | undefined => {
    if (stream) return streamCells && activeSheetId ? streamCells.textAt(activeSheetId, streamViewGen, { row, col }) || undefined : undefined
    const cell = entry ? cellAt(entry, { row, col }) : undefined
    return entry && cell ? presentCell(cell, styleForCell(entry, cell)).text || undefined : undefined
  }
  const pivotWords = useMemo(() => pivotUi?.pivotWordsIn(textSource), [pivotUi, textSource])
  const pivotNotices = entry ? [...new Set([
    ...(entry.sheet.diagnostics ?? []).filter(d => d.feature.startsWith('pivot-')).map(d => pivotUi ? pivotUi.pivotLoadNotice(d.message).line(t, textSource) : t('sheet.notice', { detail: d.message })),
    ...(pivotController && activePivots && pivotWords ? pivotController.notices(activeIndex, activePivots.length).map(pivotWords.said) : []),
    ...(pagedDependentNoticeSheets.has(activeIndex) || Boolean(activeSheetId && remote?.pivotFormulaNoticeSheets.has(activeSheetId)) ? [t(remote ? 'sheet.pivotPaged' : 'sheet.pivotSavedOnly')] : []),
    ...(residentDependentNotices.unsupported.has(activeIndex) ? [t('sheet.pivotRefSaved')] : []),
    // M-4: over the work budget a reader keeps what it showed, which may be an earlier change's live value.
    ...(residentDependentNotices.outdated.has(activeIndex) ? [t('sheet.pivotOld')] : []),
  ])] : []

  // Overlay layer: selection and search highlights in viewport space.
  useLayoutEffect(() => {
    const canvas = overlayRef.current
    if (!canvas || !entry || !scroll || admittedDpr === null) return
    rendererFor() // admit retained tiles + surfaces before sizing this surface
    sizeCanvas(canvas, device.width, device.height)
    const ctx = canvas.getContext('2d')
    if (!ctx) return
    overlayPaints.current++
    ctx.setTransform(1, 0, 0, 1, 0, 0)
    ctx.clearRect(0, 0, canvas.width, canvas.height)
    ctx.setTransform(dpr, 0, 0, dpr, 0, 0)
    // Frozen panes: each region (body, pinned strips) paints its own clip with
    // its effective origin; without panes this is the single body region.
    const regions = paneRegions(scroll.frozen, scroll.logicalOrigin, scroll.zoom, viewport)
    const pinned = regions.length > 1
    let findRefusal = '', incomplete = false
    for (const region of regions) {
    const origin = region.origin
    const pane = pinned ? { x: origin.x + region.clip.x / scroll.zoom, y: origin.y + region.clip.y / scroll.zoom, width: region.clip.width / scroll.zoom, height: region.clip.height / scroll.zoom } : visibleLogicalViewport(scroll, viewport)
    const snap = (value: number) => (value * scroll.zoom * dpr - Math.round(value * scroll.zoom * dpr)) / dpr
    const bias = region.kind === 'body' ? biasRef.current : { x: region.kind === 'top' ? biasRef.current.x : snap(origin.x), y: region.kind === 'left' ? biasRef.current.y : snap(origin.y) }
    if (pinned) { ctx.save(); ctx.beginPath(); ctx.rect(region.clip.x, region.clip.y, region.clip.width, region.clip.height); ctx.clip() }
    const toViewport = (rect: HighlightRect): HighlightRect => ({ x: (rect.x - origin.x) * scroll.zoom + bias.x, y: (rect.y - origin.y) * scroll.zoom + bias.y, width: rect.width * scroll.zoom, height: rect.height * scroll.zoom })
    // Search: lazily materialized geometry for this page's hits on the pane only.
    const highlights: HighlightRect[] = [], active: HighlightRect[] = []
    // A stream hit has no text, so no hit rects: its cell's selection is what shows it.
    if (page && !stream) {
      const host = layoutHost(entry.sheet)
      page.hits.forEach((hit, index) => {
        if (hit.sheetId !== activeSheetId) return
        const box = entry.metrics.sourceCellToLogical(hit.source)
        if (!box || box.x >= pane.x + pane.width || box.x + box.width <= pane.x || box.y >= pane.y + pane.height || box.y + box.height <= pane.y) return
        const cell = cellAt(entry, hit.source)
        let geometry
        try { geometry = cell && hitGeometry(hit, cell, entry.metrics, identity, host, entry.layoutCache, cellTextOverflow(entry.geometry, hit.source), layoutAdmission) }
        catch (error) { if (!(error instanceof OverflowResourceError)) throw error; findRefusal ||= error.message; return }
        if (!geometry) return
        const rects = geometry.rects.map(toViewport)
        highlights.push(...rects)
        if (index === activeHit) active.push(...rects)
      })
    }
    paintFindOverlay(ctx, highlights, active, palette.colors)
    if (selection.ranges.length) {
      const records = overlayRecords(entry.metrics, pane, profile)
      // Past the per-cell cap the membership is coalesced into pixel groups, never dropped.
      const coarse = records ? null : coarseSelectionRecords(selection, entry.metrics, pane, scroll.zoom * dpr)
      incomplete ||= Boolean(coarse?.incomplete)
      const geometry = records
        ? gridSelectionOverlay({ contains: at => selectionContains(selection, at) }, records, pane, scroll.zoom * dpr)
        : gridSelectionOverlay({ contains: () => true }, coarse!.records, pane, scroll.zoom * dpr)
      paintGridSelectionOverlay(ctx, gridGeometryToViewport(geometry, origin, scroll.zoom, bias), dpr, palette.colors)
    }
    if (pinned) ctx.restore()
    }
    setFindOverflowNotice(findRefusal)
    setSelectionIncomplete(selection.ranges.length ? incomplete : false)
    report()
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [scroll, selection, page, activeHit, viewport, dpr, identityKey, loadTick, palette.key])

  // Keep the native scroller on the window's physical segment (Go To, keys, recenter).
  const syncing = useRef(false)
  // The window the latest native scroll event produced. Committing it must not
  // write the scroller back: the user may have scrolled further while the commit
  // was pending, and writing the older position would revert that motion (its own
  // scroll event then arrives as an echo and is dropped), losing every other step.
  const nativeWindow = useRef<ScrollWindow | null>(null)
  useLayoutEffect(() => {
    const el = scrollerRef.current
    if (!el || !scroll) return
    if (scroll === nativeWindow.current) return
    if (Math.abs(el.scrollLeft - scroll.physicalPosition.x) >= 0.5 || Math.abs(el.scrollTop - scroll.physicalPosition.y) >= 0.5) {
      syncing.current = true
      el.scrollLeft = scroll.physicalPosition.x
      el.scrollTop = scroll.physicalPosition.y
    }
  }, [scroll])
  const onScroll = () => {
    const el = scrollerRef.current
    if (!el || !entry || !scroll) return
    if (syncing.current) { syncing.current = false; if (Math.abs(el.scrollLeft - scroll.physicalPosition.x) < 0.5 && Math.abs(el.scrollTop - scroll.physicalPosition.y) < 0.5) return }
    const next = scrollPhysicalTo(scroll, entry.metrics, viewport, { x: el.scrollLeft, y: el.scrollTop })
    // A recentered window moved its physical segment: that one must be written.
    nativeWindow.current = Math.abs(next.physicalPosition.x - el.scrollLeft) < 0.5 && Math.abs(next.physicalPosition.y - el.scrollTop) < 0.5 ? next : null
    setWindow(activeSheetId, next)
  }

  // ---- zoom: Ctrl/Cmd+wheel, pinch and keys, about an anchor ----
  const zoomTo = (next: ScrollWindow | null) => { if (next && scroll && next !== scroll) setWindow(activeSheetId, next) }
  const scrollRef = useRef({ scroll, entry, viewport, activeSheetId })
  scrollRef.current = { scroll, entry, viewport, activeSheetId }
  // Stage 4a (S4 §6.5): wheel and pinch zoom on a stream. During the gesture the last presented pane is CSS-scaled
  // (the window keeps its step zoom, so nothing is requested at an off-step zoom); at its end the live zoom settles to
  // the nearest step, about the gesture's last anchor.
  const [gestureTransform, setGestureTransform] = useState<string | null>(null)
  const streamGesture = useRef<{ base: ScrollWindow; live: ScrollWindow; anchor: { x: number; y: number }; timer?: ReturnType<typeof setTimeout> } | null>(null)
  const showGesture = (base: ScrollWindow, live: ScrollWindow) => {
    const s = live.zoom / base.zoom
    const tx = (base.logicalOrigin.x - live.logicalOrigin.x) * live.zoom, ty = (base.logicalOrigin.y - live.logicalOrigin.y) * live.zoom
    setGestureTransform(`matrix(${s}, 0, 0, ${s}, ${tx}, ${ty})`)
  }
  const settleGesture = () => {
    const gesture = streamGesture.current
    if (!gesture) return
    streamGesture.current = null
    clearTimeout(gesture.timer)
    setGestureTransform(null)
    const { entry: sheetEntry, viewport: size, activeSheetId: sheetId } = scrollRef.current
    if (!sheetEntry) return
    setWindow(sheetId, zoomSheetAt(gesture.live, sheetEntry.metrics, size, nearestZoomStep(gesture.live.zoom), gesture.anchor))
  }
  const settleGestureRef = useRef(settleGesture)
  settleGestureRef.current = settleGesture
  useEffect(() => () => clearTimeout(streamGesture.current?.timer), [])
  const streamRef = useRef(stream)
  streamRef.current = stream
  useEffect(() => {
    const el = scrollerRef.current
    if (!el) return
    const onWheel = (event: WheelEvent) => {
      if (!event.ctrlKey && !event.metaKey) return
      event.preventDefault()
      const { scroll: current, entry: sheetEntry, viewport: size, activeSheetId: sheetId } = scrollRef.current
      if (!current || !sheetEntry) return
      const bounds = el.getBoundingClientRect()
      const deltaY = event.deltaMode === 1 ? event.deltaY * 16 : event.deltaMode === 2 ? event.deltaY * size.height : event.deltaY
      const anchor = { x: event.clientX - bounds.left, y: event.clientY - bounds.top }
      if (streamRef.current) {
        const gesture = streamGesture.current ?? { base: current, live: current, anchor }
        const live = wheelSheetZoom(gesture.live, sheetEntry.metrics, size, { deltaY, ctrlKey: event.ctrlKey, metaKey: event.metaKey }, anchor)
        gesture.live = live
        gesture.anchor = anchor
        streamGesture.current = gesture
        showGesture(gesture.base, live)
        clearTimeout(gesture.timer)
        gesture.timer = setTimeout(() => settleGestureRef.current(), STREAM_ZOOM_SETTLE_MS)
        return
      }
      const next = wheelSheetZoom(current, sheetEntry.metrics, size, { deltaY, ctrlKey: event.ctrlKey, metaKey: event.metaKey }, anchor)
      if (next !== current) setWindow(sheetId, next)
    }
    el.addEventListener('wheel', onWheel, { passive: false })
    return () => el.removeEventListener('wheel', onWheel)
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [entry !== null])
  const pointers = useRef(new Map<number, { x: number; y: number }>())
  const pinch = useRef<{ start: ScrollWindow; distance: number; anchor: { x: number; y: number } } | null>(null)
  const local = (event: { clientX: number; clientY: number }) => {
    const bounds = scrollerRef.current?.getBoundingClientRect()
    return { x: event.clientX - (bounds?.left ?? 0), y: event.clientY - (bounds?.top ?? 0) }
  }
  const pinchState = () => {
    const [a, b] = [...pointers.current.values()]
    return { distance: Math.hypot(a.x - b.x, a.y - b.y), anchor: { x: (a.x + b.x) / 2, y: (a.y + b.y) / 2 } }
  }
  const onPointerDown = (event: React.PointerEvent) => {
    if (event.pointerType !== 'touch') return
    pointers.current.set(event.pointerId, local(event))
    if (pointers.current.size === 2 && scroll) pinch.current = { start: scroll, ...pinchState() }
  }
  const onPointerMove = (event: React.PointerEvent) => {
    if (!pointers.current.has(event.pointerId)) return
    pointers.current.set(event.pointerId, local(event))
    const gesture = pinch.current
    if (pointers.current.size !== 2 || !gesture || !entry) return
    event.preventDefault()
    const now = pinchState()
    const live = pinchSheetZoom(gesture.start, entry.metrics, viewport, gesture.distance, now.distance, gesture.anchor, now.anchor)
    if (stream) {
      streamGesture.current = { base: gesture.start, live, anchor: now.anchor }
      showGesture(gesture.start, live)
      return
    }
    zoomTo(live)
  }
  const onPointerEnd = (event: React.PointerEvent) => {
    pointers.current.delete(event.pointerId)
    if (pointers.current.size < 2) {
      if (pinch.current && stream) settleGesture()
      pinch.current = null
    }
  }
  const zoomBy = (direction: 1 | -1) => { if (entry && scroll) zoomTo(keyboardSheetZoom(scroll, entry.metrics, viewport, direction)) }
  const resetZoom = () => { if (entry && scroll) zoomTo(setScrollZoom(scroll, entry.metrics, viewport, 1, { x: viewport.width / 2, y: viewport.height / 2 })) }

  const onKeyDown = (event: React.KeyboardEvent) => {
    const mod = event.metaKey || event.ctrlKey, key = event.key.toLowerCase()
    if (mod && key === 'f') { event.preventDefault(); inputRef.current?.focus(); inputRef.current?.select(); return }
    // A stream prints the server's static units (its start is a no-op when print is not allowed).
    if (stream && mod && key === 'p') { event.preventDefault(); props.remoteChrome?.print(); return }
    if (key === 'escape' && copyPending) { event.preventDefault(); cancelCopy(); announce(plain('sheet.copyCanceled')); return }
    if (allowCopy && mod && key === 'c' && ((event.target as HTMLElement).hasAttribute?.('data-officeview-grid') || event.target === event.currentTarget)) { event.preventDefault(); void copyGrid(); return }
    if (!allowCopy && mod && key === 'c') { event.preventDefault(); return }
    if (!allowPrint && mod && key === 'p') { event.preventDefault(); return }
    if (allowPrint && mod && key === 'p') { event.preventDefault(); void preparePrint(); return }
    // Zoom keys belong to the grid/viewer, never to inputs or header controls.
    const target = event.target as HTMLElement
    if (!(target === event.currentTarget || target.hasAttribute?.('data-officeview-grid')) || mod || event.altKey) return
    if (event.key === '+' || event.key === '=') { event.preventDefault(); zoomBy(1) }
    else if (event.key === '-') { event.preventDefault(); zoomBy(-1) }
    else if (event.key === '0') { event.preventDefault(); resetZoom() }
  }

  // Ctrl/Cmd+wheel anywhere over the viewer (headers, navigator, search and zoom
  // controls) never zooms the browser page; React's wheel listeners are passive,
  // so this one is native, on the outer wrapper that also holds the controls.
  const rootRef = useRef<HTMLDivElement | null>(null)
  // DOM a child commits on its own (a popup's value list arriving through its
  // own state) is charged when it lands, not at the next parent render: one
  // MutationObserver callback per task re-counts the viewer's elements by class.
  useLayoutEffect(() => {
    const el = rootRef.current
    if (!el || typeof MutationObserver === 'undefined') return
    const observer = new MutationObserver(() => { if (live.current && el.isConnected) mainLedger.set('dom', 'grid', heldDomBytes(domClassBytes(domClassCounts(el)))) })
    observer.observe(el, { childList: true, subtree: true })
    return () => observer.disconnect()
  }, [mainLedger, live])
  // Once per mount: is officeview.css loaded? (spec §5, R10)
  useEffect(() => { if (wrapperRef.current) warnIfStylesMissing(wrapperRef.current) }, [])
  useEffect(() => {
    const el = wrapperRef.current
    if (!el) return
    const suppress = (event: WheelEvent) => { if (event.ctrlKey || event.metaKey) event.preventDefault() }
    el.addEventListener('wheel', suppress, { passive: false })
    return () => el.removeEventListener('wheel', suppress)
  }, [])

  // ---- printing (spec §11.5): the S2.3 budgeted static pages, never the bare pane ----
  // Ctrl/Cmd+P prepares one static unit per sheet through getPaintables (which
  // refuses oversized sheets with a typed notice instead of truncating), paints
  // them into print-only canvases, prints, and releases them afterwards. A print
  // started from the browser menu shows an explicit print-only notice instead of
  // an unlabeled viewport subset.
  // Aggregate admission: the units' backing stores together must fit the bitmap
  // budget left beside the pane surfaces (tiles are released first); units that do
  // not fit are replaced by an explicit "omitted" notice, never silently dropped.
  // Every publication re-checks its request token, permission and mount (§10.1).
  const [printPages, setPrintPages] = useState<ReadonlyArray<{ name: string; page: Paintable | null; scale: number; refusedImages: number }> | null>(null)
  const printLease = useRef<PaintableArray | null>(null)
  const [printPivotNote, setPrintPivotNote] = useState<'sheet.pivotPrintAll' | 'sheet.pivotPrint' | null>(null)
  const printToken = useRef(0)
  /** The PDF print in flight or on show: aborted by the next print, a withdrawn permission and unmount. */
  const printJob = useRef<AbortController | null>(null)
  const allowPrintRef = useRef(allowPrint)
  allowPrintRef.current = allowPrint
  const printLeaseUnhold = useRef<(() => void) | null>(null)
  const releasePrint = () => { setPrintPages(null); setPrintReserved(0); printLease.current?.dispose(); printLease.current = null; printLeaseUnhold.current?.(); printLeaseUnhold.current = null }
  const printRemote = async () => {
    const base = frameOf(), host = globalThis.document, sheetEntry = entry
    if (!remote || !base || !sheetEntry || !host.defaultView) { announce(plain('sheet.printLargeFile')); return }
    const token = ++printToken.current
    const [surface, pager] = await Promise.all([import('../paged/printDocument').catch(() => null), import('./remotePrint').catch(() => null)])
    if (token !== printToken.current || !allowPrintRef.current || remote.isClosed) return
    if (!surface || !pager) { announce(plain('sheet.printFailed')); return }
    const sheetId = activeSheetId, store = remote.store(sheetId), metrics = sheetEntry.metrics
    const layout = remote.layout(sheetId)
    const { frozen: _frozen, watermark, plan: _plan, pending: _pending, ...frame } = base
    const plans = new WorkerViewportPlans(remote)
    const resized = !sizesOf(sheetId).empty
    const pages = pager.remotePrintPages({
      sheet: { ...sheetEntry.sheet, ...(layout.page?.setup ? { pageSetup: layout.page.setup } : {}), ...(layout.page?.margins ? { pageMargins: layout.page.margins } : {}) }, metrics, used: layout.used, profile, watermark,
      frameAt: (box, scale) => ({
        ...frame, origin: { x: box.x, y: box.y }, viewport: { width: box.width, height: box.height }, zoom: 1, dpr: scale,
        plan: tilePlanSource({ store, metrics, scale, identity: frame.identity, extent: frame.extent, plans, resized }),
        pending: (inner: LogicalCellBox, visible: boolean) => store.pendingIn(metrics, inner, scale, !visible),
      }),
      pendingIn: (box, scale) => store.pendingIn(metrics, box, scale, false),
      beginFrame: () => remote.beginPageFrame(),
      createCanvas: () => host.createElement('canvas'),
    })
    if (!pages) { plans.dispose(); announce({ id: 'core.tooLarge', failed: true, line: () => tooLargeText(latestCoreText.current) }); return }
    printJob.current?.abort()
    const job = printJob.current = new AbortController()
    // Reading the pages from the worker takes a while: say so until the print dialog is up, then take the line back.
    const preparing = plain('sheet.printPreparing')
    let failed = false
    const fail = () => { failed = true; if (!job.signal.aborted) announce(plain('sheet.printFailed')) }
    announce(preparing)
    try {
      await surface.printDocument(pages, host.body, { signal: job.signal, ...(props.title !== undefined ? { title: props.title } : {}), onNotice: fail })
    } catch { fail() }
    finally { plans.dispose(); if (!failed && !job.signal.aborted) announce(null) }
  }
  const preparePrint = async () => {
    if (!allowPrintRef.current) return
    // Static print needs every cell on the main thread; a worker-backed workbook never has them.
    // A worker-backed workbook has no cells on the main thread: its active sheet prints the way the screen is drawn.
    if (remote) { await printRemote(); return }
    const token = ++printToken.current
    // Held until these pages are released: a shaper replaced meanwhile is not disposed under them.
    const printShaper = activeShaper
    if (printShaper) printShapers.current.push(printShaper)
    let unheld = false
    const unhold = () => {
      if (unheld || !printShaper) return
      unheld = true
      printShapers.current.splice(printShapers.current.indexOf(printShaper), 1)
      sweepRetiredShapers()
    }
    const cfPrintOwner = doc.sheets.some(sheet => sheet.conditionalFormatting) ? JSON.stringify(ownerRef.current()) : undefined
    const loader = props.printLoader ?? preparePrintUnits
    let pages: Awaited<ReturnType<typeof loader>>
    // Print never runs a pivot session (§7.10): a changed pivot prints as saved, its saved definition over its saved cells.
    const changed = doc.sheets.some((sheet, index) => sheet.pivotTables !== savedPivotDefs[index])
    // Ruling S3-AL: so do its dependents. The formula cells Task 31 recomputed print their saved values, and the charts
    // it refilled their saved models, so the paper never shows a saved pivot beside live numbers that read it.
    const savedCells = savedDependentCells(doc)
    // Its linked charts print as saved too: each live chart model maps back to the saved one it replaced.
    const savedChart = new Map<ChartModel, ChartModel>()
    let dependentsSaved = Boolean(savedCells)
    for (const [node, saved] of savedDependentCharts) if (node.content?.kind === 'xlsxChart' && node.content.chart && node.content.chart !== saved) { savedChart.set(node.content.chart, saved); dependentsSaved = true }
    // A pivot chart's saved model (captured before any refill) wins over a dependent refill's snapshot of the same chart.
    for (const { sheet, name, charts } of savedPivotCharts.values()) linkedPivotCharts(doc, sheet, name).forEach((live, k) => { const saved = charts[k]; if (saved && saved !== live) savedChart.set(live, saved) })
    setPrintPivotNote(dependentsSaved ? 'sheet.pivotPrintAll' : changed ? 'sheet.pivotPrint' : null)
    const printed = changed || savedChart.size || savedCells ? { ...doc, sheets: doc.sheets.map((sheet, index) => {
      const drawings = savedChart.size ? withSavedCharts(sheet.drawings, savedChart) : sheet.drawings
      const savedOfSheet = savedCells?.get(sheet)
      const rows = savedOfSheet ? withSavedCells(sheet.rows, savedOfSheet) : sheet.rows
      if (sheet.pivotTables === savedPivotDefs[index] && drawings === sheet.drawings && rows === sheet.rows) return sheet
      return { ...sheet, ...(drawings !== sheet.drawings ? { drawings } : {}), ...(rows !== sheet.rows ? { rows } : {}), ...(sheet.pivotTables !== savedPivotDefs[index] ? { pivotTables: savedPivotDefs[index], pivotRegions: savedPivotRegions[index], regionStyles: undefined, regionStylesResolved: false } : {}) }
    }) } : doc
    try { pages = await loader(printed, {
      ...(markKey ? { watermark } : {}), ...(fontKey ? { fallbackFonts } : {}), ...(printShaper ? { shaper: printShaper } : {}), ...(officeMath ? { officeMath } : {}), text: () => latestSource.current, profile, imageCache: imageCacheFor(), chartOwner: doc, chartParent, assetLoader: loadAssets, allowed: () => allowPrintRef.current,
    })     } catch (error) {
      if (token === printToken.current && allowPrintRef.current) announce(errorNotice(error, 'sheet.printFailed'))
      unhold()
      return
    }
    if (token !== printToken.current || !allowPrintRef.current) { pages.dispose(); unhold(); return }
    if (cfPrintOwner !== undefined && cfPrintOwner !== JSON.stringify(ownerRef.current())) {
      pages.dispose()
      unhold()
      announce(plain('sheet.printChanged'))
      return
    }
    // Where the browser prints PDFs, the sheets go out as one PDF from a hidden frame of their own, as paper pages
    // (each sheet's own paper, margins and scale, broken between rows and columns). Nothing of the host page is
    // printed, and a page is drawn and released one at a time, so no sheet is left out for memory. A phone or a
    // tablet prints the same pages as images from that frame. Elsewhere (a desktop browser set not to show PDFs)
    // the print-only canvases below still print with the host page.
    const host = globalThis.document
    const surface = host.defaultView ? await import('../paged/printDocument').catch(() => null) : undefined
    // The wait can outlast this print: a newer one, or a withdrawn permission, ends it here with its lease returned.
    if (token !== printToken.current || !allowPrintRef.current) { pages.dispose(); unhold(); return }
    // The print chunk did not load: say so. The host page is never printed in place of the sheets' own frame.
    if (surface === null) { pages.dispose(); unhold(); announce(plain('sheet.printFailed')); return }
    if (surface && host.defaultView && surface.printsFromFrame(host.defaultView)) {
      printJob.current?.abort()
      const job = printJob.current = new AbortController()
      const note = dependentsSaved ? 'sheet.pivotPrintAll' : changed ? 'sheet.pivotPrint' : null
      // Pictures left out for the image memory budget are named, sheet by sheet: the printout is not complete.
      const missing = (pages.refusedImages ?? []).flatMap((n, index) => n > 0 ? [{ n, index, name: doc.sheets[index]?.name ?? '' }] : [])
      if (pages.some(page => page.refusal?.length)) announce({ id: 'core.tooLarge', failed: true, line: () => tooLargeText(latestCoreText.current) })
      else if (missing.length) announce({ id: 'sheet.printPictures', failed: true, line: t => missing.map(m => t('sheet.printPictures', { name: m.name || t('sheet.unnamed', { n: m.index + 1 }), n: m.n })).join(' ') })
      else if (note) announce(plain(note))
      try {
        await surface.printDocument(pages, host.body, { signal: job.signal, ...(props.title !== undefined ? { title: props.title } : {}), onNotice: () => { if (!job.signal.aborted) announce(plain('sheet.printFailed')) } })
      } catch { if (!job.signal.aborted) announce(plain('sheet.printFailed')) }
      finally { pages.dispose(); unhold() }
      return
    }
    // Admission against the CURRENT pane geometry (a resize may have landed during
    // the await): print stores + pane surfaces + the pool's minimum tiles <= budget.
    rendererRef.current?.cache.invalidate(() => true)
    const { viewport: current, dpr: scale } = latestGeometry.current
    let remaining = BITMAP_BUDGETS[profile] - paneSurfaceBytes(current, scale) - 2 * TILE_BYTES
    let reserved = 0
    if (pages.some(page => page.refusal?.length)) announce({ id: 'core.tooLarge', failed: true, line: () => tooLargeText(latestCoreText.current) })
    const units = pages.map((page, index) => {
      // Crisp print: PRINT_SCALE device pixels per spec px when that store fits
      // (budget and axis ceiling), else 1x; neither fits → omitted with a notice.
      const bytesAt = (scale: number) => page.spec.widthPx * scale * page.spec.heightPx * scale * 4
      const fits = (scale: number) => bytesAt(scale) <= remaining && Math.max(page.spec.widthPx, page.spec.heightPx) * scale <= PRINT_MAX_AXIS
      const scale = fits(PRINT_SCALE) ? PRINT_SCALE : fits(1) ? 1 : 0
      if (scale) { remaining -= bytesAt(scale); reserved += bytesAt(scale) }
      return { name: doc.sheets[index]?.name ?? '', page: scale ? page : null, scale: scale || 1, refusedImages: pages.refusedImages?.[index] ?? 0 }
    })
    printLease.current?.dispose()
    printLease.current = pages
    printLeaseUnhold.current?.()
    printLeaseUnhold.current = unhold
    // Reserve before the stores exist: the pool and pane admission shrink first.
    setPrintReserved(reserved)
    setPrintPages(units)
  }
  const printRefs = useRef<Array<HTMLCanvasElement | null>>([])
  const instance = useId()
  useLayoutEffect(() => {
    if (!printPages) { yieldPrint(instance); return }
    const token = printToken.current
    // One unit at a time: each admitted store is sized and painted in turn.
    printPages.forEach((unit, index) => {
      const canvas = printRefs.current[index]
      if (!unit.page || !canvas) return
      sizeCanvas(canvas, unit.page.spec.widthPx * unit.scale, unit.page.spec.heightPx * unit.scale)
      const ctx = canvas.getContext('2d')
      if (ctx) { ctx.setTransform(unit.scale, 0, 0, unit.scale, 0, 0); unit.page.paint(ctx) }
    })
    if (token === printToken.current && allowPrintRef.current) { claimPrint(instance); window.print?.() }
  }, [printPages])
  useEffect(() => {
    if (!allowPrint) return
    window.addEventListener('afterprint', releasePrint)
    const host = globalThis.document
    const media = host.createElement('style')
    media.setAttribute('data-officeview-sheet-print-media', '')
    media.textContent = sheetPrintCss(instance)
    host.head.appendChild(media)
    return () => {
      // Permission withdrawn or unmounted: any in-flight preparation is now stale.
      printToken.current++
      printJob.current?.abort(); printJob.current = null
      window.removeEventListener('afterprint', releasePrint)
      media.remove()
      yieldPrint(instance)
      releasePrint()
    }
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [allowPrint])

  // Print guard while this viewer is mounted: hides this viewer (its outer
  // wrapper, so the floating chrome too) and never another, allowed viewer.
  useEffect(() => {
    if (allowPrint) return
    const host = globalThis.document
    const guard = host.createElement('style')
    guard.setAttribute('data-officeview-print-guard', '')
    guard.textContent = `@media print{[data-officeview-sheet-instance="${instance}"]{display:none!important}}`
    host.head.appendChild(guard)
    return () => guard.remove()
  }, [allowPrint, instance])

  const onGridChange = (transition: GridTransition) => {
    // Stage 4a: a stream without text ops selects nothing; only the window may move. A 4b stream selects as local does.
    if (stream && !streamText) { if (transition.window !== scroll) setWindow(activeSheetId, transition.window); return }
    cancelCopy()
    session.setSelection(activeSheetId, transition.selection)
    selectionCommitted(activeSheetId)
    announce(transition.announcement)
    setInspection(undefined)
    let nextWindow = transition.window
    if (entry && nextWindow !== scroll && transition.selection.active) {
      const nextGutter = gutterOf(entry, nextWindow)
      // Re-fit the step at the new gutter width only: a frozen sheet must not
      // take the explicit Go To/Find body top-left policy here (that would jump).
      if (nextGutter !== gutter) nextWindow = scrollIntoView(nextWindow, { metrics: entry.metrics, viewport: viewportOf(nextGutter), view: { ...entry.view, selection: transition.selection } }, transition.selection.active)
    }
    if (nextWindow !== scroll) setWindow(activeSheetId, nextWindow)
    else rerender()
  }
  const onNavigate = (request: NavigatorRequest) => {
    if (!entry || !scroll) return
    const state = session.get(activeSheetId)
    const result = navigateSelection(state.selection, entry.metrics, request, entry.view)
    announce(selectionNotice(result.announcement))
    // A stream has no cell to inspect (its store rejects every read).
    if (result.kind === 'hidden' && stream) { if (streamText) announce(plain('sheet.streamHiddenCells')); return }
    if (result.kind === 'hidden') { inspectHidden(activeSheetId, result.target, result.hiddenReason ?? 'authored-hidden'); return }
    setInspection(undefined)
    let moved = scrollNavigateTo(scroll, { metrics: entry.metrics, viewport, view: { ...entry.view, selection: result.selection } }, request, state.selection.active)
    const nextGutter = gutterOf(entry, moved.window)
    if (nextGutter !== gutter) moved = scrollNavigateTo(scroll, { metrics: entry.metrics, viewport: viewportOf(nextGutter), view: { ...entry.view, selection: result.selection } }, request, state.selection.active)
    cancelCopy()
    // A 4a stream's Go To scrolls only: it selects nothing.
    if (!stream || streamText) { session.setSelection(activeSheetId, result.selection); selectionCommitted(activeSheetId) }
    setWindow(activeSheetId, moved.window)
  }
  // ---- view-only row/column resizing (spec §5.6) ----
  // One commit per gesture: the active sheet's session size changes, the tiles
  // its paint can reach are dropped, and the rebuilt entry (new geometry, new
  // window) repaints and re-lays-out everything that depends on geometry.
  const dropTiles = (sheetId: string, region: { axis: 'x' | 'y'; from: number } | null) => {
    rendererRef.current?.cache.invalidate(key => {
      if (key.identity.sheetId !== sheetId) return false
      if (!region) return true
      const box = tileLogicalBox(key.col, key.row, key.zoom, key.dpr)
      return region.axis === 'x' ? box.x + box.width > region.from : box.y + box.height > region.from
    })
  }
  // Stage 4b (P11, P12a): a stream's sizes are the server's. One `sheet-resize` is in flight per viewer; steps made
  // meanwhile (key repeat) fold into one pending target, the latest winning, sent when the reply lands. A fit is two
  // ops (`sheet-fit`, then `sheet-resize`). `resize` applies the server's answer itself: the view and its viewGen move,
  // and the entry is rebuilt on the re-render that follows, so nothing here sizes the geometry.
  interface StreamResizeJob extends AxisLine { sheetId: string; index: number; size?: number; fit?: { pane: LogicalCellBox; regions: LogicalCellBox[] }; reset?: true }
  const streamResizes = useRef<{ inFlight: StreamResizeJob | null; pending: StreamResizeJob | null }>({ inFlight: null, pending: null }).current
  const streamResizeFailure = (job: StreamResizeJob, error: unknown): SheetNotice | undefined => {
    const code = (error as { code?: unknown } | null)?.code
    if (code === 'closed' || (error as { name?: unknown } | null)?.name === 'AbortError') return undefined
    if (code === 'rate-limited') return streamFailure(error)
    if (job.reset) return plain('sheet.sizesNotReset')
    return keptSizeNotice(job, code === 'view-state-limit' ? 'tooMany' : code === 'coverage-unknown' ? 'notInMode' : code === 'hidden-target' ? 'hidden' : job.fit ? 'notFitted' : 'notResized')
  }
  const sendStreamResize = (job: StreamResizeJob) => {
    const ops = streamText
    if (!ops) return
    if (streamResizes.inFlight) { streamResizes.pending = job; return }
    streamResizes.inFlight = job
    const axis = job.column ? 'col' as const : 'row' as const
    void (async () => {
      try {
        const size = job.fit ? await ops.fit({ sheetId: job.sheetId, axis, index: job.index, pane: job.fit.pane, regions: job.fit.regions }) : job.size!
        const answer = await ops.resize(job.reset ? { sheetId: job.sheetId, reset: true } : { sheetId: job.sheetId, axis, index: job.index, size })
        if (!live.current) return
        announce('reset' in answer.change ? plain('sheet.sizesReset') : sizedNotice(job, answer.change.size, RESIZE_LIMITS[axis], Boolean(job.fit)))
        rerender()
      } catch (error) {
        // A refused step drops the steps folded behind it: they were relative to a size the server did not take.
        streamResizes.pending = null
        const notice = live.current ? streamResizeFailure(job, error) : undefined
        if (notice) announce(notice)
      } finally {
        streamResizes.inFlight = null
        const next = streamResizes.pending
        streamResizes.pending = null
        if (next && live.current) sendStreamResize(next)
      }
    })()
  }
  const resizeStream = (request: ResizeRequest) => {
    if (!entry || !scroll) return
    const sheetId = activeSheetId, metrics = entry.metrics, column = request.kind === 'column'
    const slot = column ? -1 : metrics.order.sourceToDisplay(request.index)
    const at: AxisLine = { column, name: column ? columnToLetters(request.index) : String(slot + 1) }
    const current = column ? metrics.cols.size(request.index) : metrics.rows.size(slot)
    if (!(current > 0)) { announce(keptSizeNotice(at, 'hidden')); return }
    if (request.fit) {
      sendStreamResize({ sheetId, ...at, index: request.index, fit: { pane: visibleLogicalViewport(scroll, viewport), regions: paneLogicalBoxes(scroll.frozen, scroll.logicalOrigin, scroll.zoom, viewport).reverse() } })
      return
    }
    // A step continues from the target already asked for (in flight or pending), not from the size shown.
    const target = (job: StreamResizeJob | null) => job && job.sheetId === sheetId && job.column === column && job.index === request.index ? job.size : undefined
    const base = target(streamResizes.pending) ?? target(streamResizes.inFlight) ?? current
    sendStreamResize({ sheetId, ...at, index: request.index, size: clampSize(column ? 'col' : 'row', request.size ?? base + (request.delta ?? 0)) })
  }
  const resizeLine = (request: ResizeRequest) => {
    if (!entry || !scroll) return
    if (stream) { resizeStream(request); return }
    const sheetId = activeSheetId, metrics = entry.metrics
    const column = request.kind === 'column'
    const slot = column ? -1 : metrics.order.sourceToDisplay(request.index)
    const at: AxisLine = { column, name: column ? columnToLetters(request.index) : String(slot + 1) }
    const current = column ? metrics.cols.size(request.index) : metrics.rows.size(slot)
    if (!(current > 0)) { announce(keptSizeNotice(at, 'hidden')); return }
    let size: number
    if (request.fit) {
      // A per-fit measurement owner, charged while it runs and dropped after (§12.4).
      let heldHeap = 0, heldNative = 0
      const fit = createFitMeasure({ sheet: entry.sheet, ...(activeShaper ? { shaper: activeShaper } : {}), admit: ({ heap, native }) => {
        if (mainLedger.bytes - heldHeap - heldNative + heap + native > MAIN_THREAD_BUDGETS[budgetProfile]) return false
        mainLedger.set('layout', 'resize-measure', heldHeap = heap)
        mainLedger.set('canvasText', 'resize-measure', heldNative = native)
        return true
      } })
      try {
        size = autoFitSize(request.kind, request.index, {
          geometry: entry.geometry, sheet: entry.sheet, pane: visibleLogicalViewport(scroll, viewport), regions: paneLogicalBoxes(scroll.frozen, scroll.logicalOrigin, scroll.zoom, viewport).reverse(), measure: fit.measure, allocation: fit.allocation, ...(fit.layoutHeight ? { layoutHeight: fit.layoutHeight } : {}),
          knownRows: limit => remote ? remote.store(sheetId).knownRows(limit) : entry.sheet.rows.slice(0, limit).map(row => row.index),
          ...(remote ? { styleOf: (index: number) => remote.styleOf(index) } : {}),
        })
      } catch (error) {
        if (!(error instanceof AutoFitRefusedError)) throw error
        announce(keptSizeNotice(at, 'fitMemory'))
        return
      } finally { mainLedger.release('layout', 'resize-measure'); mainLedger.release('canvasText', 'resize-measure') }
    } else size = request.size ?? current + (request.delta ?? 0)
    const sizes = sizesOf(sheetId), axis = column ? 'col' : 'row'
    const previousSize = sizes.get(axis, request.index)
    const prospective = sizes.preview(axis, request.index, size)
    if (!prospective) { announce(keptSizeNotice(at, 'tooMany')); return }
    const applied = (column ? prospective.cols : prospective.rows).get(request.index)!
    const sized = sizedNotice(at, applied, RESIZE_LIMITS[axis], Boolean(request.fit))
    if (previousSize === applied) { announce(sized); return }
    const region = resizeRegion(entry.geometry, request.kind, request.index)
    const candidate = admitCandidate(sheetId, prospective, { memory: keptSizeNotice(at, 'noMemory'), impossible: impossibleSizeNotice(at, applied) }, shown => (column ? shown.cols.size(request.index) : shown.rows.size(shown.order.sourceToDisplay(request.index))) === applied)
    if (!candidate) return
    sizes.set(axis, request.index, applied)
    publishEntry(candidate, sizes.gen)
    announce(sized)
    dropTiles(sheetId, region)
    rerender()
  }
  /**
   * Admission of a session-size rebuild (§12.4): the candidate is built off to
   * the side and measured with the entry's own charge functions; that exact
   * amount, plus the semantic DOM the new geometry reveals, must fit beside
   * everything the ledger holds now (the current entry stays held until the
   * next display commits). A candidate that does not fit, or does not show the
   * size, is discarded unpublished and the refusal is announced.
   */
  const admitCandidate = (sheetId: string, sizes: SessionSizes, refusals: { memory: SheetNotice; impossible?: SheetNotice } | null, represents: (metrics: ProjectedSheetMetrics) => boolean): Candidate | null => {
    const budget = MAIN_THREAD_BUDGETS[budgetProfile], current = entries.get(sheetId)!
    const refuse = () => { if (refusals) announce(refusals.memory); return null }
    // 1. Provisional reservation BEFORE construction: an upper bound of what
    //    building the candidate allocates, derived from its inputs alone.
    const upper = constructionUpperBytes(sheetId, current, sizes)
    if (mainLedger.bytes + upper > budget) return refuse()
    mainLedger.set('geometry', 'resize-candidate', upper)
    let candidate: Candidate | null = null
    try {
      const prepared = prepareEntry(sheetId, sizes)
      if ('candidate' in prepared) candidate = prepared.candidate
    } finally { if (!candidate) mainLedger.release('geometry', 'resize-candidate') }
    if (!candidate) return null
    if (!represents(candidate.built.metrics)) { mainLedger.release('geometry', 'resize-candidate'); if (refusals?.impossible) announce(refusals.impossible); return null }
    // 2. Exact admission: the candidate's measured charge plus the semantic DOM
    //    it reveals, beside everything held now. Repaint memory (layout records,
    //    formatted text) is admitted per record where it is built (LayoutCache
    //    batches, §12.4), never predicted here.
    const growth = Math.max(0, semanticDomBytes(candidate.built.metrics) - semanticDomBytes(current.metrics))
    if (mainLedger.bytes - upper + candidate.bytes + growth > budget) { mainLedger.release('geometry', 'resize-candidate'); return refuse() }
    // 3. Commit: the provisional reservation is released first, then the repaint
    //    growth is reserved (until chargeMain measures it) and the caller
    //    charges the exact candidate: the ledger never holds both reservations.
    mainLedger.release('geometry', 'resize-candidate')
    domReservation.current = growth
    mainLedger.set('dom', 'resize-reservation', growth)
    return candidate
  }
  /** Upper bound of what building a session-size candidate allocates (§12.4),
   * from its inputs only: both axes (segments per authored/hidden/session
   * interval, temporary normalization copies included), the row projection
   * with every permuted band dense (20 B/row) and its sections, the resident
   * cell and merge index or the paged merge index, repositioned drawing copies
   * with their placement axes, and a refreshed visibility mask when the
   * structure changed (authored mask, intersection and their copies). */
  const constructionUpperBytes = (sheetId: string, current: SheetEntry, sizes: SessionSizes): number => {
    let rowIntervals = 0, colIntervals = 0, drawingCount = 0
    if (remote) {
      const layout = remote.layout(sheetId)
      rowIntervals = layout.rowOverrides.length + layout.hidden.length
      colIntervals = layout.colOverrides.length + (layout.hiddenCols?.length ?? 0)
      drawingCount = remote.drawings(sheetId).drawings.length
    } else {
      for (const row of current.sheet.rows) if (row.heightPt !== undefined || row.customHeight || row.hidden) rowIntervals++
      colIntervals = current.sheet.cols.length
      drawingCount = current.sheet.drawings?.length ?? 0
    }
    const axis = axisUpperBytes
    const rows = rowIntervals + sizes.rows.size, cols = colIntervals + sizes.cols.size
    let projection = (2 * current.view.order.bands.length + 2 * rows + 8) * 176
    for (const band of current.view.order.bands) projection += 20 * (band.r1 - band.r0 + 1) + 12
    const drawings = drawingCount ? drawingCount * SIZED_DRAWING_BYTES + 2 * (axis(rows) + axis(cols)) : 0
    const index = (remote ? 0 : current.geometry.cellIndexBytes ?? 0) + current.geometry.merges.estimatedBytes
    const structureChanged = remote !== null && remote.merges(sheetId).gen !== current.structureGen
    const mask = structureChanged ? 4 * (Math.ceil(current.metrics.rows.logicalCount / 32) * 4 + 8192) : 0
    return axis(rows) + axis(cols) + projection + drawings + index + mask
  }
  /** Semantic DOM a geometry shows in the current pane (GridSemantics rows,
   * cells, headers and resize handles), in the dom ledger's class bytes. */
  const semanticDomBytes = (metrics: ProjectedSheetMetrics): number => {
    if (!scroll) return 0
    const pane = visibleLogicalViewport(scroll, viewport)
    const rows = metrics.rows.visibleBetween(pane.y, pane.y + pane.height).count, cols = metrics.cols.visibleBetween(pane.x, pane.x + pane.width).count
    const limits = profile === 'M' ? { cells: 10_000, lines: 2048 } : { cells: 20_000, lines: 4096 }
    if (rows * cols >= limits.cells || rows + cols >= limits.lines) return domClassBytes({ cell: 0, header: 8, other: 2 })
    return domClassBytes({ cell: 2 * rows * cols, header: 3 * rows + 8 * cols, other: 2 * rows + cols })
  }
  const domReservation = useRef(0)
  const streamSized = (sheetId: string) => { const sizes = streamText!.sizes(sheetId); return sizes.rows.size + sizes.cols.size > 0 }
  const resetSizes = () => {
    if (stream) { if (streamText && streamSized(activeSheetId)) sendStreamResize({ sheetId: activeSheetId, name: '', column: false, index: 0, reset: true }); return }
    const sheetId = activeSheetId, sizes = sizesOf(sheetId)
    if (sizes.empty) return
    const candidate = admitCandidate(sheetId, NO_SESSION_SIZES, { memory: plain('sheet.sizesNoMemory') }, () => true)
    if (!candidate) return
    sizes.reset()
    publishEntry(candidate, sizes.gen)
    dropTiles(sheetId, null)
    announce(plain('sheet.sizesReset'))
    rerender()
  }
  const resized = Boolean(activeSheetId && (stream ? streamText && streamSized(activeSheetId) : !sizesOf(activeSheetId).empty))
  // The name box shows the active cell in the chosen address space: a display slot maps back through the row order.
  const activeCellA1 = entry && activeCell
    ? formatA1(addressSpace === 'display' ? { row: entry.metrics.order.sourceToDisplay(activeCell.row), col: activeCell.col } : activeCell)
    : ''
  // P15 (S4 §6.11): the stream notices. A 4a stream always says text is unavailable; a 4b one while copy or a11y is
  // off (this widens S3 item 10's "both"), and an author-hidden sheet says so while it is shown.
  // The header sort and filter menus: local and paged sheets, and (4c, P16) a stream whose session serves `sheetSort`.
  const sortFilterMenus = {
    onSortCycle: (col: number, shift: boolean) => void sortCycle(col, shift), onFilter: (col: number, invoker: HTMLElement) => { setPopup({ kind: 'filter', col, invoker }) }, onSortDialog: (col: number, invoker: HTMLElement) => { setPopup({ kind: 'sort', col, invoker }) },
  }
  const streamNotices: string[] = stream ? [
    props.remoteChrome && (!streamText || !allowCopy || streamA11yMode === 'off') ? props.remoteChrome.textUnavailable : '',
    streamText && activeSheetId && streamText.wireLayout(activeSheetId).authorHidden ? t('sheet.streamAuthorHidden') : '',
    props.remoteChrome?.macros ? coreText('core.macros') : '',
    props.remoteChrome?.python === true ? coreText('core.python') : props.remoteChrome?.python ?? '',
  ].filter(Boolean) : []

  const onSheetChange = (sheetId: string) => {
    if (!sheetIds.includes(sheetId)) return
    cancelCopy()
    entryFor(sheetId)
    setInspection(undefined)
    session.activate(sheetId)
    setActiveSheetId(sheetId)
  }

  // ---- viewer controller link (controller/sheet.ts) ----
  /**
   * The CF text scope of a controller read. A scope missing for any reason but "no rules here" (a generation that moved
   * while the workbook settles, a failed preparation) is retried, then fails the read: never base text in place of what
   * the person sees.
   */
  const controllerScope = async (sheetEntry: SheetEntry, sheetId: string, rects: SourceRect[], signal: AbortSignal, budget: FormatBudget): Promise<EffectiveFormatScope | undefined> => {
    for (let attempt = 0; attempt < CONTROLLER_CF_ATTEMPTS; attempt++) {
      let empty = false
      const scope = remote
        ? await prepareRemoteScope(sheetId, rects, signal, budget, undefined, () => { empty = true })
        : await prepareResidentScope(sheetEntry.sheet, rects, signal, budget)
      if (signal.aborted) { scope?.dispose(); throw new DOMException('the read was cancelled', 'AbortError') }
      if (scope || empty) return scope
    }
    throw new Error('the conditional formats of the sheet could not be prepared')
  }
  /**
   * A worker-backed sheet's table and pivot styles are what the painter applies now. Asking starts their load, and
   * first the sheet's structure load: until it completes, the layout that says whether the sheet has any is a placeholder.
   */
  const controllerStylesReady = (sheetId: string) => {
    // A stream's server formats the text, so it has no local styles to wait for: only the sheet's layout (asking starts
    // its load), which says what is used and visible.
    if (stream) {
      if (layoutRetries.current.has(sheetId)) return false
      if (stream.loadState(sheetId).completeness !== 'loading') return true
      void stream.activate(sheetId)
      return false
    }
    if (!remote) return true
    if (remote.loadState(sheetId).completeness === 'loading') return false
    const layout = remote.layout(sheetId)
    return (!layout.hasRegionStyles || regionStylesSettled(remote.regionStyles(sheetId))) && (!layout.hasPivotDisplay || regionStylesSettled(remote.pivotDisplay(sheetId)))
  }
  /**
   * A tiles-mode stream's read: one server copy op (the person's copy, audited and counted) of the rectangle clipped to
   * the used extent and to `max` visible cells, its TSV mapped back to source cells by the visible rows and columns.
   * The view (viewGen, visible rows and columns) is read in the tick the op is sent, and again after its answer: a view
   * that moved, or a TSV of another shape, is not-ready, never shifted refs. Rejects with the controller's error.
   */
  const streamRead = async (ops: NonNullable<typeof streamText>, sheetId: string, rect: Parameters<SheetBridge['readCells']>[1], max: number, signal: AbortSignal): ReturnType<SheetBridge['readCells']> => {
    const refuse = (error: ViewerError['error'], message: string): ViewerError => ({ error, message })
    const load = ops.loadState(sheetId)
    if (load.completeness !== 'complete') throw refuse('not-ready', `the sheet's layout has not loaded${load.failure ? ` (${load.failure})` : ''}; try again`)
    // A sorted view shows source rows out of order: a source rectangle is not one block of it.
    if (ops.view(sheetId).order.bands.length) throw refuse('sorted-view', 'the sheet is sorted in the view, so a range is not one block of it; clear the sort first')
    const area = () => {
      const e = entryFor(sheetId), layout = ops.wireLayout(sheetId)
      const clip = clipSheetArea(rect, layout.used, row => e.view.visibility.visible(e.view.order.sourceToDisplay(row)), col => e.metrics.cols.size(col) > 0, max)
      return { viewGen: layout.viewGen, ...clip }
    }
    const before = area()
    if (!before.rows.length) return { cells: [], truncated: before.truncated }
    const first = { row: before.rows[0]!, col: before.cols[0]! }
    const selection: GridSelection = {
      active: first, anchor: first,
      ranges: [{ rows: { kind: 'intervals', intervals: [{ r0: first.row, r1: before.rows[before.rows.length - 1]! }] }, cols: [{ c0: first.col, c1: before.cols[before.cols.length - 1]! }] }],
    }
    // The op is the person's copy (audited, counted): never sent once the controller's permission is gone.
    if (props.remoteChrome?.copyAllowed && !props.remoteChrome.copyAllowed()) throw refuse('text-unavailable', 'copying is not allowed for this document, so its text cannot be read')
    let tsv: string
    try { tsv = await ops.copy(sheetId, selection) } catch (error) { throw viewerErrorOf(error) }
    if (signal.aborted) throw new DOMException('the read was cancelled', 'AbortError')
    const after = area()
    const same = (a: number[], b: number[]) => a.length === b.length && a.every((x, i) => x === b[i])
    if (after.viewGen !== before.viewGen || !same(after.rows, before.rows) || !same(after.cols, before.cols)) throw refuse('not-ready', 'the sheet view changed during the read; try again')
    const cells = sheetCellsOf(tsv, before.rows, before.cols)
    if (!cells) throw refuse('not-ready', "the server's text does not match the sheet's view; try again")
    return { cells, truncated: before.truncated }
  }
  /** Displayed text of the non-empty cells of `rect` that the person can see, row-major, as copy formats them. */
  const controllerRead: SheetBridge['readCells'] = async (sheetId, rect, max, signal) => {
    if (stream) {
      if (!streamText) throw { error: 'not-supported', message: 'this stream does not serve sheet text' } satisfies ViewerError
      return streamRead(streamText, sheetId, rect, max, signal)
    }
    // Never base formats in place of a table or pivot style still loading, or evicted during the read.
    const stale = () => new Error('the table and pivot styles of the sheet are still loading')
    if (!controllerStylesReady(sheetId)) throw stale()
    const sheetEntry = entryFor(sheetId)
    const styled = sheetEntry.sheet
    // The read uses this entry's order and mask across awaits.
    const release = holds.extra(sheetEntry)
    const budget = mainFormatBudget(mainLedger, MAIN_THREAD_BUDGETS[budgetProfile])
    const hasCf = remote ? remote.layout(sheetId).hasConditionalFormatting === true : !!sheetEntry.sheet.conditionalFormatting?.rules.length
    const store = withUnavailableFormulas(source.store(sheetId))
    const stamp = store.stamp
    const cells: Array<{ row: number; col: number; text: string }> = []
    const unavailable: Array<{ row: number; col: number }> = []
    const result = (truncated: boolean) => ({ cells, ...(unavailable.length ? { unavailable } : {}), truncated })
    const stop = () => { if (signal.aborted) throw new DOMException('the read was cancelled', 'AbortError') }
    const range = { r0: rect.top, r1: rect.bottom, c0: rect.left, c1: rect.right }
    try {
      // A resident sheet's table and pivot layer is built when its assets load, which a never-shown sheet's have not.
      if (!remote && sheetHasRegionStyles(styled) && !styled.regionStylesResolved) {
        await ensureTableStyleEngine([styled], signal)
        stop()
        if (!styled.regionStylesResolved) throw stale()
      }
      // A store may end an iteration with a continuation cursor (contracts §4.1): follow it, as find does.
      let cursor: string | undefined
      for (;;) {
        let next: string | undefined
        for await (const page of store.scanPopulated({ range, limit: FIND_SCAN_LIMIT, ...(cursor !== undefined ? { cursor } : {}) }, { signal, stamp })) {
          stop()
          if (page.error) throw new Error(page.error.message)
          if (page.completeness !== 'complete') throw new Error('the sheet is still loading')
          if (page.stamp.valueGen !== stamp.valueGen) throw new Error('the sheet changed during the read')
          next = page.nextCursor
          const seen = page.items.filter(cell => sheetEntry.view.visibility.visible(sheetEntry.view.order.sourceToDisplay(cell.row)) && sheetEntry.metrics.cols.size(cell.col) > 0)
          const shown = seen.filter(cell => !cell.unavailable)
          const scope = !shown.length || !hasCf ? undefined : await controllerScope(sheetEntry, sheetId, coverCellsToRects(shown), signal, budget)
          try {
            stop()
            if (sheetEntry.sheet !== styled) throw stale()
            for (const cell of seen) {
              if (cell.unavailable) {
                if (cells.length + unavailable.length === max) return result(true)
                unavailable.push({ row: cell.row, col: cell.col })
                continue
              }
              const base = styleForCell(sheetEntry, { ...cell, style: cellAt(sheetEntry, cell)?.style })
              const text = cellDisplayText(sheetEntry.sheet, { value: cell.value, style: scope?.effectiveStyle(cell.row, cell.col, base) ?? base })
              if (!text) continue
              if (cells.length + unavailable.length === max) return result(true)
              cells.push({ row: cell.row, col: cell.col, text })
            }
          } finally { scope?.dispose() }
        }
        if (next === undefined) return result(false)
        if (next === cursor) throw new Error('the sheet read made no progress')
        cursor = next
      }
    } finally { release() }
  }
  const controllerReveal = (sheetId: string, row: number, col: number) => {
    if (sheetId !== activeSheetId || !entry || !scroll) return
    const request: NavigatorRequest = { addressSpace: 'source', at: { row, col } }
    if (navigateSelection(session.get(sheetId).selection, entry.metrics, request, entry.view).kind === 'hidden') return
    onNavigate(request)
  }
  const controllerInView = (sheetId: string, row: number, col: number): boolean => {
    if (sheetId !== activeSheetId || !entry || !scroll) return false
    const box = entry.metrics.sourceCellToLogical({ row, col })
    if (!box || box.width <= 0 || box.height <= 0) return false
    const regions = paneRegions(scroll.frozen, scroll.logicalOrigin, scroll.zoom, viewport)
    return regions.some(region => {
      const pane = regions.length > 1
        ? { x: region.origin.x + region.clip.x / scroll.zoom, y: region.origin.y + region.clip.y / scroll.zoom, width: region.clip.width / scroll.zoom, height: region.clip.height / scroll.zoom }
        : visibleLogicalViewport(scroll, viewport)
      return box.x < pane.x + pane.width && box.x + box.width > pane.x && box.y < pane.y + pane.height && box.y + box.height > pane.y
    })
  }
  const controllerRef = props.controllerRef
  const hub = controllerRef ? hubOf(controllerRef) : null
  /** A stream's sheet layouts asked for again by the controller after a failed load: the call waits for the answer. */
  const layoutRetries = useRef(new Set<string>())
  const controllerReload = (sheetId: string) => {
    if (!stream || layoutRetries.current.has(sheetId) || stream.loadState(sheetId).completeness !== 'incomplete') return
    layoutRetries.current.add(sheetId)
    void stream.activate(sheetId).then(() => { layoutRetries.current.delete(sheetId); hub?.notify() })
  }
  // One epoch per mounted viewer (the wrapper remounts it for each document and source), and one more when a stream's
  // session ends: a held controller then hears one document event, and its calls answer document-changed.
  // A viewer mounted over a stream already closed is ended from its first publish: one epoch, one document event.
  const [controllerEpoch] = useState(() => ({ n: hub ? ++hub.epoch : 0, ended: !!stream?.isClosed }))
  const publishedBridge = useRef<SheetBridge | null>(null)
  // The source is closed when the session ends, never on unmount (RemoteSheetView's streamShellFor).
  useEffect(() => {
    if (!stream || !hub) return
    const end = () => {
      if (!stream.isClosed || controllerEpoch.ended) return
      controllerEpoch.ended = true
      controllerEpoch.n = ++hub.epoch
      hub.notify()
    }
    end()
    return stream.subscribe(end)
  }, [stream, hub, controllerEpoch])
  useLayoutEffect(() => {
    if (!controllerRef || !hub) return
    const bridge: SheetBridge = {
      type: 'sheet',
      get epoch() { return controllerEpoch.n },
      sheets: () => sheetTabs,
      activeSheet: () => activeSheetId,
      activate: onSheetChange,
      activeCell: () => session.get(activeSheetId).selection.active ?? undefined,
      // A stream's permission is read live from its manifest: never the value of the last render.
      copyAllowed: () => (stream && props.remoteChrome?.copyAllowed ? props.remoteChrome.copyAllowed() : allowCopy),
      ...(stream ? { sheetText: () => !!streamText, ended: () => controllerEpoch.ended || stream.isClosed, reload: controllerReload } : {}),
      readCells: controllerRead,
      stylesReady: controllerStylesReady,
      reveal: controllerReveal,
      cellInView: controllerInView,
      query: () => query,
      queryRev: () => typed.current.rev,
      setQuery: (text) => { if (text !== typed.current.text) typeQuery(text) },
      searchSettled: () => query.length === 0 || settledGeneration === searchGen.current,
      // A controller's answers stay in English.
      searchError: () => searchFailureIn(say(EN, sheetText)),
      hits: () => (page?.hits ?? []).map(hit => ({ sheetId: hit.sheetId, row: hit.source.row, col: hit.source.col, text: hit.text, start: hit.start, end: hit.end })),
      totalKnown: () => page?.totalKnown,
      complete: () => !!page?.complete,
      activeHit: () => activeHit,
      // The reveal effect runs on a change only: an active hit asked for again is revealed here.
      setActiveHit: (index) => {
        const hit = page?.hits[index]
        if (!hit) return
        if (index === activeRef.current && pageRef.current === page) { goToHit(hit); return }
        activeRef.current = index
        setActiveHit(index)
      },
      subscribe: hub.subscribe,
    }
    controllerRef.current = publishedBridge.current = bridge
    hub.notify()
    return () => { if (controllerRef.current === bridge) controllerRef.current = null }
  })
  // On unmount a waiting controller call hears that this viewer's bridge is gone; a newer viewer's stays.
  useEffect(() => () => {
    if (!controllerRef || !hub) return
    if (controllerRef.current === publishedBridge.current) controllerRef.current = null
    hub.notify()
  }, [controllerRef, hub])

  const zoom = scroll?.zoom ?? 1
  // A phone (coarse pointer, pane under MENU_ZOOM_PANE_PX): the docked group would push Find to a third toolbar row,
  // so the zoom controls move into More sheet actions, with the same names (S2-R11). Pinch zoom is unchanged.
  const menuZoom = showZoomControls && touchControls && pane.width < MENU_ZOOM_PANE_PX
  const zoomProps = { zoom, onIn: () => zoomBy(1), onOut: () => zoomBy(-1), onReset: resetZoom, atFit: zoom <= SHEET_MIN_ZOOM }
  // The canvases' CSS size is the one CSS scale of the pane (a stream at a fractional dpr: the bucket surface onto CSS
  // px); a stream zoom gesture in progress adds its transform to that same one layer.
  const canvasStyle: CSSProperties = { position: 'absolute', left: 0, top: 0, width: viewport.width, height: viewport.height, pointerEvents: 'none', ...(gestureTransform ? { transform: gestureTransform, transformOrigin: '0 0' } : {}) }
  // Ghost actions with an icon and a label; a coarse pointer shows them icon-only at 44px (the kit's coarse floor),
  // the label staying in the accessible name through an sr-only span.
  const toolbarBtn = `${buttonCls('ghost')} ov:shrink-0 ov:disabled:text-muted`
  const toolbarLabel = 'ov:coarse:sr-only'
  return (
    // The outer wrapper is the host's flex item: it fills a sized flex-column host;
    // an unsized host gets the default 400px pane. Chrome motion only (spec §6.4).
    <MotionRoot>
    <div ref={wrapperRef} data-officeview-sheet-instance={instance} {...themeRootProps(look.theme, instance, look.accent)} data-ov-locale={interfaceLocale} style={{ position: 'relative', display: 'flex', flexDirection: 'column', minHeight: 0, flex: '1 1 auto', ...accentVars(look.accent, look.customAccent) }}>
      <div
        ref={rootRef}
        className={props.className}
        role="region"
        aria-label={t('sheet.viewer')}
        data-officeview-root=""
        data-officeview-sheet-mode=""
        tabIndex={-1}
        onKeyDown={onKeyDown}
        onCopyCapture={event => { if (!allowCopy) event.preventDefault(); else if ((event.target as HTMLElement).hasAttribute?.('data-officeview-grid')) { event.preventDefault(); void copyGrid() } }}
        onContextMenu={allowCopy ? undefined : event => event.preventDefault()}
        style={{
          background: props.background ?? 'var(--ov-color-backdrop)', display: 'flex', flexDirection: 'column', minHeight: 0, flex: '1 1 auto',
          WebkitUserSelect: allowCopy ? undefined : 'none', userSelect: allowCopy ? undefined : 'none', ...props.style,
        }}
      >
        <div data-officeview-sheet-screen="" style={{ display: 'flex', flexDirection: 'column', minHeight: 0, flex: '1 1 auto' }}>
        {/* One row whenever it fits: the name box and Find shrink to their floors first, then the row wraps (a phone's
            44 px targets, or a narrow pane with a search status, cannot fit one row), never overflowing sideways. */}
        {props.showToolbar !== false && (
          <div data-officeview-ui="identity-bar" data-officeview-chrome="" lang={interfaceLocale} className={`${IDENTITY_BAR} ov:gap-3 ov:px-4 ov:h-14 ov:coarse:h-12 ov:coarse:px-3`}>
            <Mark />
            {props.title && <span data-testid="officeview-title" lang={interfaceLocale && ''} title={props.title} className="ov:min-w-0 ov:shrink ov:truncate ov:font-medium">{props.title}</span>}
            <ExtensionTag name={props.title} kind="sheet" />
            {/* In a narrow pane the chip gives its room to the title and the Appearance button. */}
            {!(pane.width > 0 && pane.width < 360) && <ViewOnly />}
            <span className="ov:flex-1" />
            {props.showAppearance !== false && <AppearanceMenu look={look} />}
          </div>
        )}
        <div data-officeview-ui="sheet-toolbar" lang={interfaceLocale} className="ov:bg-chrome ov:border-b ov:border-border ov:flex ov:flex-wrap ov:items-center ov:gap-1 ov:px-2 ov:py-1 ov:min-w-0 ov:min-h-[calc(var(--ov-control-height)+12px)] ov:coarse:min-h-14">
        <SheetNavigator documentId={docId} activeSheetId={activeSheetId} activeCell={activeCellA1} space={addressSpace} onNavigate={onNavigate} onNotice={announce} disabled={!entry} />
        {!dockZoom && <div role="separator" aria-orientation="vertical" className="ov:w-px ov:h-5 ov:mx-1 ov:shrink-0 ov:bg-border" />}
        <div data-officeview-ui="sheet-actions" className="ov:flex ov:items-center ov:gap-1 ov:shrink-0">
          {/* A stream's Copy is the server's (4b), and is absent while copy is off. */}
          {(stream ? streamText && allowCopy : true) && (
            <button type="button" className={toolbarBtn} disabled={!allowCopy || !selection.ranges.length || copyPending} onClick={() => void copyGrid()}>
              <Icon icon={Copy} name="copy" size={14} />
              <span className={toolbarLabel}>{t('sheet.copySelection')}</span>
            </button>
          )}
          {copyPending && (
            <button type="button" className={toolbarBtn} onClick={cancelCopy}>
              {t('sheet.cancelCopy')}
            </button>
          )}
          {allowPrint && (
            <button type="button" className={toolbarBtn} onClick={() => void preparePrint()}>
              <Icon icon={Printer} name="printer" size={14} />
              <span className={toolbarLabel}>{controlText('controls.print')}</span>
            </button>
          )}
          {stream ? props.remoteChrome?.toolbar : null}
          {(activePivots ? activePivots.length > 0 && activePivots.some(def => !def.disableFieldList) : Boolean(remote && remote.layout(activeSheetId).hasPivotDisplay)) ? <button type="button" className={`${toolbarBtn} ov:aria-expanded:bg-hover`} aria-expanded={fieldListPivot !== null} onClick={event => {
            if (fieldListPivot !== null) { setFieldListPivot(null); requestAnimationFrame(() => fieldListInvoker?.focus()) }
            else if (pivotController) void pivotController.showFieldList(activeIndex, selectedFieldListPivot, event.currentTarget)
          }}>{t('sheet.pivotFields')}</button> : null}
          {activePivotDataCell && pivotController && (
            <button
              type="button"
              className={toolbarBtn}
              onClick={event => {
                void pivotController.showValueSettings(activeIndex, activePivotDataCell.pivot, activePivotDataCell.dataIndex, event.currentTarget)
              }}
            >
              {t('sheet.pivotSettingsMore')}
            </button>
          )}
        </div>
        <div aria-hidden="true" className="ov:flex-1" />
        {showZoomControls && dockZoom && !menuZoom && !popup && <DockedZoomControls {...zoomProps} touch={touchControls} />}
        {showSearch && (
          <div data-officeview-ui="sheet-search" className="ov:flex ov:items-center ov:justify-end ov:grow ov:basis-[min-content] ov:min-w-0 ov:max-w-full">
            <SearchBar variant="inline" inputRef={inputRef} query={query} onQuery={typeQuery} count={matchCount} active={activeHit < 0 ? -1 : pageOffset + activeHit}
              countLabel={countLabel} note={searchNote}
              failure={!page ? searchFailure : undefined}
              indexing={searching} onPrev={() => void stepHit(-1)} onNext={() => void stepHit(1)} />
          </div>
        )}
        <Menu label={t('sheet.moreActions')} align="end" trigger={trigger => (
          <button type="button" {...trigger} aria-label={t('sheet.moreActions')} disabled={!entry} className={buttonCls('ghost', 'icon')}>
            <Icon icon={Ellipsis} name="ellipsis" size={16} />
          </button>
        )}>
          {menuZoom && <>
            <MenuLabel>{controlText('controls.zoom')}</MenuLabel>
            <MenuItem onSelect={zoomProps.onOut} disabled={zoomProps.atFit} icon={<Icon icon={Minus} name="minus" size={14} />}>{controlText('controls.zoomOut')}</MenuItem>
            <MenuItem onSelect={zoomProps.onReset} icon={<Icon icon={RotateCcw} name="rotate-ccw" size={14} />} description={textSource?.f.percent(zoom)}>{controlText('controls.zoomReset')}</MenuItem>
            <MenuItem onSelect={zoomProps.onIn} icon={<Icon icon={Plus} name="plus" size={14} />}>{controlText('controls.zoomIn')}</MenuItem>
            <MenuSeparator />
          </>}
          <MenuLabel>{t('sheet.addresses')}</MenuLabel>
          <MenuRadioGroup label={t('sheet.space')} value={addressSpace} onChange={setAddressSpace} options={[{ value: 'display', label: t('sheet.displayed') }, { value: 'source', label: t('sheet.original') }]} />
          {/* A stream's sizes are the server's: a 4a stream has none to reset; a 4b one resets through sheet-resize. */}
          {(!stream || streamText) && <>
            <MenuSeparator />
            <MenuItem onSelect={resetSizes} disabled={!resized} icon={<Icon icon={RotateCcw} name="rotate-ccw" size={14} />} description={t('sheet.resetSizesHint')} descriptionVisible={false}>{t('sheet.resetSizes')}</MenuItem>
          </>}
        </Menu>
        </div>
        {/* The parent §15 notice, once (S4 §6.11; P15: on 4b while copy or a11y is off), and an author-hidden sheet's. */}
        {stream && (props.remoteChrome || streamNotices.length) ? <div role="status" data-officeview-notice="" lang={interfaceLocale} className="ov:bg-chrome ov:text-muted ov:text-xs ov:px-3">{streamNotices.map((text, i) => <span key={text}>{i ? ` ${text}` : text}</span>)}</div> : null}
        <div data-officeview-sheet-body="" style={{ position: 'relative', display: 'flex', flex: '1 1 auto', minHeight: 0, minWidth: 0 }}>
        <div ref={paneRef} data-testid="officeview-sheet-pane" style={{ position: 'relative', flex: `1 1 ${FALLBACK_PANE.height}px`, minHeight: 0, minWidth: 0, overflow: 'hidden', background: '#ffffff' }}>
          {entry && scroll && (
            <GridSemantics fill statusSlot={statusSlot} gutter={gutter} owner={identity} projection={entry.metrics} view={entry.view} selection={selection} window={scroll} viewport={viewport}
              body={entry.body} onChange={onGridChange} status={{ records: { ...snapshot(activeSheetId).records, completeness: loadState?.completeness ?? 'complete' }, countMode: 'body', loadReport: { status: 'ready', notices: [...notices, ...pivotNotices, ...fontNotices, ...(shaperState?.notice ? [t(shaperState.notice)] : []), ...pagedDrawingNotices, ...(activeSparklines ? sparklineNotices(activeSparklines).map(detail => t('sheet.notice', { detail })) : []), ...chartNotices(textSource, activeCharts)], ...(loadState?.failure ? { errors: [loadFailureText(t, loadState.failure, loadState.code)] } : {}) } }}
              {...(stream ? streamText ? { positionsOnly: !streamCells, onResize: resizeLine, ...(stream.sortOps ? sortFilterMenus : {}) } : { positionsOnly: true, selectable: false } : {
                onResize: resizeLine, ...sortFilterMenus,
              })} pendingSortColumn={sortPending?.col ?? null} onNotice={announce}
              popup={popup?.kind === 'pivot' ? pivotUi && pivotController ? { invoker: popup.invoker, close: closePopup, anchor: 'invoker', label: popup.request.kind === 'valueSettings' ? t('sheet.pivotSettings') : pivotMenuLabel(pivotController, popup.request) ?? t('sheet.pivotField'), ...(popup.request.anchor ? { anchorElement: popup.request.anchor } : {}), content: <pivotUi.PivotMenu controller={pivotController} request={popup.request} owner={identity} onClose={closePopup} onNotice={announce} /> } : undefined
                : popup && controls ? { invoker: popup.invoker, close: closePopup, label: t(popup.kind === 'filter' ? 'sheet.columnFilter' : 'sheet.sort'), content: popup.kind === 'filter' ? <FilterDropdown owner={identity} client={controls.client} applied={entry.view.filter} appliedSort={entry.view.sort} col={popup.col} invoker={popup.invoker} typedConditions={stream ? stream.typedFilters : true} headerText={filterHeaderText} embedded onClose={closePopup} onApplied={() => rerender()} onNotice={announce} /> : <SortDialog owner={identity} client={controls.client} applied={entry.view.sort} col={popup.col} invoker={popup.invoker} embedded onClose={closePopup} onApplied={() => rerender()} onNotice={announce} /> } : undefined}
              cellControls={scroll && (props.macroLayer || (pivotUi && pivotController && activePivots?.length) || (pivotUi && slicerController && activeSlicerDrawings.length) || (pivotUi && timelineController && activeTimelineDrawings.length)) ? <>
                {props.macroLayer?.(activeIndex, scroll, viewport, entry.geometry.sizedDrawings)}
                {pivotUi && pivotController && activePivots?.length ? <pivotUi.PivotButtonLayer controller={pivotController} sheet={activeIndex} defs={activePivots} projection={entry.metrics} window={scroll} viewport={viewport} touch={touchControls}
                  cellText={pivotCellText} isFiltered={(cacheId, field) => slicerController?.isFieldFiltered(cacheId, field) ?? false} /> : null}
                {pivotUi && slicerController && activeSlicerDrawings.map(({ drawing, model }) => {
                  const box = slicerDrawingBox(drawing)
                  return box ? <pivotUi.SlicerLayer key={model.name} model={model} box={box} window={scroll} viewport={viewport} controller={slicerController}
                    invoker={rootRef.current?.querySelector<HTMLElement>('[role="grid"]') ?? undefined} /> : null
                })}
                {pivotUi && timelineController && activeTimelineDrawings.map(({ drawing, model }) => {
                  const box = slicerDrawingBox(drawing)
                  return box ? <pivotUi.TimelineLayer key={model.name} model={model} box={box} window={scroll} viewport={viewport} controller={timelineController}
                    invoker={rootRef.current?.querySelector<HTMLElement>('[role="grid"]') ?? undefined} /> : null
                })}
              </> : undefined}
              onCellControl={pivotUi && ((pivotController && activePivots?.length) || (slicerController && activeSlicerDrawings.length) || (timelineController && activeTimelineDrawings.length)) ? (at, action, grid) => {
                if (action === 'open' && timelineController && entry) {
                  const cell = entry.metrics.sourceCellToLogical(at)
                  const over = cell && activeTimelineDrawings.find(({ drawing }) => {
                    const box = slicerDrawingBox(drawing)
                    return box && cell.x < box.x + box.width && cell.x + cell.width > box.x && cell.y < box.y + box.height && cell.y + cell.height > box.y
                  })
                  if (over) {
                    const layer = [...(rootRef.current?.querySelectorAll<HTMLElement>('[data-officeview-ui="timeline-layer"]') ?? [])].find(node => node.dataset.timelineName === over.model.name)
                    const first = layer?.querySelector<HTMLButtonElement>('[data-timeline-index]')
                    if (first) { first.focus(); return true }
                  }
                }
                if (action === 'open' && slicerController && entry) {
                  const cell = entry.metrics.sourceCellToLogical(at)
                  const over = cell && activeSlicerDrawings.find(({ drawing }) => {
                    const box = slicerDrawingBox(drawing)
                    return box && cell.x < box.x + box.width && cell.x + cell.width > box.x && cell.y < box.y + box.height && cell.y + cell.height > box.y
                  })
                  if (over) {
                    const layer = [...(rootRef.current?.querySelectorAll<HTMLElement>('[data-officeview-ui="slicer-layer"]') ?? [])].find(node => node.dataset.slicerName === over.model.name)
                    const first = layer?.querySelector<HTMLButtonElement>('[data-slicer-item]:not(:disabled)')
                    if (first) { first.focus(); return true }
                  }
                }
                if (!pivotController || !activePivots?.length) return false
                // Ruling S3-J: the keyboard route to a cell's pivot control (focus returns to the grid).
                const found = pivotUi.controlsAt(activePivots, at.row, at.col)
                const drill = found.find(entry => entry.button.kind === 'expand' || entry.button.kind === 'collapse')
                const target = action === 'open' ? found.find(entry => entry.button.kind === 'filter' || entry.button.kind === 'page') : drill
                if (!target) {
                  if (action === 'open') {
                    const match = pivotCellMatch(activePivots, at.row, at.col)
                    if (match) {
                      void pivotController.showValueSettings(activeIndex, match.pivot, match.dataIndex, grid)
                      return true
                    }
                  }
                  return false
                }
                // The cell comes into view first, as the cursor does (PR #57: a cell under a frozen strip has no target).
                const shown = scrollIntoView(scroll, { metrics: entry.metrics, viewport, view: { ...entry.view, selection } }, at)
                if (shown !== scroll) setWindow(activeSheetId, shown)
                if (action !== 'open' && target.button.kind !== action) { announce(plain(action === 'expand' ? 'sheet.pivotExpanded' : 'sheet.pivotCollapsed')); return true }
                const anchor = rootRef.current?.querySelector<HTMLElement>(`[data-pivot-key="${target.pivot}:${at.row}:${at.col}"]`) ?? undefined
                void pivotController.activate(activeIndex, target.pivot, target.button, grid, anchor)
                return true
              } : undefined} warnings={[page && truncatedHits.has(page.hits) ? t('sheet.streamFindLimit', { n: FIND_MAX_HITS }) : '', resourceNotice, overflowNotice && memoryNotice(overflowNotice).line(t), findOverflowNotice && findOverflowNotice !== overflowNotice ? memoryNotice(findOverflowNotice).line(t) : '', assets && assets.sheetId === activeSheetId && assets.lease.refusedImages > 0 ? t('sheet.pictures', { n: assets.lease.refusedImages }) : '', assets && assets.sheetId === activeSheetId && assets.lease.chartsUnavailable ? t('sheet.chartsOff') : '', selectionIncomplete ? t('sheet.selectionPartial') : '', ...queried.warnings.map(notice => notice.line(t))].filter(Boolean)}
                announcement={[sortPending ? t('sheet.sorting', { col: columnToLetters(sortPending.col) }) : '', assets?.sheetId !== activeSheetId ? t('sheet.loading') : '', noticeText(queried.announcement, t, textSource), noticeText(announcement, t, textSource)].filter(Boolean).join(' ')} wrap={mayWrap(queried.announcement) || mayWrap(announcement)} inspection={inspection} profile={profile} label={t('sheet.gridNamed', { name: entry.sheet.name })}
              cellPresentation={stream ? streamCells ? at => {
                // P10: the server's text, cached under the sheet's viewGen; 'Loading…' while it is asked (the paged string).
                const text = streamCells.textAt(activeSheetId, streamViewGen, at)
                return text === undefined && streamCells.pending(activeSheetId, streamViewGen, at) ? loadingCell(t) : { text: text ?? '' }
              } : undefined : at => {
                const cell = cellAt(entry, at)
                if (!cell && remote && !remote.store(activeSheetId).isKnown(at)) return loadingCell(t)
                // The grid-facing text carries the reviewed CF descriptor so the
                // accessible name includes it; presentCell itself stays plain for
                // pivot text. No new tab stops: focus behavior is unchanged.
                // Unstored blank cells resolve their descriptor from the scope.
                let shown: { text: string; state?: 'error'; words?: SheetLine }
                if (!cell) {
                  const blankDesc = liveCfScope?.describe(at.row, at.col)
                  shown = blankDesc ? inWords(t, (words) => cfWords(words, blankDesc.facts)) : { text: '' }
                } else {
                  const presented = presentCell(cell, styleForCell(entry, cell))
                  const { description, ...rest } = presented
                  const value: SheetLine = (words) => rest.state === 'error' ? words('sheet.valueNoMemory') : rest.text
                  shown = description !== undefined ? { ...rest, ...inWords(t, (words) => withCfDescription(value(words), cfWords(words, description))) } : rest.state === 'error' ? { ...rest, ...inWords(t, value) } : rest
                }
                // Ruling S3-AM: a formula a pivot change left stale carries its mark and tooltip (resident only).
                const why = activeStaleCells?.get(at.row * MAX_COLS + at.col)
                const stale = why ? { ...shown, stale: t(STALE[why]) } : shown
                if (activeSlicerDrawings.length) {
                  const cellBox = entry.metrics.sourceCellToLogical(at)
                  const over = cellBox && activeSlicerDrawings.find(({ drawing }) => {
                    const box = slicerDrawingBox(drawing)
                    return box && cellBox.x < box.x + box.width && cellBox.x + cellBox.width > box.x && cellBox.y < box.y + box.height && cellBox.y + cellBox.height > box.y
                  })
                  if (over) return { ...stale, control: t('sheet.slicerCell', { name: over.model.caption ?? over.model.name }) }
                }
                if (activeTimelineDrawings.length) {
                  const cellBox = entry.metrics.sourceCellToLogical(at)
                  const over = cellBox && activeTimelineDrawings.find(({ drawing }) => {
                    const box = slicerDrawingBox(drawing)
                    return box && cellBox.x < box.x + box.width && cellBox.x + cellBox.width > box.x && cellBox.y < box.y + box.height && cellBox.y + cellBox.height > box.y
                  })
                  if (over) return { ...stale, control: t('sheet.timelineCell', { name: over.model.caption ?? over.model.name }) }
                }
                if (!pivotUi || !pivotWords || !pivotController || !activePivots?.length) return stale
                const expanded = pivotUi.expandedAt(activePivots, at.row, at.col)
                const control = pivotUi.cellControlDescription(pivotWords, pivotController, activeIndex, activePivots, at.row, at.col, pivotCellText)
                return { ...stale, ...(expanded !== undefined ? { expanded } : {}), ...(control ? { control } : {}) }
              }}>
              <canvas ref={baseRef} data-testid="officeview-sheet-base" style={canvasStyle} />
              <canvas ref={overlayRef} data-testid="officeview-sheet-overlay" style={canvasStyle} />
              {/* tabIndex -1: Chromium would make this scroller a second Tab stop inside the grid (spec §9.2: one Tab entry). */}
              <div ref={scrollerRef} data-testid="officeview-sheet-scroller" tabIndex={-1} onScroll={onScroll}
                onPointerDown={onPointerDown} onPointerMove={onPointerMove} onPointerUp={onPointerEnd} onPointerCancel={onPointerEnd}
                style={{ position: 'absolute', inset: 0, overflow: 'auto', touchAction: 'pan-x pan-y', overscrollBehavior: 'contain' }}>
                <div style={{ width: scroll.physicalExtent.width, height: scroll.physicalExtent.height }} />
              </div>
            </GridSemantics>
          )}
          <SheetChartDescriptions charts={activeCharts} />
          {/* The floating zoom controls anchor to the grid pane, so they sit at the grid's corner: above the worksheet tabs and clear of a docked field list. A modal popup (the mobile filter sheet) owns the bottom of the viewer. */}
          {showZoomControls && !dockZoom && !popup && <ZoomControls {...zoomProps} />}
        </div>
        {pivotUi && pivotController && fieldListState?.status === 'open' && fieldListState.model && !fieldListState.model.disableFieldList ? <pivotUi.PivotFieldList model={fieldListState.model} pivot={selectedFieldListPivot} pivotCount={activePivots?.length ?? 1} invoker={fieldListInvoker} verified={fieldListState.verified}
          onPivot={pivot => { setFieldListPivot(pivot); void pivotController.open(activeIndex, pivot) }} onApply={delta => pivotController.apply(activeIndex, selectedFieldListPivot, delta)} onClose={() => setFieldListPivot(null)} /> : null}
        </div>
        {/* The tabs are a row of their own under the pane: the pane's measured height already excludes them. */}
        <div className="ov:shrink-0">
          <SheetTabs sheets={sheetTabs} activeSheetId={activeSheetId} onSheetChange={onSheetChange} disabled={!entry} />
        </div>
        {/* The status line's row under the tabs, reserved from the first frame so the grid never moves when it fills. */}
        <div ref={setStatusSlot} data-officeview-ui="status-slot" className="ov:shrink-0 ov:bg-chrome" style={{ minHeight: STATUS_BAR_HEIGHT }} />
        </div>
        {allowPrint && (
          <div data-officeview-sheet-print="" aria-hidden="true">
            {!printPages && <p data-testid="officeview-sheet-print-notice" lang={interfaceLocale}>{t('sheet.printHint')}</p>}
            <div data-testid="officeview-sheet-print-pages">
              {printPages && printPivotNote && <p lang={interfaceLocale}>{t(printPivotNote)}</p>}
              {printPages?.map((unit, index) => unit.page
                ? <div key={index} style={index > 0 ? { breakBefore: 'page', pageBreakBefore: 'always' } : undefined}>
                    <h2 data-officeview-print-sheet-title="">{unit.name || t('sheet.unnamed', { n: index + 1 })}</h2>
                    {unit.page.refusal?.length ? <p lang={interfaceLocale}>{tooLargeText(coreText)}</p> : null}
                    {unit.refusedImages > 0 && <p lang={interfaceLocale}>{t('sheet.printPictures', { name: unit.name || t('sheet.unnamed', { n: index + 1 }), n: unit.refusedImages })}</p>}
                    <canvas ref={el => { printRefs.current[index] = el }} style={{ display: 'block', width: unit.page.spec.widthPx, maxWidth: '100%', height: 'auto' }} />
                  </div>
                : <p key={index} lang={interfaceLocale} style={index > 0 ? { breakBefore: 'page', pageBreakBefore: 'always' } : undefined}>{t('sheet.printOmitted', { name: unit.name || t('sheet.unnamed', { n: index + 1 }) })}</p>)}
            </div>
          </div>
        )}
      </div>
    </div>
    </MotionRoot>
  )
}

/** A display mask AND another (both display-space, same extent). */
function intersectVisibility(mask: RowVisibility, other: CompactRowVisibility): CompactRowVisibility {
  if (mask instanceof CompactRowVisibility && mask.logicalCount === other.logicalCount) {
    const words = new Uint32Array(other.words.length)
    for (let word = 0; word < words.length; word++) words[word] = mask.words[word] & other.words[word]
    return new CompactRowVisibility(other.logicalCount, words)
  }
  return createRowVisibility(other.logicalCount, slot => mask.visible(slot) && other.visible(slot))
}

/** Control-utility rule (spec §6.8): colour, background, padding and border as ov: utilities. */
const DOCKED = `${buttonCls('ghost', 'icon')} ov:shrink-0`
// The percentage needs more room than an icon.
const DOCKED_RESET = `${buttonCls('ghost', 'sm')} ov:shrink-0 ov:tabular-nums`
/** Below this pane width (CSS px) the zoom controls dock into the toolbar. */
const NARROW_PANE_PX = 600
/** On a coarse pointer below this pane width (CSS px) the zoom controls move into More sheet actions (S2-R11). */
const MENU_ZOOM_PANE_PX = 480
/** The zoom controls as a toolbar group (same names and test id as the floating
 * cluster); 44px targets on a coarse pointer (spec §9.3). */
function DockedZoomControls({ zoom, onIn, onOut, onReset, atFit, touch }: { zoom: number; onIn: () => void; onOut: () => void; onReset: () => void; atFit: boolean; touch: boolean }): ReactElement {
  const t = useText(controlWords), said = useContext(TextContext)
  const side = touch ? 44 : 28
  const btn: CSSProperties = { minWidth: side, minHeight: side }
  return <div role="group" aria-label={t('controls.zoom')} data-testid="officeview-zoom-controls" data-officeview-ui="sheet-zoom" className="ov:flex ov:items-center ov:gap-0.5 ov:shrink-0">
    <button type="button" onClick={onOut} aria-label={t('controls.zoomOut')} disabled={atFit} className={DOCKED} style={btn}><Icon icon={Minus} name="minus" size={14} /></button>
    <button type="button" onClick={onReset} aria-label={t('controls.zoomReset')} className={DOCKED_RESET} style={btn}><Tick k={Math.round(zoom * 100)}>{said?.f.percent(zoom)}</Tick></button>
    <button type="button" onClick={onIn} aria-label={t('controls.zoomIn')} className={DOCKED} style={btn}><Icon icon={Plus} name="plus" size={14} /></button>
  </div>
}

/** Source row intervals → display slot intervals under `order`. Outside permuted
 * bands slots equal source rows; inside a band each source row maps to its own
 * slot (a contiguous source run is not contiguous in display order). */
function displayIntervals(intervals: readonly SourceRowInterval[], order: RowOrder): SourceRowInterval[] {
  const bands = [...order.bands].sort((a, b) => a.r0 - b.r0)
  const slots: Array<[number, number]> = []
  for (const { r0, r1 } of intervals) {
    let at = r0
    for (const band of bands) {
      if (band.r1 < at || band.r0 > r1) continue
      if (band.r0 > at) slots.push([at, band.r0 - 1])
      const b1 = Math.min(r1, band.r1)
      for (let row = Math.max(at, band.r0); row <= b1; row++) { const slot = order.sourceToDisplay(row); slots.push([slot, slot]) }
      at = b1 + 1
      if (at > r1) break
    }
    if (at <= r1) slots.push([at, r1])
  }
  slots.sort((a, b) => a[0] - b[0])
  const merged: SourceRowInterval[] = []
  for (const [lo, hi] of slots) {
    const last = merged[merged.length - 1]
    if (last && lo <= last.r1 + 1) last.r1 = Math.max(last.r1, hi)
    else merged.push({ r0: lo, r1: hi })
  }
  return merged
}

/** Resize a backing store without an intermediate W_new x H_old surface: release
 * it first (0 bytes), then assign the admitted final dimensions (§12.4). */
function sizeCanvas(canvas: HTMLCanvasElement, width: number, height: number): void {
  if (canvas.width === width && canvas.height === height) return
  canvas.height = 0
  canvas.width = width
  canvas.height = height
}

/** Status qualifiers retained with a published find page (§§10.4, 11.4). */
function findNote(t: T<typeof sheetText>, page: FindPublication): string | undefined {
  const notes: string[] = []
  if (page.unavailableCount > 0) notes.push(t('sheet.findValues', { n: page.unavailableCount }))
  if (page.failures.length) notes.push(t('sheet.findFailures', { n: page.failures.length }))
  else if (page.incomplete.length) notes.push(t('sheet.findLoading'))
  return notes.length ? notes.join('; ') : undefined
}

/** Resolved used-data body for record counts (never the implicit million rows). */
function usedBody(sheet: XlsxSheet): SourceRowInterval | null {
  let r0 = Number.POSITIVE_INFINITY, r1 = -1
  for (const row of sheet.rows) {
    if (!row.cells.some(cell => cell.value !== null || cell.formula !== undefined)) continue
    r0 = Math.min(r0, row.index)
    r1 = Math.max(r1, row.index)
  }
  return r1 < 0 ? null : { r0, r1 }
}

/** The status-line saved-values notice: with nothing affected, the policy
 * statement alone (no "0 formulas … (file too large)"). */
function savedValuesMessage(status: { formulas: number | undefined; message: string | undefined } | undefined): string | undefined {
  return status?.message !== undefined && status.formulas === 0 ? SAVED_VALUES_STATUS : status?.message
}
/** That notice in the reader's language. A worker sends the count and the cause only inside its English sentence. */
function savedValuesText(source: TextSource | undefined, message: string): string {
  const t = say(source, sheetText)
  if (message === SAVED_VALUES_STATUS) return t('sheet.savedValues')
  const [, n, cause] = /— (\d+) formulas? not recalculated \((file too large|formula evaluation limit)\)/.exec(message) ?? []
  return n ? loaderNotice(source, { id: cause === 'file too large' ? 'errors.savedValues' : 'errors.savedValuesLimit', args: { n: Number(n) } }, message) : t('sheet.notice', { detail: message })
}
const tooLargeText = (t: T<typeof core>): string => `${t('core.tooLargeWhy')} ${t('core.tooLargeFix')}`

/** 1-based label of the last display row a window shows (its row-gutter width). */
function lastVisibleRowLabel(metrics: ProjectedSheetMetrics, window: ScrollWindow, height: number): number {
  const rows = metrics.rows.visibleBetween(window.logicalOrigin.y, window.logicalOrigin.y + height / window.zoom)
  let last = 0
  for (const run of rows.runs) last = Math.max(last, run.end + 1)
  return last || 1
}

/** A pivot menu's accessible name: its field's. */
function pivotMenuLabel(controller: PivotUi.PivotController, request: PivotUi.PivotMenuRequest): string | undefined {
  const state = controller.state(request.sheet, request.pivot)
  return state.status === 'open' ? state.model.fields.find(field => field.index === request.field)?.name : undefined
}

export function pivotCellMatch(defs: readonly import('../../xlsx/pivots/model').PivotTableDefinition[] | undefined, row: number, col: number): { pivot: number; dataIndex: number } | null {
  if (!defs) return null
  for (let pivot = 0; pivot < defs.length; pivot++) {
    const def = defs[pivot]!
    const rect = parseA1Range(def.location?.ref ?? '')
    if (!rect) continue
    if (row >= rect.r0 && row <= rect.r1 && col >= rect.c0 && col <= rect.c1) {
      const dataRow0 = rect.r0 + (def.location.firstDataRow ?? 1)
      const dataCol0 = rect.c0 + (def.location.firstDataCol ?? 1)
      const dataCount = def.dataFields?.length || 1
      let dataIndex = 0
      if (dataCount > 1) {
        if (def.colFields?.includes(-2)) {
          const item = def.colItems?.[col - dataCol0]
          dataIndex = item && item.i >= 0 && item.i < dataCount ? item.i : Math.max(0, (col - dataCol0) % dataCount)
        } else if (def.rowFields?.includes(-2)) {
          const item = def.rowItems?.[row - dataRow0]
          dataIndex = item && item.i >= 0 && item.i < dataCount ? item.i : Math.max(0, (row - dataRow0) % dataCount)
        }
      }
      return { pivot, dataIndex }
    }
  }
  return null
}

/** A pivot's linked charts in `installPivotCharts`' order (sheets, then drawing order), by the name after the last `!`. */
function linkedPivotCharts(doc: XlsxDocument, sheetName: string, name: string): ChartModel[] {
  return doc.sheets.flatMap(sheet => sheetCharts(sheet.drawings)).filter(chart => chartLinksPivot(chart, sheetName, name))
}

/** Rows with the saved cells put back at every position a dependent recompute changed (Ruling S3-AL): a recomputed
 * formula's saved value, a spill follower it cleared, and no cell where a grown spill wrote one. Copies only the rows
 * that change (a row emptied this way stays, empty: a row the recompute created carries nothing to print). */
function withSavedCells(rows: XlsxSheet['rows'], saved: NonNullable<ReturnType<SavedDependentCells['get']>>): XlsxSheet['rows'] {
  const out: XlsxSheet['rows'] = []
  const seen = new Set<number>()
  const rebuilt = (cells: readonly XlsxCell[], positions: ReadonlyMap<number, XlsxCell | null>) => {
    const kept = cells.filter(cell => !positions.has(cell.col))
    for (const cell of positions.values()) if (cell) kept.push(cell)
    return kept.sort((a, b) => a.col - b.col)
  }
  for (const row of rows) {
    const positions = saved.get(row.index)
    if (!positions) { out.push(row); continue }
    seen.add(row.index)
    out.push({ ...row, cells: rebuilt(row.cells, positions) })
  }
  for (const [index, positions] of saved) {
    if (seen.has(index)) continue
    const cells = rebuilt([], positions)
    if (cells.length) out.push({ index, cells })
  }
  return out.sort((a, b) => a.index - b.index)
}

/** Drawing nodes with the given chart models swapped back (copies only along the changed paths; print of a changed pivot). */
function withSavedCharts(nodes: XlsxSheet['drawings'], saved: ReadonlyMap<ChartModel, ChartModel>): XlsxSheet['drawings'] {
  if (!nodes) return nodes
  let changed = false
  const out = nodes.map(node => {
    const content = node.content?.kind === 'xlsxChart' ? saved.get(node.content.chart) : undefined
    const children = node.children?.length ? withSavedCharts(node.children, saved) : node.children
    if (!content && children === node.children) return node
    changed = true
    return { ...node, ...(content ? { content: { ...node.content!, chart: content } } : {}), ...(children !== node.children ? { children } : {}) } as typeof node
  })
  return changed ? out : nodes
}

/** The cells a resident pivot shows: its committed overlay's (value, number format and role style), else the sheet's. */
function pivotShownReader(sheet: XlsxSheet, overlay: ValueOverlay | undefined): (row: number, col: number) => { value: unknown; style?: XlsxCellStyle } | undefined {
  let rows: Map<number, XlsxSheet['rows'][number]> | undefined
  return (row, col) => {
    const shown = overlay?.cell(row, col)
    if (shown === null) return undefined
    if (shown !== undefined) {
      const own = (shown as { style?: XlsxCellStyle }).style
      const style = own ? { ...own, numFmtId: shown.numFmtId ?? 0 } : shown.numFmtId !== undefined ? { numFmtId: shown.numFmtId } : undefined
      return { value: shown.value, ...(style ? { style } : {}) }
    }
    rows ??= new Map(sheet.rows.map(entry => [entry.index, entry]))
    const cell = rows.get(row)?.cells.find(entry => entry.col === col)
    return cell ? { value: cell.value, ...(cell.style ? { style: cell.style } : {}) } : undefined
  }
}
/** A region style layer's resolution for screen, as a pivot autofit reads it. */
function pivotStyleAt(layer: ReturnType<typeof regionStylesFor>): ((row: number, col: number, own: XlsxCellStyle | undefined) => XlsxCellStyle | undefined) | undefined {
  return layer ? (row, col, own) => layer.styleAt(row, col, own, 'screen') ?? own : undefined
}

/** A worker reply's layout cells as a pivot autofit reads them (values and number formats; no own styles). */
function pivotCellsReader(cells: readonly { row: number; col: number; value: { value: unknown; numFmtId?: number } | null }[]): (row: number, col: number) => { value: unknown; style?: XlsxCellStyle } | undefined {
  const byCell = new Map(cells.map(cell => [`${cell.row},${cell.col}`, cell.value]))
  return (row, col) => {
    const shown = byCell.get(`${row},${col}`)
    return shown ? { value: shown.value, ...(shown.numFmtId !== undefined ? { style: { numFmtId: shown.numFmtId } } : {}) } : undefined
  }
}
