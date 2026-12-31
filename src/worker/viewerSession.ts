import { linkPivotCharts } from '../xlsx/pivotChartLink'
import { PackageError } from '../core/package-error'
import { ViewportOverflowCollector } from '../xlsx/view/viewportOverflow'
import type { XlsxFrozenPane } from '../xlsx/frozenPane'
import type { XlsxCellStyle } from '../xlsx/types'
import { controlStructure, controlSourceStore, controlView } from '../xlsx/view/mainControlMemory'
import type { AllocationContext, AllocationReservation } from '../xlsx/view/allocationAccount'
/**
 * Resident document session (spec §§4.1, 6.3, 10.1–10.2; plan S4.1).
 *
 * One session owns one opened workbook: its SourceStore per sheet, the
 * per-sheet committed views, prepared columns and structural handles. Every
 * command after open reads this resident state; nothing reparses or clones the
 * workbook. Sort/filter build a private draft, pass the shared structural
 * guards and commit order/visibility/counts/revisions in one synchronous step,
 * so a refusal or failure leaves every generation untouched.
 *
 * S4.2 scheduling: every long job (preparation, populated guard scans, sort
 * kernels, visibility projection) yields on the shared CooperativeSlice budget
 * and rechecks cancellation and its owner after every yield. Drafts are built
 * privately, charged to a transient ledger while they live, and published only
 * through commitDraft, which validates the captured base owner. Progress is
 * reported from completed authoritative batches; the kernel decides whether it
 * may still be published.
 *
 * S4.3 lifecycle: one document-wide MemoryPool (§12.4 worker budget) charges
 * every retained view, prepared column and structural handle of every sheet
 * plus every transient draft/guard/metrics buffer, so the budget is aggregate.
 * Inactive sheet views are evictable: the compact logical state (specs,
 * selection, revision, counts and the sort recipe) stays, and the order/mask
 * buffers are rebuilt under the SAME identity on reactivation. A sort pins
 * exactly the rows hidden when it ran, and visibility is a source-row predicate,
 * so {sort spec, filter+matcher at sort time} reproduces the order; a digest by
 * source identity verifies it. Owner-free drafts (commitView with an arbitrary
 * order) have no recipe and are never evicted. Every retained view is admitted
 * under the hard limit (evicting first, else ViewQuotaError/quota with nothing
 * changed); untouched sheets hold no mask until a view or operation needs one.
 * A value publication drops an applied sort's buffers on resident and evicted
 * views alike; the next ensureView re-derives it from the new values and
 * reports `view-reapplied`. A released session never revives: no lazy state,
 * activation, admission or publication after release.
 */
import type { DeclaredSheetFilters } from '../xlsx/view/declaredFilters'
import type {
  AxisMetrics, AxisSizeInterval, CacheIdentity, ColumnEntry, ColumnQuery, CompactSourceRowSet, FilterSpec,
  AuthoritativeCell, GridSelection, GridSelectionPart, IntervalSet, OperationRefusal, Page, ProfileId, RowOrder, SingleCellPayload, SortSpec,
  SheetLayout, SourceFailure, WorkbookFormatting, SourceReadQuery, SourceReadResult, SourceRowInterval, SourceStamp, SourceStore, ValuePolicy, WorkbookOwner, WorkerDiagnostic,
  LogicalViewport, SearchQuery, ViewportResult, RowVisibility,
} from '../xlsx/view/contracts'
import { MAX_COLS, MAX_ROWS, cellId, isValidCoordinate, type SourceRect, type SourceRow } from '../xlsx/view/coordinates'
import { createIdentityOrder } from '../xlsx/view/order'
import {
  normalizeFilter, projectVisibility, projectVisibilitySteps, visibilityFromHidden, type CompactRowVisibility,
} from '../xlsx/view/visibility'
import { createSheetMetrics } from '../xlsx/view/projection'
import { hiddenSourceRowsFromDisplay, sortRowOrder, type SortResult } from '../xlsx/view/sort'
import { CooperativeSlice, type CooperativeOptions, type YieldFunction } from '../xlsx/view/scheduler'
import { StructuralIndex, type PopulatedCellSource } from '../xlsx/view/structure'
import { admitSortRange, detectOperationRange, type RangeDetection } from '../xlsx/view/rangeDetection'
import { guardFilter, guardSort, type GuardOutcome } from '../xlsx/view/operationGuard'
import { MemoryPool, WORKER_BUDGETS, type PoolCharge, type PoolEntry } from '../xlsx/view/tileCache'
import { ValueIndexError } from '../xlsx/view/valueRuns'
import { INITIAL_GENERATION as INITIAL_VALUE_GEN, isUint32Array, validateBitset } from './viewerProtocol'
import { LaneBuilder } from '../xlsx/view/source'
import { unavailableDrawings } from '../xlsx/view/drawingPayload'
import { OwnedRects, uniqueRectList } from '../xlsx/view/rectIndex'
import { PAGED_CELL_BYTES_ESTIMATE, PIVOT_FIT_REPLY_BYTES, overlayUsedCounts, overlayUsedExtent, type DrawingMemory, type ReadOptions, type SheetDrawings } from '../xlsx/view/contracts'
import { BOUNDED_SORT_LANES, type BoundedSortLaneStore } from '../xlsx/view/sortLanes'
import { PREPARED_SORT_READER, type PreparedSortStore, type PreparedSortLease } from '../xlsx/view/sortPrepared'
import { compactPreparedPage, preparedRowAt, preparedMetadataAt, visitPreparedRows, PREPARED_PAGE_ENTRIES, PREPARED_PAGE_OVERHEAD, PREPARED_ENCODING_OVERHEAD, TAG_NULL, TAG_NUMBER, TAG_STRING, TAG_BOOLEAN, F_CACHED_SET, F_CACHED, F_ERROR_SET, F_ERROR, F_PROV_ENGINE, F_PROV_CACHED, F_UNAVAILABLE, type PreparedPage } from './preparedColumn'
import { filterValueDomain, scanValueDomain, type ValueDomainScan, type ValueStatus } from '../xlsx/view/values'
import { awaitQueryDeadline, interruptibleStore, retainUntilDrained } from './viewerAbort'
import type { CfMemory } from '../xlsx/cf/limits'
import { WorkbookFind, FindError, FIND_HIT_BUFFER_BUDGET, type FindPage, type FindSheetInput } from '../xlsx/view/find'
import { queryViewport, toViewportResults, VIEWPORT_DETAIL_LIMITS } from '../xlsx/view/viewport'
import { axisBytes, projectionBytes } from '../xlsx/view/mainLedger'
import { accountQueryBytes, boundedQueryStore, queryWorkspaceRefusal, WORKER_QUERY_BYTES } from './viewerQueryBudget'
import type { ProjectedSheetMetrics } from '../xlsx/view/projection'
import type { FormatAllocation } from '../xlsx/formula/format'
import type { EffectiveFormatScope, FormatBudget } from '../xlsx/view/formatWorkspace'
import type { PivotCacheDefinition, PivotTableDefinition } from '../xlsx/pivots/model'
import { MAX_LINKED_CONTROL_ITEMS, MAX_LINKED_CONTROL_TARGETS } from '../xlsx/view/contracts'
import type { RecordLimits, RecordResult } from '../xlsx/pivots/engine/records'
import type { CellReader } from '../xlsx/pivots/engine/faithful'
import { estimatePayloadBytes } from '../xlsx/view/payloadBytes'

const FULL_SHEET: SourceRect = Object.freeze({ r0: 0, r1: MAX_ROWS - 1, c0: 0, c1: MAX_COLS - 1 })
const PREPARE_PAGE_LIMIT = 4096
/** S5.4 read bounds: populated cells per find page, open scan continuations per document. */
export const MAX_SCAN_PAGE = 4096
export const MAX_OPEN_SCANS = 4
interface OpenScan {
  key: string
  sheetId: string
  valueGen: number
  iterator: AsyncIterator<Page<AuthoritativeCell>>
  controller: AbortController
  /** One page read ahead, so the last page carries no continuation. */
  ahead?: IteratorResult<Page<AuthoritativeCell>>
}

export const sameStamp = (a: SourceStamp, b: SourceStamp): boolean =>
  a.docId === b.docId && a.sheetId === b.sheetId && a.valueGen === b.valueGen
export const sameIdentity = (a: CacheIdentity, b: CacheIdentity): boolean =>
  a.docId === b.docId && a.sheetId === b.sheetId && a.valueGen === b.valueGen
  && a.fontGen === b.fontGen && a.viewGen === b.viewGen
/** Injective per-sheet cache key: JSON array encoding cannot alias ids that
 * contain a delimiter ("a:b"+"c" versus "a"+"b:c"), so documents never collide. */
export function cacheKey(identity: CacheIdentity): string {
  return JSON.stringify([identity.docId, identity.sheetId, identity.valueGen, identity.fontGen, identity.viewGen])
}
/** Aggregate (whole-workbook) identity: the global owner plus the complete ordered
 * sheet revision/value vector (§10.1). "A=1" and "B=1" never share a key. */
export function workbookIndexKey(owner: WorkbookOwner): string {
  return JSON.stringify([owner.docId, owner.globalViewGen, owner.workbookValueGen, owner.fontGen,
    owner.sheetVector.map(entry => [entry.sheetId, entry.revision, entry.valueGen])])
}
function sameWorkbookOwner(a: WorkbookOwner, b: WorkbookOwner): boolean {
  return workbookIndexKey(a) === workbookIndexKey(b)
}
export const failure = (code: SourceFailure['code'], message: string, retryable = false): SourceFailure =>
  Object.freeze({ code, retryable, message })
/** Adapts the session MemoryPool as the CF document account. CfMemory only
 * exercises reserve/trySet/release (plus headroom and closed probes), which
 * map onto one pool charge each: absolute set semantics on both sides, so a
 * failed trySet leaves the charge untouched and the shared pool — not an
 * isolated ledger — admits or refuses. adopt/owns never run against this
 * context (CfMemory retains through its own leases); the stubs document that
 * boundary rather than pretending to support it. */
function poolCfContext(pool: MemoryPool): AllocationContext {
  return {
    limitBytes: pool.limitBytes,
    get closed() { return pool.stats().closed },
    reserve(): AllocationReservation {
      const share = pool.charge()
      let bytes = 0, ended = false
      return {
        owner: 'cf-session-pool',
        get bytes() { return bytes },
        trySet: (next: number): boolean => {
          if (ended) return false
          if (!share.set(next)) return false
          bytes = next
          return true
        },
        charge: (extra: number): void => {
          if (!ended && extra > 0) {
            const next = bytes + extra
            if (share.set(next)) bytes = next
          }
        },
        release: (count?: number): void => {
          if (ended) return
          if (count === undefined || count >= bytes) {
            ended = true
            share.release()
          } else if (count > 0) {
            const next = bytes - count
            if (share.set(next)) bytes = next
          }
        },
        adopt: (): void => { /* CfMemory never adopts into the context account. */ },
      }
    },
    canReserve: (bytes: number): boolean =>
      Number.isSafeInteger(bytes) && bytes >= 0 && pool.stats().totalBytes + bytes <= pool.limitBytes,
    owns: (): boolean => false,
  }
}
/** §4.1 column page ordering violation; the session never stages such lanes. */
const UNORDERED_PAGE = failure('page-error', 'Column pages must cover requested rows in ascending, contiguous order')
/** S13.2: a store that cannot serve drawing content says so (a visible
 * diagnostic on the main thread), never an empty drawing layer. */
function readSheetDrawings(store: SourceStore, options: ReadOptions, profile: ProfileId, memory: DrawingMemory): Promise<SheetDrawings> {
  return store.readDrawings ? store.readDrawings(options, profile, memory) : Promise.resolve(unavailableDrawings('This source cannot serve drawing content; drawings are not shown'))
}
export function failedPage<T>(stamp: SourceStamp, error: SourceFailure): Page<T> {
  return { items: [], completeness: 'incomplete', stamp, error }
}
export function lowerBound(sorted: ArrayLike<number>, value: number, length = sorted.length): number {
  let lo = 0, hi = length
  while (lo < hi) {
    const mid = Math.floor((lo + hi) / 2)
    if (sorted[mid] < value) lo = mid + 1
    else hi = mid
  }
  return lo
}

/** Exact source membership as ascending inclusive intervals. Resident refs are
 * not resolvable by this interim adapter; the caller reports them unsupported. */
export function rowSetIntervals(rows: CompactSourceRowSet, beforeNewRun?: () => void): SourceRowInterval[] | null {
  const out: SourceRowInterval[] = []
  const push = (r0: number, r1: number) => {
    if (!isValidCoordinate(r0, 0) || !isValidCoordinate(r1, 0) || r0 > r1) throw new RangeError('Invalid row set')
    const previous = out[out.length - 1]
    if (previous && r0 <= previous.r1) throw new RangeError('Row set is not ascending')
    if (previous && previous.r1 + 1 === r0) previous.r1 = r1
    else { beforeNewRun?.(); out.push({ r0, r1 }) }
  }
  switch (rows.kind) {
    case 'intervals':
      for (const interval of rows.intervals) push(interval.r0, interval.r1)
      return out
    case 'list':
      if (!isValidCoordinate(rows.r0, 0) || !isValidCoordinate(rows.r1, 0) || rows.r0 > rows.r1 || !isUint32Array(rows.rows)) {
        throw new RangeError('Invalid row list bounds')
      }
      for (const row of rows.rows) {
        if (row < rows.r0 || row > rows.r1) throw new RangeError('List row outside bounds')
        push(row, row)
      }
      return out
    case 'bitset': {
      // Full encoding check first: axis bounds, word count, zero padding, popcount.
      validateBitset(rows, 'source')
      for (let row = rows.r0; row <= rows.r1; row++) {
        const offset = row - rows.r0
        if ((rows.words[Math.floor(offset / 32)] >>> (offset % 32)) & 1) push(row, row)
      }
      return out
    }
    case 'ref':
      return null
    default:
      throw new RangeError('Unknown row set kind')
  }
}
/** Source-space dimensions and authored hidden rows; never per-row objects. */
export interface SheetGeometry {
  rows: AxisMetrics
  cols: AxisMetrics
  rowOverrides: readonly AxisSizeInterval[]
  colOverrides: readonly AxisSizeInterval[]
  baseHidden: IntervalSet
  /** Authored-hidden (collapsed) column intervals, when the source reports them. */
  hiddenCols?: readonly { start: number; end: number }[]
  /** Authored frozen panes (leading rows/columns pinned by the interactive viewer). */
  frozen?: XlsxFrozenPane
  /** Ruling S4-DEFAULT-ROW: the authored height (pt) of rows without `ht`, for the icon frame. */
  defaultRowPt?: number
  /** Ruling S4-ROW-UNIFORM: rows not uniformly Calibri 11 regular; absent: unknown. */
  nonUniformFontRows?: readonly { start: number; end: number }[]
  /** The sheet's authored print setup, when the source reports it (a paged sheet's arrives with its last rows). */
  page?: SheetLayout['page']
}
/** Resident workbook source boundary. S1 swaps the implementation (paged
 * adapters, blob/page handles) without changing the session. */
export interface WorkbookSource {
  readonly macros?: import('../core/macros').MacroInfo[]
  readonly valuePolicy: ValuePolicy
  readonly sheets: readonly { sheetId: string; name: string }[]
  /** Workbook-level formula scan for the paged dependent fallback, excluding saved pivot rectangles. */
  scanFormulaCellsOutsidePivots?(signal?: AbortSignal): boolean | undefined | Promise<boolean | undefined>
  hasSparklines?(sheetId: string): boolean
  /** Task 9: CF metadata fast path; absent/false means no per-batch CF work. */
  hasConditionalFormatting?(sheetId: string): boolean
  hasRegionStyles?(sheetId: string): boolean
  regionStyleTableCount?(sheetId: string): number
  hasPivotDisplay?(sheetId: string): boolean
  pivotTableCount?(sheetId: string): number
  /** Worker-owned pivot runtime inputs. The main-thread display clone has no runtime. */
  pivotAssets?(sheetId: string, signal: AbortSignal, profile: ProfileId, memory?: DrawingMemory): Promise<WorkerPivotAssets | undefined>
  store(sheetId: string): SourceStore
  geometry(sheetId: string): SheetGeometry
  /** Coverage this backend can never resolve (e.g. the interim adapter before
   * S3.1 wiring): attached to incomplete replies so the UI can say why. */
  coverageDiagnostics?(sheetId: string): readonly WorkerDiagnostic[]
  /** S4.3: decoded source pages register in the session pool's `source` tier. */
  bindMemory?(pool: MemoryPool): void
  /** Notices attached to the open reply (e.g. compatibility mode, saved values). */
  readonly openDiagnostics?: readonly WorkerDiagnostic[]
  /** Value policy status (§4.4): the saved-values message exists only for
   * cached documents; a paged import learns its formula count as it runs. */
  valueStatus?(): ValueStatus
  /** Ownership-aware sort accounting (§12.4): true only when the sheet's raw
   * text cells stay retained AND charged to this session's pool (pinned) for
   * the session's lifetime, so a sort need not charge a second copy. */
  retainsKeyStrings?(sheetId: string): boolean
  /** S8.3 declared file filter/sort diagnostics; both adapters build identical records. */
  declaredFilters?(): readonly DeclaredSheetFilters[]
  /** S5.4: style table and date system of a source whose cells carry style ids only. */
  formatting?(): WorkbookFormatting
  /** The canonical logical display text, without materializing cell layouts. `region` resolves a styled
   * table/pivot region over the cell's own style, as the viewer paints it (worker Find). `scope`
   * applies a prepared current-generation CF effective format last (Task 9). */
  displayText?(cell: AuthoritativeCell, sheetId: string, allocation?: FormatAllocation, region?: RegionStyleResolver, scope?: EffectiveFormatScope): string
  release(): Promise<void>
}

/** Source-specific inputs consumed by the worker pivot session manager. */
export interface WorkerControlLink {
  readonly name: string
  readonly kind: 'slicer' | 'timeline'
  readonly cacheId?: number
  readonly pivotTables: readonly string[]
}
export interface WorkerPivotAssets {
  readonly tables: readonly PivotTableDefinition[]
  readonly date1904: boolean
  readonly retainedBytes: number
  readonly metadataBytes: number
  readonly runtimeKey: object
  readonly linkedCharts: readonly { readonly sheetId: string; readonly partPath: string; readonly treePath: string; readonly chart: import('../charts/model').ChartModel }[]
  /** Bounded resolved control-to-pivot linkage copied from workbook drawing metadata. */
  readonly controlLinks?: readonly WorkerControlLink[]
  /** Every pivot of the workbook by sheet and name (an unnamed one possibly any name): resolves a chart source without a sheet (S3-Q). */
  readonly pivots?: readonly { readonly sheet: string; readonly name?: string }[]
  /** Pins source-owned per-generation metadata while a worker pivot handle references it. */
  retain?(): () => void
  cache(def: PivotTableDefinition): PivotCacheDefinition | undefined
  records(cache: PivotCacheDefinition, signal: AbortSignal, limits: RecordLimits): Promise<RecordResult>
  saved(def: PivotTableDefinition, signal: AbortSignal): Promise<CellReader>
  /** Task 32: the cells of a refreshOnLoad cache's worksheet source range, read through the worker's store for that
   * sheet; undefined when the source is not a sheet of this workbook. */
  source?(cache: PivotCacheDefinition, signal: AbortSignal): Promise<CellReader | undefined>
  /** The sheet's nonblank cells (measured blockers: a change covering one spills, Ruling S3-AO). */
  occupied(row: number, col: number): boolean
  /** Its merges, array and spill ranges and noted cells (unmeasured, Ruling S3-AC: a change covering one refuses). */
  blocked?(row: number, col: number): boolean
  store(sheetId: string): SourceStore
}

interface PivotStoreShare {
  key: string
  store?: import('../xlsx/pivots/engine/records').RecordStore
  entry?: PoolEntry
  /** Opening reservations count as refs too, so a failing sibling cannot retire a store another opener uses. */
  refs: number
  controller?: AbortController
  quota?: { requiredBytes: number; limitBytes: number }
  pending?: Promise<PivotStoreShare | undefined>
}
interface PivotRuntimeShare { entry: PoolEntry; refs: number }
interface WorkerPivotStage {
  wireRevision: number
  requestRevision: number
  result: import('../xlsx/pivots/session/session').PivotApplyResult
  overlay: import('../xlsx/view/contracts').ValueOverlay
  entry: PoolEntry
}
interface WorkerPivotHandle {
  sheetId: string
  pivot: number
  assets: WorkerPivotAssets
  def: PivotTableDefinition
  /** The session's cache: for a refreshOnLoad pivot the rebuilt one, which its live definitions index. */
  cache: PivotCacheDefinition
  linkedCharts: readonly { readonly sheetId: string; readonly partPath: string; readonly treePath: string }[]
  releaseAssets?: () => void
  session: import('../xlsx/pivots/session/session').PivotSession
  /** The file's definition: a commit whose definition is this object shows the saved view (Ruling S3-AK). */
  savedDef: PivotTableDefinition
  /** The saved area (the revision-0 layout's rectangle and page cells): protected by every overlay (S3-L). */
  savedRects: readonly SourceRect[]
  /** The menus' model builder (Task 28), loaded with the session. */
  menu: typeof import('../xlsx/pivots/session/menu').pivotMenuModel
  /** The bounded fit cells a reply carries (Task 29 r1), loaded with the session. */
  fitPayload: typeof import('../xlsx/pivots/session/autofit').pivotFitPayload
  share: PivotStoreShare
  runtimeHeld: boolean
  committed?: WorkerPivotStage
  staged?: WorkerPivotStage
  highestWireRevision: number
  committedWireRevision: number
  requestRevision: number
  serial: number
}
interface WorkerLinkedControlStage {
  revision: number
  selection: import('../xlsx/view/contracts').LinkedControlSelection
  targets: Array<{ id: string; key: string; sheetId: string; pivot: number; revision: number; handle: WorkerPivotHandle; staged: WorkerPivotStage; result: Extract<import('../xlsx/view/contracts').WorkerResult, { kind: 'pivotApply' }> }>
  replyCharge: Charge
  composites: Map<string, import('../xlsx/view/contracts').ValueOverlay | undefined>
  compositeCharges: Map<string, Charge>
  /** Non-target same-sheet pivots the composite depends on: every handle,
   * including an absent committed overlay, so a first commit or a release
   * in between still goes stale instead of restoring old displayed values. */
  deps: Array<{ handle: WorkerPivotHandle; committed: unknown }>
}
export type WorkerPivotOutcome =
  | { kind: 'open'; revision: number; def: PivotTableDefinition; menu: import('../xlsx/pivots/session/menu').PivotMenuModel; /** The value cells a fit reads (absent past the payload cap: no autofit). */ cells?: readonly { row: number; col: number; value: import('../xlsx/view/contracts').ValueOverlayCell }[]; created?: boolean; /** The handle this open created (its cleanup releases only it, R2-3). */ handle?: object }
  | { kind: 'apply'; revision: number; /** A refreshed pivot's one-line notice (Task 32). */ notice?: string; /** The candidate shows the saved view (a reset): it installs no overlay (Ruling S3-AK). */ atSaved?: true; def: PivotTableDefinition; menu: import('../xlsx/pivots/session/menu').PivotMenuModel; rects: readonly SourceRect[]; protectedRects: readonly SourceRect[]; overlayExtent: SourceRect | null; merges: readonly SourceRect[]; usedRows: number; usedCols: number; charts: readonly { readonly sheetId: string; readonly partPath: string; readonly treePath: string; readonly chart: import('../charts/model').ChartModel }[]; cells?: readonly { row: number; col: number; value: import('../xlsx/view/contracts').ValueOverlayCell }[] }
  | { kind: 'commit'; revision: number; valueGen: number; hasFormulaCellsOutsidePivots?: boolean }
  | { kind: 'stale' }
  | { kind: 'release'; released: boolean; valueGen?: number }
  | { kind: 'refused'; feature: string; message: string }
  | { kind: 'quota'; requiredBytes?: number; limitBytes: number }
  | { kind: 'cancelled' }
export type WorkerLinkedControlOutcome =
  | { kind: 'controlApply'; revision: number; selection: import('../xlsx/view/contracts').LinkedControlSelection; targets: readonly { id: string; sheetId: string; pivot: number; revision: number; result: Extract<import('../xlsx/view/contracts').WorkerResult, { kind: 'pivotApply' }> }[] }
  | { kind: 'controlCommit'; revision: number; selection: import('../xlsx/view/contracts').LinkedControlSelection; valueGens: readonly { sheetId: string; valueGen: number }[] }
  | { kind: 'controlCancel'; cancelled: boolean }
  | { kind: 'stale' }
  | { kind: 'refused'; feature: string; message: string }
  | { kind: 'quota'; requiredBytes: number; limitBytes: number }
  | { kind: 'cancelled' }

/** S8 extension point: typed filter rule evaluation over the resident store.
 * The matcher is source-row based, so it survives later reorders. */
export type FilterEvaluation =
  | { kind: 'complete'; matches: (row: SourceRow, filter: FilterSpec) => boolean }
  | { kind: 'refused'; refusal: OperationRefusal }
  | { kind: 'incomplete'; missing: readonly SourceRect[] }
  | { kind: 'error'; error: SourceFailure }
  | { kind: 'cancelled' }
export type FilterEvaluator = (input: {
  store: SourceStore
  spec: FilterSpec
  nowMs: number
  signal: AbortSignal
  /** The operation's shared yield budget (S4.2); S8 scans step it per row. */
  cooperate?: CooperativeSlice<string>
  /** S13.5 admission of an on-demand display-text lane: its bytes join the
   * prepared-column working set (one budget and counter with sort/filter
   * columns, evicted by shared recency), and a completed lane is retained in
   * the worker pool and dropped on session eviction or close. */
  displayLanes?: DisplayLaneAdmissionPort
}) => Promise<FilterEvaluation>
export interface PreparedBudget { maxColumns: number; maxBytes: number }
export interface DisplayLaneAdmissionPort {
  workspace?: FormatBudget
  /** Throws ValueIndexError('quota') and changes nothing when the bytes (or a
   * dense-lane slot under maxColumns) cannot fit. */
  budget: { reserve(bytes: number): void; release(bytes: number): void; acquireSlot(): void; releaseSlot(): void }
  /** Moves a completed lane's reserved bytes and slot onto a pool entry (its uncharge point). */
  retain(key: string, bytes: number, onRelease: () => void): { release(): void; pin(): () => void } | null
}
/** A retained display-text lane in the prepared working set (S13.5). */
interface DisplayLaneRecord {
  bytes: number
  pins: number
  used: number
  evict: () => void
  /** Session close while leased: moves the bytes from the closing pool entry to
   * a transient charge, held (with the prepared counter) until the last lease
   * ends; then `retire` drops the lane from its cache's lookup. */
  hold: () => void
  retire: () => void
}
/** Prepared-column working set per admission profile (§12.4 worker pool). Mobile
 * keeps fewer resident key columns; unprepared keys still stream from the store,
 * so up-to-eight-key semantics are identical. */
export const PREPARED_BUDGETS: Readonly<Record<ProfileId, PreparedBudget>> = Object.freeze({
  D: Object.freeze({ maxColumns: 8, maxBytes: 64 * 1024 * 1024 }),
  M: Object.freeze({ maxColumns: 4, maxBytes: 32 * 1024 * 1024 }),
})
/** Spec §3 invariant 5: requested columns are prepared in batches of at most eight. */
export const MAX_PREPARE_BATCH = 8
/** Fixed per-column charge (descriptor, dictionary map, extras map). */
export const PREPARED_COLUMN_OVERHEAD = 256
/** Raw staging stride; retained pages use lossless variable-width lanes. */
export const PREPARED_ENTRY_LANE_BYTES = 22
/** Charge per unique dictionary string beyond its UTF-16 payload. */
export const PREPARED_STRING_OVERHEAD = 48
/** Charge per sparse extras record (formula metadata) beyond its strings. */
export const PREPARED_EXTRA_OVERHEAD = 96

type Extras = Pick<SingleCellPayload, 'formula' | 'sharedFormula' | 'arrayRef' | 'dynamicArray' | 'formulaType' | 'ca'>
type PopulatedEntry = Extract<ColumnEntry, { kind: 'cell' | 'unavailable' }>
/** Compact resident column: typed lanes plus a string dictionary and sparse
 * formula extras. No per-row objects are retained; pages rebuild payloads. */
interface PreparedColumn {
  stamp: SourceStamp
  col: number
  count: number
  pages: readonly PreparedPage[]
  strings: readonly string[]
  extras: ReadonlyMap<number, Extras>
  laneBytes: number
  pageOverheadBytes: number
  stringBytes: number
  extraBytes: number
  bytes: number
}
export interface PreparedFootprint {
  entries: number
  laneBytes: number
  pageOverheadBytes: number
  stringBytes: number
  uniqueStrings: number
  extraObjects: number
  extraBytes: number
  bytes: number
}
const text = (value: unknown) => typeof value === 'string' ? value.length * 2 : 0
/** Growable lanes for one column under construction; every growth is charged. */
class ColumnBuilder {
  capacity = 0
  count = 0
  pageCount = 0
  private readonly pages: PreparedPage[] = []
  private pageBytes = 0
  private laneBytes = 0
  rows = new Uint32Array(0)
  tags = new Uint8Array(0)
  numbers = new Float64Array(0)
  stringIds = new Uint32Array(0)
  styles = new Uint32Array(0)
  flags = new Uint8Array(0)
  readonly strings: string[] = []
  private readonly dictionary = new Map<string, number>()
  readonly extras = new Map<number, Extras>()
  stringBytes = 0
  extraBytes = 0
  constructor(readonly col: number) {}
  /** Bytes currently held, including spare capacity. */
  get heldBytes(): number {
    return PREPARED_COLUMN_OVERHEAD + this.pageBytes + this.capacity * PREPARED_ENTRY_LANE_BYTES + this.stringBytes + this.extraBytes
  }
  /** Peak bytes above heldBytes if the entry were appended now. A growth step
   * allocates the new lanes (max(16, 2C) slots) while the old C slots are still
   * held for the copy, so the whole new allocation is the transient peak. */
  costOf(entry: PopulatedEntry): number {
    let cost = this.pageCount === this.capacity ? Math.max(16, this.capacity * 2) * PREPARED_ENTRY_LANE_BYTES : 0
    const value = entry.cell.value
    if (typeof value === 'string' && !this.dictionary.has(value)) cost += value.length * 2 + PREPARED_STRING_OVERHEAD
    const cell = entry.cell
    if (cell.formula !== undefined || cell.sharedFormula !== undefined || cell.arrayRef !== undefined
      || cell.dynamicArray !== undefined || cell.formulaType !== undefined || cell.ca !== undefined) {
      cost += PREPARED_EXTRA_OVERHEAD + text(cell.formula) + text(cell.arrayRef) + text(cell.formulaType) + text(cell.sharedFormula?.ref)
    }
    return cost
  }
  private grow(): void {
    const capacity = Math.max(16, this.capacity * 2)
    const resize = <T extends Uint8Array | Uint32Array | Float64Array>(old: T, make: (n: number) => T): T => {
      const next = make(capacity)
      next.set(old)
      return next
    }
    this.rows = resize(this.rows, n => new Uint32Array(n))
    this.tags = resize(this.tags, n => new Uint8Array(n))
    this.numbers = resize(this.numbers, n => new Float64Array(n))
    this.stringIds = resize(this.stringIds, n => new Uint32Array(n))
    this.styles = resize(this.styles, n => new Uint32Array(n))
    this.flags = resize(this.flags, n => new Uint8Array(n))
    this.capacity = capacity
  }
  append(entry: PopulatedEntry): void {
    if (this.pageCount === this.capacity) this.grow()
    const global = this.count++, k = this.pageCount++, cell = entry.cell, value = cell.value
    this.rows[k] = entry.row
    this.styles[k] = cell.styleIndex
    if (value === null) this.tags[k] = TAG_NULL
    else if (typeof value === 'number') { this.tags[k] = TAG_NUMBER; this.numbers[k] = value }
    else if (typeof value === 'boolean') { this.tags[k] = TAG_BOOLEAN; this.numbers[k] = value ? 1 : 0 }
    else {
      this.tags[k] = TAG_STRING
      let id = this.dictionary.get(value)
      if (id === undefined) {
        id = this.strings.length
        this.strings.push(value)
        this.dictionary.set(value, id)
        this.stringBytes += value.length * 2 + PREPARED_STRING_OVERHEAD
      }
      this.stringIds[k] = id
    }
    let flags = entry.kind === 'unavailable' ? F_UNAVAILABLE : 0
    if (cell.hasCachedValue !== undefined) flags |= F_CACHED_SET | (cell.hasCachedValue ? F_CACHED : 0)
    if (cell.valueIsError !== undefined) flags |= F_ERROR_SET | (cell.valueIsError ? F_ERROR : 0)
    if (cell.valueProvenance === 'engine') flags |= F_PROV_ENGINE
    else if (cell.valueProvenance === 'cached') flags |= F_PROV_CACHED
    this.flags[k] = flags
    if (cell.formula !== undefined || cell.sharedFormula !== undefined || cell.arrayRef !== undefined
      || cell.dynamicArray !== undefined || cell.formulaType !== undefined || cell.ca !== undefined) {
      const extra: Extras = {}
      if (cell.formula !== undefined) extra.formula = cell.formula
      if (cell.sharedFormula !== undefined) extra.sharedFormula = { ...cell.sharedFormula }
      if (cell.arrayRef !== undefined) extra.arrayRef = cell.arrayRef
      if (cell.dynamicArray !== undefined) extra.dynamicArray = cell.dynamicArray
      if (cell.formulaType !== undefined) extra.formulaType = cell.formulaType
      if (cell.ca !== undefined) extra.ca = cell.ca
      this.extras.set(global, Object.freeze(extra))
      this.extraBytes += PREPARED_EXTRA_OVERHEAD + text(cell.formula) + text(cell.arrayRef) + text(cell.formulaType) + text(cell.sharedFormula?.ref)
    }
  }
  get full(): boolean { return this.pageCount === PREPARED_PAGE_ENTRIES }
  /** Old raw lanes coexist with encoded output. Metadata search scratch is
   * bounded at sixteen pairs; the direct fallback costs at most 18 B/entry. */
  get encodingPeakBytes(): number {
    return this.pageCount ? this.pageCount * 18 + PREPARED_PAGE_OVERHEAD + PREPARED_ENCODING_OVERHEAD : 0
  }
  async compact(slice: CooperativeSlice<string>, halted: () => boolean): Promise<boolean> {
    if (!this.pageCount) return true
    const page = await compactPreparedPage({ ...this, count: this.pageCount }, slice, halted)
    if (!page) return false
    this.pages.push(page)
    this.laneBytes += page.laneBytes
    this.pageBytes += page.laneBytes + PREPARED_PAGE_OVERHEAD
    this.pageCount = 0
    this.capacity = 0
    this.rows = new Uint32Array(0); this.tags = new Uint8Array(0); this.numbers = new Float64Array(0)
    this.stringIds = new Uint32Array(0); this.styles = new Uint32Array(0); this.flags = new Uint8Array(0)
    return true
  }
  finish(stamp: SourceStamp): PreparedColumn {
    return Object.freeze({
      stamp, col: this.col, count: this.count, pages: Object.freeze(this.pages),
      strings: Object.freeze(this.strings), extras: this.extras,
      laneBytes: this.laneBytes, pageOverheadBytes: this.pages.length * PREPARED_PAGE_OVERHEAD,
      stringBytes: this.stringBytes, extraBytes: this.extraBytes,
      bytes: this.heldBytes,
    })
  }
}
function columnRowAt(column: PreparedColumn, k: number): number {
  return preparedRowAt(column.pages[Math.floor(k / PREPARED_PAGE_ENTRIES)], k % PREPARED_PAGE_ENTRIES)
}
/** Rebuilds one bounded page entry from the lanes. */
function preparedEntry(column: PreparedColumn, k: number): PopulatedEntry {
  const page = column.pages[Math.floor(k / PREPARED_PAGE_ENTRIES)], at = k % PREPARED_PAGE_ENTRIES
  const row = preparedRowAt(page, at), m = preparedMetadataAt(page, at), code = page.codes[m]
  const tag = code % 4, flags = Math.floor(code / 4), raw = page.values[at]
  const value = tag === TAG_NULL ? null : tag === TAG_NUMBER ? raw
    : tag === TAG_BOOLEAN ? raw !== 0 : column.strings[raw]
  const cell: SingleCellPayload = { id: cellId(row, column.col), row, col: column.col, value, styleIndex: page.styles[m] }
  if (flags & F_CACHED_SET) cell.hasCachedValue = (flags & F_CACHED) !== 0
  if (flags & F_ERROR_SET) cell.valueIsError = (flags & F_ERROR) !== 0
  if (flags & F_PROV_ENGINE) cell.valueProvenance = 'engine'
  else if (flags & F_PROV_CACHED) cell.valueProvenance = 'cached'
  const extra = column.extras.get(k)
  if (extra) Object.assign(cell, extra, extra.sharedFormula ? { sharedFormula: { ...extra.sharedFormula } } : {})
  Object.freeze(cell)
  return flags & F_UNAVAILABLE
    ? { kind: 'unavailable', row, cell, reason: 'formula-value-unavailable' }
    : { kind: 'cell', row, cell }
}
/** Membership remaining after a position (interval index + next row). */
function residualIntervals(intervals: readonly SourceRowInterval[], at: number, row: number): SourceRowInterval[] {
  if (at >= intervals.length) return []
  return [{ r0: Math.max(row, intervals[at].r0), r1: intervals[at].r1 }, ...intervals.slice(at + 1)]
}
/** FNV-1a over the normalized query; ties a session cursor to its exact query and
 * source owner. (Bitwise arithmetic here hashes text, never a cell ID.) */
function queryFingerprint(col: number, stamp: SourceStamp, intervals: readonly SourceRowInterval[], encoding: 'entries' | 'lanes'): string {
  const textKey = JSON.stringify([col, stamp.docId, stamp.sheetId, stamp.valueGen, intervals.map(i => [i.r0, i.r1]), encoding])
  let hash = 0x811c9dc5
  for (let i = 0; i < textKey.length; i++) {
    hash ^= textKey.charCodeAt(i)
    hash = Math.imul(hash, 0x01000193) >>> 0
  }
  return `${hash.toString(36)}.${intervals.length}`
}

export type PrepareOutcome =
  | { kind: 'complete' }
  | { kind: 'stale' }
  | { kind: 'cancelled' }
  | { kind: 'incomplete'; missing: readonly SourceRect[] }
  | { kind: 'error'; error: SourceFailure }
  | { kind: 'quota'; limitBytes: number; requiredBytes: number; diagnostics?: readonly WorkerDiagnostic[] }
  | { kind: 'resource-limit'; message: string }
/** Yield phases of the session's own kernels; sort phases come from sort.ts. */
export type SessionPhase = 'prepare' | 'guard' | 'project'
export interface SessionOptions {
  /** Pause background kernels at bounded yields while foreground reads run. */
  waitForForeground?: (signal: AbortSignal) => Promise<void>
  /** Optional account for local main-owned sessions only. */
  allocation?: AllocationContext
  /** Injected host yield shared by every long kernel (S4.2 scheduler). */
  yield?: YieldFunction<string>
  /** Injected clock for the 10 ms yield budget (deterministic tests). */
  now?: () => number
  /** Kernel-assigned document epoch: one per open, never reused. */
  epoch?: number
  locale?: string
  filterEvaluator?: FilterEvaluator
  /** Admission profile from the open command; selects PREPARED_BUDGETS. */
  profile?: ProfileId
  /** Explicit override of the profile budget (tests, embedders). */
  preparedBudget?: PreparedBudget
  /** Explicit document-wide worker budget (tests, embedders). */
  workerBudgetBytes?: number
}
/** Scanned value-domain entries per shared-budget charge (filter precheck). */
const DOMAIN_SCAN_CHARGE = 256
const DOMAIN_SCAN_CACHE = 64
/** Visible display slots and the logical row axis, committed with the view. */
export interface ViewCounts { readonly visible: number; readonly total: number }
/** Private draft; commitDraft publishes it atomically. */
export interface ViewDraft {
  order: RowOrder
  visibility: CompactRowVisibility
  sort: SortSpec | null
  filter: FilterSpec | null
  matches?: (row: SourceRow, filter: FilterSpec) => boolean
  selection?: GridSelection
  /** Derived from visibility when omitted. */
  counts?: ViewCounts
}
export interface CommittedView extends Required<Omit<ViewDraft, 'matches'>> {
  identity: CacheIdentity
  workbookOwner: WorkbookOwner
  geometry: SheetGeometry
}
/** Completed authoritative work, reported by long operations. The kernel decides
 * whether it may still be published (owner, epoch and cancellation checks). */
export interface OperationHooks {
  progress?(completed: number, total: number): void
}
/** Sort/filter report three completed stages each (guard or rule evaluation,
 * kernel or projection, projection or geometry guard) before committing. */
export const VIEW_OPERATION_STAGES = 3
export interface SessionMemoryStats {
  /** Bytes charged by in-flight drafts and staged preparation right now. */
  transientBytes: number
  peakTransientBytes: number
  preparedBytes: number
  viewBytes: number
  structureBytes: number
  sourceBytes: number
  retainedBytes: number
  totalBytes: number
  peakBytes: number
  limitBytes: number
  evictions: number
}
/** Outcome of materializing a sheet view (S4.3). `diagnostics` reports a
 * re-applied sort when the view was evicted across a value publication. */
export type EnsureViewOutcome =
  | { kind: 'resident'; view: SheetViewSnapshot; diagnostics?: readonly WorkerDiagnostic[] }
  | { kind: 'stale' }
  | { kind: 'cancelled' }
  | { kind: 'incomplete'; missing: readonly SourceRect[] }
  | { kind: 'error'; error: SourceFailure }
  | { kind: 'quota'; requiredBytes: number; limitBytes: number }
/** Thrown by the synchronous view() when an evicted order needs an async
 * rebuild: await ensureView() first. */
export class ViewNotResidentError extends RangeError {
  constructor(readonly sheetId: string) {
    super(`Sheet view ${sheetId} is not resident; await ensureView`)
    this.name = 'ViewNotResidentError'
  }
}
/** A view's buffers could not be admitted under the document budget (S4.3);
 * thrown by owner-free commits and the synchronous view(). Nothing changed. */
export class ViewQuotaError extends RangeError {
  constructor(readonly requiredBytes: number, readonly limitBytes: number) {
    super(`Sheet view needs ${requiredBytes} bytes beyond the ${limitBytes}-byte worker budget`)
    this.name = 'ViewQuotaError'
  }
}
/** Smallest admissible worker budget: one full-axis sheet mask. */
export const MIN_WORKER_BUDGET_BYTES = Math.ceil(MAX_ROWS / 32) * 4 + (Math.ceil(MAX_ROWS / 32 / 32) + 1) * 4
/** A configured worker budget that could never hold one sheet view. */
export class WorkerBudgetError extends RangeError {
  constructor(readonly budgetBytes: number) {
    super(`Worker budget ${budgetBytes} B is below one sheet mask (${MIN_WORKER_BUDGET_BYTES} B)`)
    this.name = 'WorkerBudgetError'
  }
}
/** Per body row of a sort: index + scratch + order + inverse Uint32 lanes. */
export const SORT_ROW_ESTIMATE_BYTES = 16
/** Per body row and key: tag Uint8 + number Float64 + string id Uint32. */
export const SORT_KEY_ESTIMATE_BYTES = 13
/** Structural handle charge: fixed part plus one record estimate per entry. */
export const STRUCTURE_BASE_BYTES = 1024
export const STRUCTURE_RECORD_BYTES = 256
export type OperationOutcome =
  | { kind: 'committed'; view: CommittedView }
  | { kind: 'refused'; refusal: OperationRefusal }
  | { kind: 'stale' }
  | { kind: 'cancelled' }
  | { kind: 'incomplete'; missing: readonly SourceRect[]; diagnostics?: readonly WorkerDiagnostic[] }
  | { kind: 'error'; error: SourceFailure }
  | { kind: 'quota'; requiredBytes: number; limitBytes: number }
/** Read-only committed view snapshot. */
export interface SheetViewSnapshot {
  readonly sheetId: string
  readonly revision: number
  readonly valueGen: number
  readonly order: RowOrder
  readonly visibility: CompactRowVisibility
  readonly sort: SortSpec | null
  readonly filter: FilterSpec | null
  readonly selection: GridSelection
  readonly identity: CacheIdentity
  readonly counts: ViewCounts
}

/** How a committed order is reproduced after eviction: the filter (and its
 * captured matcher, never re-evaluated) that was active when the sort ran. */
interface ViewRecipe {
  readonly sortFilter: FilterSpec | null
  readonly sortMatches?: (row: SourceRow, filter: FilterSpec) => boolean
}
/** Immutable committed sheet record: a commit swaps the whole record, so no
 * observer can ever read a mix of old and new order/mask/counts/revision.
 * Eviction swaps in a compact record (order/visibility null) that keeps the
 * logical state; rebuilding swaps the buffers back without a new revision. */
interface SheetState {
  readonly sheetId: string
  readonly revision: number
  readonly valueGen: number
  /** null: evicted (identity orders are free and never evicted). */
  readonly order: RowOrder | null
  /** null: evicted, rebuilt from order + filter + matcher. */
  readonly visibility: CompactRowVisibility | null
  readonly counts: ViewCounts
  readonly sort: SortSpec | null
  readonly filter: FilterSpec | null
  readonly matches?: (row: SourceRow, filter: FilterSpec) => boolean
  readonly selection: GridSelection
  /** null: not reproducible (owner-free drafts); such views are never evicted. */
  readonly recipe: ViewRecipe | null
  /** Value generation the order was computed under. */
  readonly orderValueGen: number
  /** Digest by source identity, taken when an order is evicted. */
  readonly digest?: string
}
interface ResidentState extends SheetState {
  readonly order: RowOrder
  readonly visibility: CompactRowVisibility
}
const isResidentState = (state: SheetState): state is ResidentState => state.order !== null && state.visibility !== null
type Halt = Exclude<EnsureViewOutcome, { kind: 'resident' }>
const viewKey = (sheetId: string) => JSON.stringify(['view', sheetId])
const structureKey = (sheetId: string) => JSON.stringify(['structure', sheetId])
function orderBytes(order: RowOrder): number {
  let bytes = 0
  for (const entry of order.bands) bytes += entry.sourceAtOffset.byteLength + entry.displayOffsetOfSource.byteLength
  return bytes
}
const maskBytes = (visibility: CompactRowVisibility): number => visibility.words.byteLength + visibility.summaries.byteLength
/** FNV-1a over band bounds and source rows: the order by source identity. */
function orderDigest(order: RowOrder): string {
  let hash = 0x811c9dc5
  const mix = (value: number) => { hash = Math.imul(hash ^ value, 0x01000193) >>> 0 }
  for (const entry of order.bands) {
    mix(entry.r0); mix(entry.r1)
    for (let offset = 0; offset < entry.sourceAtOffset.length; offset++) mix(entry.sourceAtOffset[offset])
  }
  return `${order.bands.length}:${hash.toString(36)}`
}
/** Upper bound of createSheetMetrics' dense row sections for an order: per
 * band Float64 sizes + Float64 prefix + Uint32 positive counts. */
function metricsUpperBound(order: RowOrder): number {
  let bytes = 0
  for (const entry of order.bands) bytes += 20 * (entry.r1 - entry.r0 + 1) + 12
  return bytes
}
const countsOf = (visibility: CompactRowVisibility): ViewCounts =>
  Object.freeze({ visible: visibility.rank(visibility.logicalCount), total: MAX_ROWS })
/** Abandons a cooperative guard at a yield when its request was cancelled or
 * its owner superseded; caught by the operation and returned as its outcome. */
class GuardHalt extends Error {
  constructor(readonly outcome: { kind: 'cancelled' } | { kind: 'stale' }) { super(outcome.kind) }
}
/** One operation's share of the document pool's transient ledger; `set` is
 * absolute and false when the bytes cannot be admitted. */
interface Charge { set(bytes: number): boolean; release(): void; adopt?(targets: readonly object[], bytes: number, held?: boolean): void }
/** A decoded region style layer as Find needs it (tableStyles/regionLayer.ts). */
export interface RegionStyleResolver { styleAt(row: number, col: number, own: XlsxCellStyle | undefined, mode?: 'print' | 'screen'): XlsxCellStyle | undefined }
/** Abandons a guard whose scratch buffer could not be admitted. */
class QuotaHalt extends Error {
  constructor(readonly requiredBytes: number) { super('quota') }
}
const EMPTY_SELECTION: GridSelection = Object.freeze({ active: null, anchor: null, ranges: Object.freeze([]) })
const matchAll = () => true
/** Deep-freezes plain selection data; typed arrays cannot be frozen and are
 * owned by the session once committed (deltas carry accounted copies). */
function freezeSelection(selection: GridSelection): GridSelection {
  const freeze = (value: unknown): unknown => {
    if (typeof value !== 'object' || value === null || ArrayBuffer.isView(value) || Object.isFrozen(value)) return value
    for (const entry of Object.values(value)) freeze(entry)
    return Object.freeze(value)
  }
  const parts = (ranges: readonly GridSelectionPart[]) => ranges.map(range => ({ rows: { ...range.rows }, cols: range.cols.map(col => ({ ...col })) }))
  return freeze({
    active: selection.active ? { ...selection.active } : null,
    anchor: selection.anchor ? { ...selection.anchor } : null,
    ranges: parts(selection.ranges),
    ...(selection.gesture ? { gesture: { ...selection.gesture, anchor: { ...selection.gesture.anchor }, prefix: parts(selection.gesture.prefix), ...(selection.gesture.part ? { part: parts([selection.gesture.part])[0] } : {}) } } : {}),
  }) as GridSelection
}
/** Guard refusals that are really waits or source failures are not refusals. */
function guardOutcome(guard: Extract<GuardOutcome, { ok: false }>, diagnostics: readonly WorkerDiagnostic[]): OperationOutcome {
  const refusal = guard.refusal
  if (refusal.reason === 'incomplete') return { kind: 'incomplete', missing: refusal.missing, diagnostics }
  if (refusal.reason === 'source-error') {
    return { kind: 'error', error: failure(refusal.code, refusal.message, refusal.retryable) }
  }
  return { kind: 'refused', refusal }
}

const pivotHandleKey = (sheetId: string, pivot: number) => JSON.stringify([sheetId, pivot])
const withCells = <C>(cells: C | undefined): { cells?: C } => cells ? { cells } : {}
const pivotCellKey = (row: number, col: number) => `${row},${col}`
function pivotOutputRects(layout: import('../xlsx/pivots/engine/place').PivotLayout): SourceRect[] {
  const rects: SourceRect[] = [{ r0: layout.rect.minRow, r1: layout.rect.maxRow, c0: layout.rect.minCol, c1: layout.rect.maxCol }]
  const external = layout.cells.filter(cell => cell.row < layout.rect.minRow || cell.row > layout.rect.maxRow || cell.col < layout.rect.minCol || cell.col > layout.rect.maxCol)
  for (const cell of external) {
    const last = rects[rects.length - 1]!
    if (last.r0 === cell.row && last.r1 === cell.row && last.c1 + 1 === cell.col) last.c1 = cell.col
    else rects.push({ r0: cell.row, r1: cell.row, c0: cell.col, c1: cell.col })
  }
  return rects
}
/** The sheet's pivot blocker index could not be admitted to the worker pool (the apply is refused for memory). */
class PivotIndexQuota extends Error {
  constructor(readonly requiredBytes: number, readonly limitBytes: number) { super('The pivot overlap index exceeds the worker memory budget.') }
}
/** A sheet's committed pivot overlays as one: a cell is answered by the last overlay whose rectangles hold it,
 * found with one point query over all of them (Task 33 perf: not a walk over every overlay). */
export function combinePivotOverlays(overlays: readonly import('../xlsx/view/contracts').ValueOverlay[], grantBytes = Infinity): import('../xlsx/view/contracts').ValueOverlay | undefined {
  if (!overlays.length) return undefined
  // Read lengths only: copying vectors and building the index must fit the
  // already-held grant, not be checked after construction.
  let rectCount = 0, protectedCount = 0, mergeCount = 0
  for (const overlay of overlays) { rectCount += overlay.rects.length; protectedCount += overlay.protectedRects.length; mergeCount += overlay.merges.length }
  const requiredBytes = 512 + OwnedRects.upperBytesFor(rectCount) + rectCount * 64 + protectedCount * 48 + mergeCount * 48
  if (!Number.isSafeInteger(requiredBytes) || requiredBytes > grantBytes) throw new PivotIndexQuota(requiredBytes, grantBytes)
  const rects = overlays.flatMap(overlay => overlay.rects)
  const protectedRects = overlays.flatMap(overlay => overlay.protectedRects)
  const merges = overlays.flatMap(overlay => overlay.merges)
  const owners = new OwnedRects(overlays.flatMap((overlay, k) => overlay.rects.map(rect => ({ rect, owner: k }))))
  return Object.freeze({
    rects, protectedRects, merges,
    cell(row: number, col: number) {
      const holders = owners.at(row, col)
      return holders.length ? overlays[Math.max(...holders)]!.cell(row, col) : undefined
    },
  })
}
/** No overlay: a pivot back at its saved view shows the sheet's own cells, their styles included (final review minor 2). */
const SAVED_VIEW_OVERLAY: import('../xlsx/view/contracts').ValueOverlay = Object.freeze({ rects: Object.freeze([]), protectedRects: Object.freeze([]), merges: Object.freeze([]), cell: () => undefined })
/** A committed pivot's overlay, as the resident path's (final review minor 2): it owns its saved area (page cells
 * included) and its current one, and nothing an earlier change showed. A cell of the current layout reads its value,
 * any other owned cell reads blank; the extent shrinks with the pivot, and a cell it grew over and left (a
 * formatting-only one, S3-V) shows its own content again. Protection is the same saved ∪ current (S3-G, S3-L). At the
 * saved view (`atSaved`) the pivot installs no overlay. */
function pivotOverlay(result: import('../xlsx/pivots/session/session').PivotApplyResult, saved: readonly SourceRect[], atSaved: boolean): import('../xlsx/view/contracts').ValueOverlay {
  if (atSaved) return SAVED_VIEW_OVERLAY
  const owned = uniqueRectList([...saved, ...pivotOutputRects(result.layout)])
  // A common change nests the new rectangle in the saved area: do not charge or scan that coverage twice.
  const rects = owned.filter((rect, index) => !owned.some((other, otherIndex) => otherIndex !== index
    && other.r0 <= rect.r0 && other.r1 >= rect.r1 && other.c0 <= rect.c0 && other.c1 >= rect.c1))
  const cells = new Map<string, import('../xlsx/view/contracts').ValueOverlayCell | null>()
  for (const cell of result.layout.cells) {
    const value = cell.value
    cells.set(pivotCellKey(cell.row, cell.col), value.kind === 'empty' ? null
      : value.kind === 'number' ? { value: value.value, ...(cell.numFmtId === undefined ? {} : { numFmtId: cell.numFmtId }) }
        : value.kind === 'text' ? { value: value.value, ...(cell.numFmtId === undefined ? {} : { numFmtId: cell.numFmtId }) }
          : { value: value.value, valueIsError: true, ...(cell.numFmtId === undefined ? {} : { numFmtId: cell.numFmtId }) })
  }
  const merges = result.layout.merges.map(rect => ({ r0: rect.minRow, r1: rect.maxRow, c0: rect.minCol, c1: rect.maxCol }))
  return Object.freeze({
    rects: Object.freeze(rects), protectedRects: Object.freeze(owned), merges: Object.freeze(merges),
    cell: (row: number, col: number) => cells.get(pivotCellKey(row, col)) ?? null,
  })
}
/** A layout's value cells as the replies carry them for the main thread's fit (Task 29): only the cells the fit reads
 * that hold a value, and none past the payload cap (codex review T29-3: the payload is bounded; no autofit then). */
function layoutCells(fitPayload: WorkerPivotHandle['fitPayload'], def: PivotTableDefinition, layout: import('../xlsx/pivots/engine/place').PivotLayout, fitBytes: number): { row: number; col: number; value: import('../xlsx/view/contracts').ValueOverlayCell }[] | undefined {
  if (fitBytes <= 0) return undefined
  const byCell = new Map(layout.cells.map(cell => [pivotCellKey(cell.row, cell.col), cell]))
  return fitPayload(def, (row, col) => {
    const cell = byCell.get(pivotCellKey(row, col))
    return !cell || cell.value.kind === 'empty' ? null
      : { value: cell.value.value, ...(cell.value.kind === 'error' ? { valueIsError: true } : {}), ...(cell.numFmtId === undefined ? {} : { numFmtId: cell.numFmtId }) }
  }, undefined, fitBytes)
}
/** Main's fit-cell grant: absent (a direct protocol client) is the full reply budget; malformed is none. */
const fitGrant = (bytes: number | undefined): number => bytes === undefined ? PIVOT_FIT_REPLY_BYTES : Number.isSafeInteger(bytes) && bytes > 0 ? Math.min(bytes, PIVOT_FIT_REPLY_BYTES) : 0
function pivotOverlayBytes(overlay: import('../xlsx/view/contracts').ValueOverlay, layout: import('../xlsx/pivots/engine/place').PivotLayout): number {
  const area = overlay.rects.reduce((sum, rect) => sum + (rect.r1 - rect.r0 + 1) * (rect.c1 - rect.c0 + 1), 0)
  if (!Number.isSafeInteger(area)) return Number.POSITIVE_INFINITY
  // A fixed per-cell charge plus a bounded upper estimate for the materialized
  // output values. Blank owned cells are included in the area charge.
  let bytes = area * PAGED_CELL_BYTES_ESTIMATE + 512
  for (const cell of layout.cells) if (cell.value.kind === 'text' || cell.value.kind === 'error') bytes += cell.value.value.length * 5
  return bytes
}
/** Upper bound for the protected/output rects and cell index before pivotOverlay builds any of them. */
function pivotOverlayUpperBytes(layout: import('../xlsx/pivots/engine/place').PivotLayout, saved: readonly SourceRect[], atSaved: boolean): number {
  if (atSaved) return 512
  const area = (rect: SourceRect) => (rect.r1 - rect.r0 + 1) * (rect.c1 - rect.c0 + 1)
  let ownedArea = area({ r0: layout.rect.minRow, r1: layout.rect.maxRow, c0: layout.rect.minCol, c1: layout.rect.maxCol })
  for (const rect of saved) ownedArea += area(rect)
  let external = 0, textBytes = 0
  for (const cell of layout.cells) {
    if (cell.row < layout.rect.minRow || cell.row > layout.rect.maxRow || cell.col < layout.rect.minCol || cell.col > layout.rect.maxCol) external++
    if (cell.value.kind === 'text' || cell.value.kind === 'error') textBytes += cell.value.value.length * 5
  }
  const outputRectUpper = saved.length + 1 + external
  const bytes = ownedArea * PAGED_CELL_BYTES_ESTIMATE + external * PAGED_CELL_BYTES_ESTIMATE
    + layout.cells.length * 64 + layout.merges.length * 48 + textBytes + OwnedRects.upperBytesFor(outputRectUpper) + 2048
  return Number.isSafeInteger(bytes) ? bytes : Number.POSITIVE_INFINITY
}

export class DocumentSession {
  private readonly formatDiagnosticCharges: Charge[] = []
  private sourceReleased = false
  private readonly projections = new Map<string, { key: string; geometry: SheetGeometry; metrics: ProjectedSheetMetrics; entry: PoolEntry; readers: number; retired: boolean }>()
  private searchState?: {
    key: string; cursor?: string; engine?: WorkbookFind; controller: AbortController;
    charge: Charge; unpins: (() => void)[]; busy: boolean; stopped: boolean;
    emittedBytes: number; formattedHitBytes: number; diagnosticBytes: number; producers: number; drained: boolean; bytes: number; incomplete: Set<string>;
    /** Region style descriptors and decoded layers this search formats with (released with it). */
    regionCharges: Charge[];
  }
  /** Stopped searches still waiting on producers that ignored their abort. */
  private readonly parkedSearches = new Set<NonNullable<DocumentSession['searchState']>>()
  private searchSerial = 0
  private projectionSerial = 0
  private readonly interruptible = new WeakMap<SourceStore, SourceStore>()
  private store(sheetId: string): SourceStore {
    const source = this.source.store(sheetId)
    let store = this.interruptible.get(source)
    if (!store) { store = interruptibleStore(source); this.interruptible.set(source, store) }
    return store
  }
  private globalGen = 0
  private workbookValueGen = INITIAL_VALUE_GEN
  private fontGen = 0
  private peakTransient = 0
  private readonly states = new Map<string, SheetState>()
  /** Insertion order is recency order (oldest first). */
  private readonly prepared = new Map<string, PreparedColumn>()
  /** Completed filter value-domain scans by (stamp, domain); see filter(). */
  private readonly domainScans = new Map<string, Extract<ValueDomainScan, { kind: 'clear' | 'refused' }>>()
  private readonly preparedPins = new Map<string, number>()
  /** Columns a sort reader still leased at session close: their bytes moved from
   * the closing pool entry to a transient charge (and stay in preparedBytes)
   * until the last lease ends. */
  private readonly closingPins = new Map<string, { bytes: number; held: PoolCharge }>()
  private readonly preparedEntries = new Map<string, PoolEntry>()
  /** Prepared working set (§12.4): prepared columns plus S13.5 display-text
   * lanes, retained and under construction. One counter, one budget. */
  private preparedBytes = 0
  /** Display-text lanes' share of preparedBytes (retained and building). */
  private displayLaneBytes = 0
  /** Lane bytes under construction, also held in each filter's transient lane share. */
  private displayLaneBuilding = 0
  /** Lane builds in progress; each holds one maxColumns slot (retained lanes hold theirs in displayLanes). */
  private displayLaneBuildSlots = 0
  private readonly displayLanes = new Map<string, DisplayLaneRecord>()
  /** Raw columns of the running prepare batch under construction (bytes held
   * in its transient charge, and dense lanes counted against maxColumns). Not in
   * preparedBytes until commit, but every prepared admission counts them, so a
   * lane build and raw staging never overlap past the budget (§12.4 peaks).
   * Prepare batches are serialized, so one batch owns these at a time. */
  private preparedStaging = 0
  private preparedStagingColumns = 0
  /** Resident columns of the running batch: never evicted for a lane. */
  private stagingKeep: ReadonlySet<string> = new Set()
  /** Shared recency of prepared columns and lanes (eviction order). */
  private useClock = 0
  private readonly preparedUse = new Map<string, number>()
  private structureBytes = 0
  private readonly structureEntries = new Map<string, PoolEntry>()
  private readonly pivotHandles = new Map<string, WorkerPivotHandle>()
  private readonly linkedCompositeCharges = new Map<string, Charge>()
  private linkedControlStage?: WorkerLinkedControlStage
  private linkedControlRevision = 0
  private readonly pivotStores = new Map<string, PivotStoreShare>()
  private readonly pivotRuntimeEntries = new Map<object, PivotRuntimeShare>()
  private formulaOutsidePivots?: boolean
  private formulaOutsidePivotsScan?: Promise<boolean | undefined>
  private formulaOutsidePivotsAbort?: AbortController
  private formulaOutsidePivotsEpoch = 0
  private pivotSerial = 0
  /** The single document-wide worker budget (§12.4): every sheet, operation and
   * retained cache of this document charges it. */
  readonly memory: MemoryPool
  /** Preparation transactions run one at a time (admission/eviction are atomic). */
  private prepareQueue: Promise<unknown> = Promise.resolve()
  /** One structural handle per sheet, valid only for its value generation; a
   * newer generation replaces (evicts) the stale entry, so this stays bounded
   * by the sheet count. */
  private readonly structures = new Map<string, StructuralIndex>()
  private published: WorkbookOwner | null = null
  private closed = false
  /** Insertion order is recency order; bounded by MAX_OPEN_SCANS. */
  private readonly scans = new Map<string, OpenScan>()
  private scanSerial = 0
  /** Session-scoped CF construction account shared by every preparation of
   * this document: concurrent preparations hold against the same cap (wired
   * to the document allocation when main-control provides one), so a full
   * worker pool refuses CF construction instead of isolating it per request. */
  private cfMemory: CfMemory | undefined
  activeSheetId: string

  constructor(readonly docId: string, readonly source: WorkbookSource, private readonly options: SessionOptions = {}) {
    if (!source.sheets.length) throw new RangeError('Workbook has no sheets')
    this.activeSheetId = source.sheets[0].sheetId
    if (options.allocation) this.source = { ...source, store: id => controlSourceStore(source.store(id), options.allocation!), bindMemory: undefined, release: async () => {} }
    const limitBytes = options.allocation?.limitBytes ?? options.workerBudgetBytes ?? WORKER_BUDGETS[options.profile ?? 'D']
    // Below one full-axis mask no sheet could ever be viewed: refuse up front.
    if (!(limitBytes >= MIN_WORKER_BUDGET_BYTES)) throw new WorkerBudgetError(limitBytes)
    this.memory = new MemoryPool({ limitBytes, ...(options.allocation ? { allocation: options.allocation } : {}) })
    this.memory.protect(this.activeSheetId)
    this.source.bindMemory?.(this.memory)
  }
  get globalViewGen(): number { return this.globalGen }
  /** Document epoch assigned by the kernel at open (1 when standalone). */
  get epoch(): number { return this.options.epoch ?? 1 }
  private get budget(): PreparedBudget {
    return this.options.preparedBudget ?? PREPARED_BUDGETS[this.options.profile ?? 'D']
  }
  get isClosed(): boolean { return this.closed }
  get publishedWorkbookIndex(): WorkbookOwner | null { return this.published }
  hasSheet(sheetId: string): boolean { return this.source.sheets.some(sheet => sheet.sheetId === sheetId) }
  /** Lazily materialized: an untouched sheet keeps no mask or order state. A
   * released session never re-creates state. */
  private state(sheetId: string): SheetState {
    if (this.closed) throw new RangeError('Session closed')
    let state = this.states.get(sheetId)
    if (!state) {
      if (!this.hasSheet(sheetId)) throw new RangeError(`Unknown sheet ${sheetId}`)
      // Compact until a view or operation needs the mask: the identity order is
      // free and the counts follow from the authored hidden intervals.
      let hidden = 0
      for (const interval of this.source.geometry(sheetId).baseHidden.intervals) hidden += interval.r1 - interval.r0 + 1
      state = Object.freeze({
        sheetId, revision: 0, valueGen: INITIAL_VALUE_GEN, order: createIdentityOrder(), visibility: null,
        counts: Object.freeze({ visible: MAX_ROWS - hidden, total: MAX_ROWS }), sort: null, filter: null, selection: EMPTY_SELECTION,
        recipe: Object.freeze({ sortFilter: null }), orderValueGen: INITIAL_VALUE_GEN,
      })
      this.states.set(sheetId, state)
    }
    return state
  }
  /** Admits a resident view's buffers under the hard limit (evicting other
   * entries first); throws ViewQuotaError and changes nothing when they cannot
   * fit. Callers retain BEFORE installing the record, so a refusal is atomic.
   * Operation commits uncharge their transient draft first, so the same bytes
   * are re-admitted, never counted twice and never forced. */
  private retainView(state: ResidentState): void {
    if (this.options.allocation) controlView(this.options.allocation, state.order, state.visibility)
    const bytes = orderBytes(state.order) + maskBytes(state.visibility)
    const entry = this.memory.retain(viewKey(state.sheetId), {
      mainOwned: false, tier: 'view', bytes, owner: state.sheetId, evictable: state.recipe !== null,
      onRelease: reason => { if (reason === 'evicted') this.evictView(state.sheetId) },
    })
    if (!entry) throw new ViewQuotaError(bytes, this.memory.limitBytes)
  }
  /** Drops the buffers of the sheet's CURRENT record (a value publication may
   * have swapped the record since it was retained); the logical state stays. */
  private evictView(sheetId: string): void {
    const state = this.states.get(sheetId)
    if (!state || !isResidentState(state)) return
    const identity = state.order.kind === 'identity'
    this.states.set(sheetId, Object.freeze({
      ...state, visibility: null, order: identity ? state.order : null,
      // The committed order's digest is taken once and kept across rebuilds, so
      // every rebuild is checked against the order the user committed.
      digest: identity ? state.digest : state.digest ?? orderDigest(state.order),
    }))
  }
  private pinView(sheetId: string): () => void {
    return this.memory.get(viewKey(sheetId))?.pin() ?? (() => {})
  }
  /** Whether the sheet's order and mask buffers are materialized. */
  isResident(sheetId: string): boolean {
    const state = this.states.get(sheetId)
    return state !== undefined && isResidentState(state)
  }
  /** Local masks own both the construction words and the constructor's copy.
   * Keep the output reservation through adoption; retainView then sees the same owner. */
  private localVisibility(build: () => CompactRowVisibility): CompactRowVisibility {
    const memory = this.options.allocation
    if (!memory) return build()
    const account = memory.reserve()
    const words = Math.ceil(MAX_ROWS / 32) * 4
    try {
      account.charge(words * 2 + 4 * (Math.ceil(MAX_ROWS / 1024) + 1) + 1024)
      const visibility = build()
      account.adopt([visibility, visibility.words, visibility.words.buffer, visibility.summaries, visibility.summaries.buffer], maskBytes(visibility) + 1024, undefined, true)
      return visibility
    } finally { account.release() }
  }
  /** Synchronous materialization: a mask-only eviction is rebuilt in place; an
   * evicted order needs the async ensureView. */
  private residentSync(sheetId: string): ResidentState {
    const state = this.state(sheetId)
    if (isResidentState(state)) return state
    if (state.order === null) throw new ViewNotResidentError(sheetId)
    const visibility = this.localVisibility(() => projectVisibility(this.source.geometry(sheetId).baseHidden, state.filter, state.order!, state.matches ?? matchAll).visibility)
    if (visibility.rank(visibility.logicalCount) !== state.counts.visible) {
      throw new RangeError(`Sheet view ${sheetId} could not be rebuilt identically`)
    }
    const next: ResidentState = Object.freeze({ ...state, order: state.order, visibility })
    this.retainView(next)
    this.states.set(sheetId, next)
    return next
  }
  identity(sheetId: string): CacheIdentity {
    const state = this.states.get(sheetId)
    if (!state && !this.hasSheet(sheetId)) throw new RangeError(`Unknown sheet ${sheetId}`)
    return Object.freeze({
      docId: this.docId, sheetId, valueGen: state?.valueGen ?? INITIAL_VALUE_GEN, fontGen: this.fontGen, viewGen: state?.revision ?? 0,
    })
  }
  workbookOwner(): WorkbookOwner {
    return Object.freeze({
      docId: this.docId,
      globalViewGen: this.globalGen,
      workbookValueGen: this.workbookValueGen,
      fontGen: this.fontGen,
      sheetVector: Object.freeze(this.source.sheets.map(({ sheetId }) => {
        const state = this.states.get(sheetId)
        return Object.freeze({ sheetId, revision: state?.revision ?? 0, valueGen: state?.valueGen ?? INITIAL_VALUE_GEN })
      })),
    })
  }
  /** Frozen snapshot of a sheet's committed view; never the live mutable state.
   *
   * IMPORTANT: throws ViewNotResidentError whenever the sheet's order buffers
   * are absent — after LRU eviction of an inactive sheet AND after a value
   * publication on any sheet with an applied sort (its order is re-derived from
   * the new values). Asynchronous callers must `await ensureView(sheetId)`
   * first; the kernel never calls view() (activateSheet/sort/filter rebuild
   * through ensureView/materialize). It may also throw ViewQuotaError when a
   * lazily built mask cannot be admitted. */
  view(sheetId: string): SheetViewSnapshot {
    return this.snapshot(this.residentSync(sheetId))
  }
  private snapshot(state: ResidentState): SheetViewSnapshot {
    const sheetId = state.sheetId
    return Object.freeze({
      sheetId: state.sheetId, revision: state.revision, valueGen: state.valueGen, order: state.order,
      visibility: state.visibility, sort: state.sort, filter: state.filter, selection: state.selection,
      identity: this.identity(sheetId), counts: state.counts,
    })
  }
  isCurrent(owner: CacheIdentity): boolean {
    return !this.closed && owner.docId === this.docId && this.hasSheet(owner.sheetId) && sameIdentity(owner, this.identity(owner.sheetId))
  }
  /** Selects the active sheet; its view is protected from eviction. Callers
   * that need its buffers await ensureView (the kernel does on activateSheet). */
  activate(sheetId: string): void {
    if (this.closed) throw new RangeError('Session closed')
    if (!this.hasSheet(sheetId)) throw new RangeError(`Unknown sheet ${sheetId}`)
    this.activeSheetId = sheetId
    this.memory.protect(sheetId)
  }
  /** Materializes a sheet view, rebuilding evicted buffers by recipe under the
   * same identity: no revision, generation or owner changes. */
  async ensureView(sheetId: string, signal: AbortSignal): Promise<EnsureViewOutcome> {
    if (this.closed) return { kind: 'stale' }
    if (!this.hasSheet(sheetId)) throw new RangeError(`Unknown sheet ${sheetId}`)
    const result = await this.materialize(sheetId, signal)
    if ('kind' in result) return result
    return { kind: 'resident', view: this.snapshot(result.state), ...(result.diagnostics ? { diagnostics: result.diagnostics } : {}) }
  }
  /** The rebuild: the sort recipe reproduces the order (verified by digest when
   * the values are unchanged), then the mask is projected from the committed
   * filter and matcher (verified by count). Nothing is installed on mismatch. */
  private async materialize(sheetId: string, signal: AbortSignal): Promise<{ state: ResidentState; diagnostics?: readonly WorkerDiagnostic[] } | Halt> {
    if (signal.aborted) return { kind: 'cancelled' }
    if (this.closed) return { kind: 'stale' }
    const state = this.state(sheetId)
    if (isResidentState(state)) return { state }
    if (state.order !== null) {
      try { return { state: this.residentSync(sheetId) } } catch (cause) {
        if (cause instanceof ViewQuotaError) return this.refusal(cause.requiredBytes)
        if (cause instanceof ValueIndexError && cause.code === 'quota') return this.refusal(cause.detail?.requiredBytes ?? MIN_WORKER_BUDGET_BYTES)
        return { kind: 'error', error: failure('page-error', (cause as Error).message) }
      }
    }
    const recipe = state.recipe!
    const geometry = this.source.geometry(sheetId)
    const charge = this.charge()
    try {
      const identityOrder = createIdentityOrder()
      // The rows the sort pinned: hidden under the filter active when it ran.
      const sortMask = this.localVisibility(() => recipe.sortFilter
        ? projectVisibility(geometry.baseHidden, recipe.sortFilter, identityOrder, recipe.sortMatches ?? matchAll).visibility
        : visibilityFromHidden(geometry.baseHidden))
      if (!charge.set(this.options.allocation ? 0 : maskBytes(sortMask))) return this.refusal(maskBytes(sortMask))
      this.memory.trim(Math.max(0, this.memory.limitBytes - this.sortEstimate(state.sort)))
      const store = this.preparedStore(sheetId)
      const result = await sortRowOrder(store, state.sort, {
        signal, stamp: store.stamp, locale: this.options.locale,
        awaitYield: work => this.afterYield(work, signal),
        hidden: hiddenSourceRowsFromDisplay(identityOrder, sortMask),
        residentWorkerBytes: this.memory.totalBytes, maxWorkerBytes: this.memory.limitBytes,
        ...(this.options.allocation ? { allocation: this.options.allocation } : {}),
        ...(this.source.retainsKeyStrings?.(sheetId) === true ? { sourceRetainsStrings: true } : {}),
        ...(this.options.yield ? { yield: phase => awaitQueryDeadline(this.options.yield!(phase), signal) } : {}),
        ...(this.options.now ? { now: this.options.now } : {}),
      })
      if (result.kind !== 'complete') {
        const outcome = sortFailure(result, state.sort)
        return outcome.kind === 'refused' ? { kind: 'error', error: failure('page-error', 'Sort refused while rebuilding an applied view') }
          : outcome as Halt
      }
      if (signal.aborted) return { kind: 'cancelled' }
      const current = this.closed ? undefined : this.states.get(sheetId)
      if (current !== state) {
        // A concurrent rebuild may already have restored the same logical view.
        return current && isResidentState(current) && current.revision === state.revision && current.valueGen === state.valueGen
          ? { state: current } : { kind: 'stale' }
      }
      const sameValues = state.orderValueGen === state.valueGen
      if (sameValues && state.digest !== undefined && orderDigest(result.order) !== state.digest) {
        return { kind: 'error', error: failure('page-error', `Sheet view ${sheetId} rebuilt a different order`) }
      }
      if (!charge.set(this.options.allocation ? 0 : maskBytes(sortMask) + result.ledger.orderBytes + result.ledger.inverseBytes)) {
        return this.refusal(result.ledger.orderBytes + result.ledger.inverseBytes)
      }
      const visibility = this.localVisibility(() => projectVisibility(geometry.baseHidden, state.filter, result.order, state.matches ?? matchAll).visibility)
      if (visibility.rank(visibility.logicalCount) !== state.counts.visible) {
        return { kind: 'error', error: failure('page-error', `Sheet view ${sheetId} rebuilt different visible rows`) }
      }
      const next: ResidentState = Object.freeze({
        ...state, order: result.order, visibility, orderValueGen: state.valueGen,
        // Kept when verified; a re-applied sort starts a new baseline.
        digest: sameValues && state.digest !== undefined ? state.digest : orderDigest(result.order),
      })
      // The rebuilt buffers move from the transient ledger to the retained view.
      charge.set(0)
      try { this.retainView(next) } catch (cause) {
        if (cause instanceof ViewQuotaError) return this.refusal(cause.requiredBytes)
        throw cause
      }
      this.states.set(sheetId, next)
      return sameValues ? { state: next } : {
        state: next,
        diagnostics: [{ code: 'view-reapplied', message: 'The sort was re-applied to newer values after its evicted order could not be reproduced' }],
      }
    } catch (cause) {
      if (cause instanceof ValueIndexError && cause.code === 'quota') return this.refusal(cause.detail?.requiredBytes ?? MIN_WORKER_BUDGET_BYTES)
      throw cause
    } finally {
      charge.release()
    }
  }
  /** Rough sort working set, used only to make room before the kernel runs;
   * the sort kernel's own aggregate budget stays the authority. */
  private sortEstimate(spec: SortSpec | null): number {
    if (!spec) return 0
    const rows = Math.max(0, spec.range.r1 - spec.range.totalsRows - (spec.range.r0 + spec.range.headerRows) + 1)
    return rows * (SORT_ROW_ESTIMATE_BYTES + SORT_KEY_ESTIMATE_BYTES * spec.keys.length)
  }
  /** A charge that could not be admitted: stale once closed, else quota. */
  private refusal(requiredBytes: number): { kind: 'stale' } | { kind: 'quota'; requiredBytes: number; limitBytes: number } {
    return this.closed ? { kind: 'stale' } : { kind: 'quota', requiredBytes, limitBytes: this.memory.limitBytes }
  }
  /** Unconditional publication of a draft onto the current state (owner-free
   * callers such as selection drafts); worker operations use commitDraft. Only
   * an unchanged or identity order stays reproducible (and evictable). Rejects
   * with ViewQuotaError, changing nothing, when the view cannot be admitted. */
  async commitView(sheetId: string, draft: ViewDraft): Promise<CommittedView> {
    if (this.closed) throw new RangeError('Session closed')
    const previous = this.state(sheetId)
    const recipe = draft.order === previous.order ? previous.recipe
      : draft.order.kind === 'identity' && draft.sort === null ? Object.freeze({ sortFilter: null }) : null
    return this.install(sheetId, draft, recipe, draft.order === previous.order ? previous.orderValueGen : previous.valueGen)
  }
  /** One validated view transaction (§§6, 10.1): publishes only when the session
   * is open and `base` is still the sheet's current owner, so a draft built
   * under a superseded value/font/view generation can never land. Returns null
   * and changes nothing otherwise. The recipe defaults to the previous one (a
   * draft that keeps the committed order). Throws ViewQuotaError, changing
   * nothing, when the view cannot be admitted under the document budget. */
  commitDraft(base: CacheIdentity, draft: ViewDraft, recipe?: ViewRecipe | null): CommittedView | null {
    if (!this.isCurrent(base)) return null
    const previous = this.state(base.sheetId)
    if (recipe === undefined) {
      return draft.order === previous.order ? this.install(base.sheetId, draft, previous.recipe, previous.orderValueGen)
        : this.install(base.sheetId, draft, null, previous.valueGen)
    }
    return this.install(base.sheetId, draft, recipe, previous.valueGen)
  }
  /** The single synchronous commit step: one immutable record swap plus the
   * workbook-global generation, with nothing awaited in between. */
  private install(sheetId: string, draft: ViewDraft, recipe: ViewRecipe | null, orderValueGen: number): CommittedView {
    const previous = this.state(sheetId)
    const next: ResidentState = Object.freeze({
      sheetId, revision: previous.revision + 1, valueGen: previous.valueGen,
      order: draft.order, visibility: draft.visibility, counts: draft.counts ?? countsOf(draft.visibility),
      sort: draft.sort, filter: draft.filter, matches: draft.matches,
      selection: draft.selection ? freezeSelection(draft.selection) : previous.selection,
      recipe, orderValueGen,
    })
    // Admission first (throws ViewQuotaError): a refused commit changes nothing.
    this.retainView(next)
    this.stopSearch()
    this.states.set(sheetId, next)
    this.globalGen++
    return Object.freeze({
      identity: this.identity(sheetId), workbookOwner: this.workbookOwner(), geometry: this.source.geometry(sheetId),
      order: next.order, visibility: next.visibility, counts: next.counts, sort: next.sort, filter: next.filter,
      selection: next.selection,
    })
  }
  /** Source/evaluation value publication for one sheet (§10.1). The store has
   * already published the new stamp; the session follows it so identity and
   * store stay in lockstep. Prepared columns and structural handles of the dead
   * stamp become unreachable and are dropped and uncharged here. */
  publishValues(sheetId: string): void {
    if (this.closed) throw new RangeError('Session closed')
    const state = this.state(sheetId)
    const stamp = this.store(sheetId).stamp
    if (stamp.valueGen <= state.valueGen) throw new RangeError('A value publication must advance the source stamp')
    this.stopSearch()
    // One rule for resident and evicted views: an applied sort is re-derived
    // from the new values on next use (ensureView reports `view-reapplied`), so
    // its buffers are dropped here. Orders without a recipe are kept as is.
    const rederive = state.order !== null && state.order.kind !== 'identity' && state.recipe !== null
    if (rederive) this.memory.get(viewKey(sheetId))?.release()
    this.states.set(sheetId, Object.freeze({
      ...state, valueGen: stamp.valueGen,
      ...(rederive || (state.order === null) ? { order: null, visibility: null, digest: undefined } : {}),
    }))
    this.workbookValueGen++
    for (const [key, column] of [...this.prepared]) {
      if (column.stamp.sheetId !== sheetId || sameStamp(column.stamp, stamp)) continue
      // Invalidated leases are unreadable, but their storage stays charged
      // until the final reader exits; a pin only shields pool eviction.
      if (this.preparedPins.has(key)) continue
      this.dropPrepared(key)
    }
    this.dropStructure(sheetId)
  }
  private releasePivotRuntime(key: object): void {
    const shared = this.pivotRuntimeEntries.get(key)
    if (!shared) return
    shared.refs--
    if (shared.refs <= 0) {
      shared.entry.release()
      this.pivotRuntimeEntries.delete(key)
    }
  }
  /** `fitGrantBytes`: main's grant for the reply's fit cells (Task 29 r2): the cells stop within it, none at 0. */
  async pivotOpen(sheetId: string, pivot: number, grantBytes: number, signal: AbortSignal, fitGrantBytes?: number): Promise<WorkerPivotOutcome> {
    const fitBytes = fitGrant(fitGrantBytes)
    if (this.closed || signal.aborted) return { kind: 'cancelled' }
    if (!Number.isSafeInteger(pivot) || pivot < 0 || !Number.isSafeInteger(grantBytes) || grantBytes <= 0) return { kind: 'refused', feature: 'pivot-protocol-invalid', message: 'The pivot session request is invalid.' }
    let assets: WorkerPivotAssets | undefined
    const construction = this.memory.charge()
    try { assets = await this.source.pivotAssets?.(sheetId, signal, this.options.profile ?? 'D', construction) }
    catch (cause) {
      if (signal.aborted) return { kind: 'cancelled' }
      const quota = cause as { code?: unknown; requiredBytes?: unknown; limitBytes?: unknown }
      if (quota.code === 'resource-limit' && typeof quota.requiredBytes === 'number' && typeof quota.limitBytes === 'number') {
        return { kind: 'quota', requiredBytes: quota.requiredBytes, limitBytes: quota.limitBytes }
      }
      return { kind: 'refused', feature: 'pivot-open-failed', message: cause instanceof Error ? cause.message.slice(0, 256) : 'Pivot data could not be opened.' }
    }
    finally { construction.release() }
    if (signal.aborted || this.closed) return { kind: 'cancelled' }
    if (!assets) return { kind: 'refused', feature: 'pivot-source-unavailable', message: 'This worker source has no interactive pivot runtime.' }
    // Held from here (R2-2): every early return gives it back, so cached assets nobody holds are freed.
    const releaseAssets = assets.retain?.()
    let assetsTransferred = false
    const early = <T>(outcome: T): T => { releaseAssets?.(); assetsTransferred = true; return outcome }
    const def = assets.tables[pivot]
    if (!def) return early({ kind: 'refused', feature: 'pivot-definition-unsupported', message: `Pivot ${pivot} is not present on sheet ${sheetId}.` })
    const cache = assets.cache(def)
    if (!cache) return early({ kind: 'refused', feature: 'pivot-cache-unreadable', message: `Pivot ${def.name} has no readable cache definition.` })
    const handleKey = pivotHandleKey(sheetId, pivot)
    const prior = this.pivotHandles.get(handleKey)
    if (prior) return early({ kind: 'open', revision: prior.committedWireRevision, def: prior.session.def, menu: prior.menu(prior.session.def, prior.cache, prior.session.view, prior.assets.date1904), ...withCells(layoutCells(prior.fitPayload, prior.session.def, prior.session.layout, fitBytes)), created: false })
    const runtimeKey = assets.runtimeKey
    const runtimeBytes = assets.retainedBytes + assets.metadataBytes
    let runtimeHeld = false
    if (runtimeBytes > 0) {
      const sharedRuntime = this.pivotRuntimeEntries.get(runtimeKey)
      if (sharedRuntime) sharedRuntime.refs++
      else {
        const entry = this.memory.retain(`pivot-runtime:${this.docId}:${this.pivotSerial++}`, {
          tier: 'source', owner: sheetId, bytes: runtimeBytes, evictable: false,
        })
        if (!entry) return early({ kind: 'quota', requiredBytes: runtimeBytes, limitBytes: this.memory.limitBytes })
        this.pivotRuntimeEntries.set(runtimeKey, { entry, refs: 1 })
      }
      runtimeHeld = true
    }
    let runtimeTransferred = false
    let share: PivotStoreShare | undefined
    let shareHeld = false
    const releaseShare = () => {
      if (!shareHeld || !share) return
      shareHeld = false
      share.refs--
      if (share.refs > 0) return
      if (share.pending && !share.store) share.controller?.abort()
      share.entry?.release()
      if (this.pivotStores.get(share.key) === share) this.pivotStores.delete(share.key)
    }
    const releaseRuntime = () => {
      if (!runtimeHeld || runtimeTransferred) return
      runtimeHeld = false
      this.releasePivotRuntime(runtimeKey)
    }
    try {
    const { RECORD_LIMITS } = await import('../xlsx/pivots/engine/records')
    const profile = this.options.profile ?? 'D'
    const limits = { ...RECORD_LIMITS[profile], maxBytes: Math.min(RECORD_LIMITS[profile].maxBytes, grantBytes) }
    // Task 32 (§7.7): a refreshOnLoad pivot whose source range is a sheet of this workbook is rebuilt from that sheet's
    // cells, read through the worker's store; its saved records (stale, or absent with saveData="0") are not decoded.
    let refreshSource: CellReader | undefined
    if (cache.refreshOnLoad && assets.source) {
      try { refreshSource = await assets.source(cache, signal) } catch { refreshSource = undefined }
      if (signal.aborted || this.closed) { releaseShare(); return { kind: 'cancelled' } }
    }
    if (refreshSource) {
      // A private share: the rebuilt store is admitted (and charged) by the session's admitStore below.
      share = { key: `pivot-refresh:${this.docId}:${this.pivotSerial++}`, refs: 1 }
      shareHeld = true
    } else {
      const cacheKey = JSON.stringify([cache.cacheId, cache.partPath, cache.recordsPartPath ?? ''])
      share = this.pivotStores.get(cacheKey)
      if (share && !share.pending && (!share.store || !share.entry?.live)) {
        if (this.pivotStores.get(cacheKey) === share) this.pivotStores.delete(cacheKey)
        share = undefined
      }
      if (!share) {
        share = { key: cacheKey, refs: 0, controller: new AbortController() }
        const current = share
        current.pending = (async () => {
          const decode = this.memory.charge()
          try {
            const decodeLimits = { ...limits, admitBytes: (bytes: number) => decode.set(bytes) }
            const records = await assets!.records(cache, current.controller!.signal, decodeLimits)
            if (current.controller!.signal.aborted || this.closed || this.pivotStores.get(cacheKey) !== current || current.refs === 0) return undefined
            if (!records.ok) { current.quota = records.quota ? { ...records.quota, limitBytes: this.memory.limitBytes } : undefined; return undefined }
            const key = `pivot-record-store:${this.docId}:${this.pivotSerial++}`
            const entry = this.memory.retain(key, { tier: 'source', owner: sheetId, bytes: records.store.bytes, evictable: false })
            if (!entry) { current.quota = { requiredBytes: records.store.bytes, limitBytes: this.memory.limitBytes }; return undefined }
            current.store = records.store
            current.entry = entry
            return current
          } finally { decode.release() }
        })().catch(() => {
          if (this.pivotStores.get(cacheKey) === current) this.pivotStores.delete(cacheKey)
          return undefined
        }).finally(() => { current.pending = undefined })
        this.pivotStores.set(cacheKey, current)
      }
      // Count this open before any await. It protects a shared decode/store from a failing sibling.
      share.refs++
      shareHeld = true
      if (share.pending) {
        let abortListener: (() => void) | undefined
        const reservedShare = share, pending = share.pending
        const result = await Promise.race([
          pending.then(value => ({ value })),
          new Promise<{ aborted: true }>(resolve => {
            abortListener = () => resolve({ aborted: true })
            signal.addEventListener('abort', abortListener, { once: true })
          }),
        ])
        if (abortListener) signal.removeEventListener('abort', abortListener)
        if ('aborted' in result) { releaseShare(); return { kind: 'cancelled' } }
        share = result.value ?? reservedShare
        // A decode failure removes the shared slot; this opener still releases its reservation.
        if (!result.value) {
          const quota = share.quota
          releaseShare()
          return signal.aborted || this.closed ? { kind: 'cancelled' } : quota ? { kind: 'quota', ...quota }
            : { kind: 'refused', feature: 'pivot-records-limit', message: `Pivot cache ${cache.cacheId} could not be admitted under the worker profile cap.` }
        }
      }
      if (signal.aborted || this.closed) { releaseShare(); return { kind: 'cancelled' } }
      if (!share.store || !share.entry?.live) {
        const quota = share.quota
        releaseShare()
        return quota ? { kind: 'quota', ...quota } : { kind: 'refused', feature: 'pivot-records-limit', message: `Pivot cache ${cache.cacheId} could not be admitted under the worker profile cap.` }
      }
    }
    let saved: CellReader
    try { saved = await assets.saved(def, signal) }
    catch (cause) { releaseShare(); return signal.aborted ? { kind: 'cancelled' } : { kind: 'refused', feature: 'pivot-saved-cells-unavailable', message: cause instanceof Error ? cause.message.slice(0, 256) : 'Saved pivot cells could not be read.' } }
    if (signal.aborted || this.closed) { releaseShare(); return { kind: 'cancelled' } }
    const existing = this.pivotHandles.get(handleKey)
    if (existing) { releaseShare(); return { kind: 'open', revision: existing.committedWireRevision, def: existing.session.def, menu: existing.menu(existing.session.def, existing.cache, existing.session.view, existing.assets.date1904), ...withCells(layoutCells(existing.fitPayload, existing.session.def, existing.session.layout, fitBytes)), created: false } }
    const [{ openPivotSession }, { pivotMenuModel }, { savedPivotLayout }, { pivotFitPayload }] = await Promise.all([import('../xlsx/pivots/session/session'), import('../xlsx/pivots/session/menu'), import('../xlsx/pivots/savedLayout'), import('../xlsx/pivots/session/autofit')])
    if (signal.aborted || this.closed) { releaseShare(); return { kind: 'cancelled' } }
    // By sheet and name (R2-4); an unqualified source naming same-named pivots on several sheets links none (S3-Q).
    const links = linkPivotCharts(assets.linkedCharts.map(item => ({ ...item, pivot: item.chart.pivot })), { sheet: def.sheet, name: String(def.name ?? '') }, assets.pivots ?? [{ sheet: def.sheet, name: String(def.name ?? '') }])
    if (links.ambiguous) { releaseShare(); return { kind: 'refused', feature: 'pivot-chart-mapping', message: `Pivot table ${def.name} cannot follow its charts: a chart names "${def.name}" without its sheet, and more than one sheet has a pivot table of that name.` } }
    const linked = links.charts
    const linkedCharts = linked.map(item => item.chart)
    const chartGate = linkedCharts.length ? (await import('../xlsx/pivots/session/charts')).pivotChartGate : undefined
    const held = share
    // A refresh's construction is admitted to the pool as it grows (codex review T32-1); the store's own entry takes
    // over once admitted, and this charge ends with the open.
    const building = refreshSource ? this.memory.charge() : undefined
    // Ruling S3-AC: the other pivots' saved areas (vacated cells included: each protects its own) and the areas their
    // commits show, from the sheet's blocker index (one point query per cell; Task 33 perf); then the sheet's cells.
    const savedRectsOf = (table: PivotTableDefinition) => (savedPivotLayout(table)?.rects ?? []).map(rect => ({ r0: rect.minRow, r1: rect.maxRow, c0: rect.minCol, c1: rect.maxCol }))
    const other = (row: number, col: number, measured: boolean) => this.pivotBlockers(sheetId, assets.tables, savedRectsOf).find(row, col, owner => owner.pivot !== pivot && owner.measured === measured) !== undefined
    // Measured (S3-AO): another pivot's current area, or a cell with a value. Unmeasured (S3-AC): the structure, or a
    // cell another pivot vacated but still protects.
    const occupied = (row: number, col: number): boolean => other(row, col, true) || assets.occupied(row, col)
    const unmeasured = (row: number, col: number): boolean => Boolean(assets.blocked?.(row, col)) || (other(row, col, false) && !other(row, col, true))
    const opened = openPivotSession({ def, cache, ...(held.store ? { store: held.store } : {}), date1904: assets.date1904, saved,
      occupied, unmeasured, linkedCharts, ...(chartGate ? { chartGate } : {}),
      ...(refreshSource ? {
        source: refreshSource, limits: { ...limits, admitBytes: (bytes: number) => building!.set(bytes) },
        admitStore: (store: import('../xlsx/pivots/engine/records').RecordStore, metadataBytes: number) => {
          // The rebuilt cache's metadata is retained with the store for the handle's life (codex re-review T32-R2-2).
          const entry = this.memory.retain(`pivot-refresh-store:${this.docId}:${this.pivotSerial++}`, { tier: 'source', owner: sheetId, bytes: store.bytes + metadataBytes, evictable: false })
          if (!entry) return undefined
          held.store = store
          held.entry = entry
          return { release: () => {} }   // the share's release frees the entry (handle release or a failed open)
        },
      } : {}) })
    building?.release()
    if (!opened.ok) { releaseShare(); return { kind: 'refused', feature: opened.diagnostic.feature, message: opened.diagnostic.message } }
    // The session's cache (a refreshOnLoad pivot's rebuilt one): its definitions index it (PR #57 review).
    const sessionCache = opened.value.cache
    const handle: WorkerPivotHandle = { sheetId, pivot, assets, def, savedDef: def, cache: sessionCache, session: opened.value, savedRects: pivotOutputRects(opened.value.layout), menu: pivotMenuModel, fitPayload: pivotFitPayload, share, runtimeHeld,
      linkedCharts: linked.map(({ sheetId, partPath, treePath }) => ({ sheetId, partPath, treePath })),
      releaseAssets,
      highestWireRevision: 0, committedWireRevision: 0, requestRevision: 0, serial: 0 }
    this.pivotHandles.set(handleKey, handle)
    shareHeld = false
    runtimeTransferred = true
    assetsTransferred = true
    return { kind: 'open', revision: 0, def: opened.value.def, menu: pivotMenuModel(opened.value.def, sessionCache, opened.value.view, assets.date1904), ...withCells(layoutCells(pivotFitPayload, opened.value.def, opened.value.layout, fitBytes)), created: true, handle }
    } finally {
      releaseShare()
      releaseRuntime()
      if (!assetsTransferred) releaseAssets?.()
    }
  }
  pivotApply(sheetId: string, pivot: number, baseRevision: number, requestRevision: number, delta: import('../xlsx/pivots/session/delta').PivotDelta | 'reset', grantBytes: number, fitGrantBytes?: number): WorkerPivotOutcome {
    const handle = this.pivotHandles.get(pivotHandleKey(sheetId, pivot))
    if (!handle || this.closed) return { kind: 'refused', feature: 'pivot-session-released', message: 'The pivot session is not open.' }
    if (this.linkedControlStage?.targets.some(target => target.key === pivotHandleKey(sheetId, pivot))) this.cancelControlApply()
    if (!Number.isSafeInteger(baseRevision) || baseRevision < 0 || baseRevision > handle.committedWireRevision
      || !Number.isSafeInteger(requestRevision) || requestRevision <= handle.requestRevision
      || !Number.isSafeInteger(grantBytes) || grantBytes <= 0) return { kind: 'stale' }
    handle.requestRevision = requestRevision
    if (handle.staged) { handle.staged.result.hold?.release(); handle.staged.entry.release() }
    handle.staged = undefined
    let applied: ReturnType<typeof handle.session.apply>
    let deltaBytes = 0
    const candidateHolds: Array<{ bytes: number; release(): void }> = []
    try { applied = delta === 'reset' ? handle.session.reset() : handle.session.apply(delta, {
      admitCandidateBytes: extraBytes => {
      if (extraBytes > grantBytes) throw new PivotIndexQuota(extraBytes, grantBytes)
      const entry = this.memory.retain(`pivot-delta:${this.docId}:${sheetId}:${pivot}:${requestRevision}:${handle.serial++}`, {
        tier: 'source', owner: sheetId, bytes: extraBytes, evictable: false,
      })
      if (!entry) throw new PivotIndexQuota(extraBytes, this.memory.limitBytes)
      deltaBytes += extraBytes
      let held = true
      const hold = { bytes: extraBytes, release: () => { if (!held) return; held = false; entry.release() } }
      candidateHolds.push(hold)
      return hold
      },
      admitLayoutBytes: extraBytes => {
        const required = deltaBytes + extraBytes
        if (!Number.isSafeInteger(required) || required > grantBytes) throw new PivotIndexQuota(required, grantBytes)
        const charge = this.memory.charge()
        if (!charge.set(extraBytes)) { charge.release(); throw new PivotIndexQuota(required, this.memory.limitBytes) }
        let held = true
        return {
          get bytes() { return charge.bytes },
          resize: (bytes: number) => {
            const required = deltaBytes + bytes
            if (!Number.isSafeInteger(required) || required > grantBytes) throw new PivotIndexQuota(required, grantBytes)
            if (!charge.set(bytes)) throw new PivotIndexQuota(required, this.memory.limitBytes)
            return true
          },
          release: () => { if (!held) return; held = false; charge.release() },
        }
      },
    }) }
    catch (error) {
      for (const hold of candidateHolds) hold.release()
      if (error instanceof PivotIndexQuota) return { kind: 'quota', requiredBytes: error.requiredBytes, limitBytes: error.limitBytes }
      throw error
    }
    if (!applied.ok) return { kind: 'refused', feature: applied.diagnostic.feature, message: applied.diagnostic.message }
    const atSaved = applied.value.def === handle.savedDef
    const extraBytes = applied.value.hold?.bytes ?? 0
    const overlayUpper = pivotOverlayUpperBytes(applied.value.layout, handle.savedRects, atSaved)
    const upperRequired = extraBytes + overlayUpper
    const overlayCharge = this.memory.charge()
    if (!Number.isSafeInteger(upperRequired) || upperRequired > grantBytes || !overlayCharge.set(overlayUpper)) {
      overlayCharge.release()
      applied.value.hold?.release()
      return { kind: 'quota', requiredBytes: upperRequired, limitBytes: grantBytes }
    }
    let overlay: import('../xlsx/view/contracts').ValueOverlay
    try { overlay = pivotOverlay(applied.value, handle.savedRects, atSaved) }
    catch (error) { overlayCharge.release(); applied.value.hold?.release(); throw error }
    // Plus its share of the sheet's composite overlay index, built when it commits (perf round 2).
    const bytes = pivotOverlayBytes(overlay, applied.value.layout) + OwnedRects.upperBytesFor(overlay.rects.length)
    const requiredBytes = extraBytes + bytes
    if (!Number.isSafeInteger(bytes) || !Number.isSafeInteger(requiredBytes) || requiredBytes > grantBytes) {
      overlayCharge.release()
      applied.value.hold?.release()
      return { kind: 'quota', requiredBytes, limitBytes: grantBytes }
    }
    if (!overlayCharge.set(bytes)) {
      overlayCharge.release()
      applied.value.hold?.release()
      return { kind: 'quota', requiredBytes, limitBytes: this.memory.limitBytes }
    }
    // Transfer the synchronous preflight to a retained entry without leaving either lifetime uncharged.
    overlayCharge.release()
    const revision = Math.max(handle.highestWireRevision, handle.committedWireRevision, handle.session.revision) + 1
    const entry = this.memory.retain(`pivot-overlay:${this.docId}:${sheetId}:${pivot}:${revision}:${handle.serial++}`, {
      tier: 'source', owner: sheetId, bytes, evictable: false,
    })
    if (!entry) { applied.value.hold?.release(); return { kind: 'quota', requiredBytes: bytes, limitBytes: this.memory.limitBytes } }
    handle.highestWireRevision = revision
    handle.staged = { wireRevision: revision, requestRevision, result: applied.value, overlay, entry }
    const fitBytes = fitGrant(fitGrantBytes)
    const cells = fitBytes > 0 ? handle.fitPayload(applied.value.def, (row, col) => overlay.cell(row, col), undefined, fitBytes) : undefined
    // The published extent is the overlay's protected bounds, exactly as the stores' `extent` reads it (S3-H).
    return { kind: 'apply', revision, ...(applied.value.notice ? { notice: applied.value.notice } : {}), ...(atSaved ? { atSaved: true as const } : {}), def: applied.value.def, menu: handle.menu(applied.value.def, applied.value.cache, applied.value.view, handle.assets.date1904), rects: overlay.rects, merges: overlay.merges,
      ...overlayUsedCounts(overlay.protectedRects), overlayExtent: overlayUsedExtent(overlay.protectedRects), charts: applied.value.charts.map((chart, index) => ({ ...handle.linkedCharts[index]!, chart })), ...withCells(cells),
      protectedRects: overlay.protectedRects }
  }
  /** Stage the complete, bounded target fan-out before making any pivot or control selection visible. */
  async controlApply(revision: number, grantBytes: number, selection: import('../xlsx/view/contracts').LinkedControlSelection,
    targets: readonly import('../xlsx/view/contracts').LinkedControlPivotTarget[], signal: AbortSignal): Promise<WorkerLinkedControlOutcome> {
    const { validateLinkedControlOperation, resolveWorkerControlLink } = await import('../xlsx/pivots/slicers/transaction')
    if (this.closed || signal.aborted) return { kind: 'cancelled' }
    if (!validateLinkedControlOperation(selection) || !Number.isSafeInteger(revision)
      || !Number.isSafeInteger(grantBytes) || grantBytes < 1 || !Array.isArray(targets)
      || targets.length < 1 || targets.length > MAX_LINKED_CONTROL_TARGETS
      || ('selectedItemIds' in selection && selection.selectedItemIds.length > MAX_LINKED_CONTROL_ITEMS)) {
      return { kind: 'refused', feature: 'pivot-control-protocol-invalid', message: 'The linked-control request is invalid or exceeds its target, item or memory bound.' }
    }
    if (revision <= this.linkedControlRevision) return { kind: 'stale' }
    // Task 40 implements pivot-cache controls only. A table cache uses a distinct
    // source-row FilterSpec transaction and must never be mistaken for a pivot apply.
    if (selection.kind === 'tableSlicerSelection') return { kind: 'refused', feature: 'pivot-control-table-unverified', message: 'Table slicer filtering is not verified yet.' }
    this.cancelControlApply()
    const seen = new Set<string>()
    const resolved: Array<{ target: import('../xlsx/view/contracts').LinkedControlPivotTarget; handle: WorkerPivotHandle; key: string }> = []
    for (const target of targets) {
      const key = pivotHandleKey(target.sheetId, target.pivot), id = JSON.stringify([target.sheetId, target.pivot])
      const handle = this.pivotHandles.get(key)
      if (seen.has(id) || !handle || !Number.isSafeInteger(target.baseRevision) || target.baseRevision !== handle.committedWireRevision
        || target.name !== handle.def.name || target.cacheId !== handle.cache.cacheId || handle.staged) {
        return { kind: 'refused', feature: 'pivot-control-target-stale', message: 'A linked pivot target is missing, duplicated, staged elsewhere, or no longer matches its saved cache linkage.' }
      }
      seen.add(id); resolved.push({ target, handle, key })
    }
    const targetLinks = resolved.map(({ target }) => ({ name: target.name, cacheId: target.cacheId }))
    const controlLinks = resolved.map(({ handle }) => resolveWorkerControlLink(selection, handle.assets.controlLinks ?? [], targetLinks))
    const badLink = controlLinks.find(result => !result.ok)
    if (badLink && !badLink.ok) return { kind: 'refused', feature: badLink.feature, message: badLink.message }
    const canonicalLink = controlLinks[0]?.ok ? JSON.stringify(controlLinks[0].link) : undefined
    if (!canonicalLink || controlLinks.some(result => !result.ok || JSON.stringify(result.link) !== canonicalLink)) {
      return { kind: 'refused', feature: 'pivot-control-linkage-unknown', message: 'Linked pivot targets do not agree on the saved workbook control linkage.' }
    }
    if (resolved.length > 1) {
      // Ruling S5-C: the linked-pivots-with-different-layouts route is still an owner recipe.
      // Compare the bounded view structure before allocating any target candidates.
      const layoutKeys = resolved.map(({ handle }) => JSON.stringify([
        handle.session.view.rows, handle.session.view.cols, handle.session.view.data,
        handle.session.view.fields.map(field => [field.subtotals, field.subtotalTop, field.compact, field.outline, field.insertBlankRow, field.fillDownLabels]),
        handle.def.dataOnRows,
      ]))
      if (new Set(layoutKeys).size !== 1) return { kind: 'refused', feature: 'pivot-control-linked-layout-unverified', message: 'Linked pivots with different layouts are not verified yet.' }
    }
    const replyGrant = Math.floor(grantBytes / 3)
    const compositeGrant = Math.floor(grantBytes / 6)
    const candidateGrant = grantBytes - replyGrant - compositeGrant
    const perTarget = Math.floor(candidateGrant / resolved.length)
    if (replyGrant < 1 || compositeGrant < 1 || perTarget < 1) return { kind: 'quota', requiredBytes: grantBytes + 1, limitBytes: grantBytes }
    // Reserve the worst-case wire reply before any pivot candidate or reply graph is built.
    const replyCharge = this.charge()
    if (!replyCharge.set(replyGrant)) { replyCharge.release(); return { kind: 'quota', requiredBytes: replyGrant, limitBytes: this.memory.limitBytes } }
    const sheetIds = [...new Set(resolved.map(item => item.target.sheetId))]
    const compositeCharges = new Map<string, Charge>()
    const perSheetCompositeGrant = Math.floor(compositeGrant / sheetIds.length)
    for (const sheetId of sheetIds) {
      const charge = this.charge()
      if (perSheetCompositeGrant < 1 || !charge.set(perSheetCompositeGrant)) {
        charge.release(); replyCharge.release()
        for (const other of compositeCharges.values()) other.release()
        return { kind: 'quota', requiredBytes: compositeGrant, limitBytes: this.memory.limitBytes }
      }
      compositeCharges.set(sheetId, charge)
    }
    const stagedTargets: NonNullable<WorkerLinkedControlStage['targets']> = []
    const releaseAll = () => {
      for (const entry of stagedTargets) this.cancelPivotApply(entry.sheetId, entry.pivot, entry.staged.requestRevision)
      replyCharge.release()
      for (const charge of compositeCharges.values()) charge.release()
    }
    this.linkedControlRevision = revision
    for (const { target, handle, key } of resolved) {
      if (signal.aborted || this.closed) { releaseAll(); return { kind: 'cancelled' } }
      const applied = this.pivotApply(target.sheetId, target.pivot, target.baseRevision, target.requestRevision, target.delta, perTarget, 0)
      if (applied.kind !== 'apply') {
        releaseAll()
        return applied.kind === 'quota' ? { kind: 'quota', requiredBytes: applied.requiredBytes ?? perTarget, limitBytes: applied.limitBytes }
          : applied.kind === 'cancelled' ? applied
            : { kind: 'refused', feature: applied.kind === 'refused' ? applied.feature : 'pivot-control-target-stale', message: applied.kind === 'refused' ? applied.message : 'A linked pivot candidate became stale.' }
      }
      const staged = handle.staged
      if (!staged || staged.requestRevision !== target.requestRevision || staged.wireRevision !== applied.revision) {
        this.cancelPivotApply(target.sheetId, target.pivot, target.requestRevision)
        releaseAll()
        return { kind: 'stale' }
      }
      const result: Extract<import('../xlsx/view/contracts').WorkerResult, { kind: 'pivotApply' }> = {
        kind: 'pivotApply', revision: applied.revision, ...(applied.notice ? { notice: applied.notice } : {}), ...(applied.atSaved ? { atSaved: true } : {}),
        def: applied.def, menu: applied.menu, rects: applied.rects, protectedRects: applied.protectedRects, overlayExtent: applied.overlayExtent,
        merges: applied.merges, usedRows: applied.usedRows, usedCols: applied.usedCols, charts: applied.charts,
        ...(applied.cells ? { cells: applied.cells } : {}),
      }
      stagedTargets.push({ id: JSON.stringify([target.sheetId, target.pivot]), key, sheetId: target.sheetId, pivot: target.pivot, revision: applied.revision, handle, staged, result })
    }
    const response = { kind: 'controlApply' as const, revision, selection, targets: stagedTargets.map(({ id, sheetId, pivot, revision: targetRevision, result }) => ({ id, sheetId, pivot, revision: targetRevision, result })) }
    const replyBytes = estimatePayloadBytes(response)
    if (!Number.isSafeInteger(replyBytes) || replyBytes > replyGrant || !replyCharge.set(replyBytes)) {
      releaseAll()
      return { kind: 'quota', requiredBytes: replyBytes, limitBytes: replyGrant }
    }
    const composites = new Map<string, import('../xlsx/view/contracts').ValueOverlay | undefined>()
    const deps: WorkerLinkedControlStage['deps'] = []
    for (const sheetId of sheetIds) {
      const candidateHandles = new Map(stagedTargets.filter(target => target.sheetId === sheetId).map(target => [target.handle, target.staged]))
      const overlays = [...this.pivotHandles.values()].filter(handle => handle.sheetId === sheetId).flatMap(handle => {
        const candidate = candidateHandles.get(handle)
        if (candidate) return candidate.overlay?.rects.length ? [candidate.overlay] : []
        const committed = handle.committed
        // Snapshot every same-sheet non-target handle, including the absent-committed
        // state: a first commit between apply and commit must go stale (PR #60 R7).
        deps.push({ handle, committed })
        if (!committed?.overlay?.rects.length) return []
        return [committed.overlay]
      })
      let composite: import('../xlsx/view/contracts').ValueOverlay | undefined
      try { composite = combinePivotOverlays(overlays, perSheetCompositeGrant) }
      catch (error) {
        releaseAll()
        if (error instanceof PivotIndexQuota) return { kind: 'quota', requiredBytes: error.requiredBytes, limitBytes: error.limitBytes }
        throw error
      }
      const rects = composite?.rects.length ?? 0, protectedRects = composite?.protectedRects.length ?? 0, merges = composite?.merges.length ?? 0
      // The candidate index and copied rectangle vectors are charged before combinePivotOverlays allocates them.
      const compositeBytes = 512 + OwnedRects.upperBytesFor(rects) + rects * 64 + protectedRects * 48 + merges * 48
      const charge = compositeCharges.get(sheetId)!
      if (!Number.isSafeInteger(compositeBytes) || compositeBytes > perSheetCompositeGrant || !charge.set(compositeBytes)) {
        releaseAll()
        return { kind: 'quota', requiredBytes: compositeBytes, limitBytes: perSheetCompositeGrant }
      }
      composites.set(sheetId, composite)
    }
    this.linkedControlStage = { revision, selection, targets: stagedTargets, replyCharge, composites, compositeCharges, deps }
    return response
  }
  /** Synchronous all-target commit: validation, pivot state, overlays and per-sheet generations publish in one worker turn. */
  controlCommit(revision: number, signal: AbortSignal): WorkerLinkedControlOutcome {
    const stage = this.linkedControlStage
    if (!stage || stage.revision !== revision || this.closed || signal.aborted) return signal.aborted ? { kind: 'cancelled' } : { kind: 'stale' }
    if (!stage.targets.every(({ handle, staged, revision: targetRevision }) => handle.staged === staged && staged.wireRevision === targetRevision && handle.session.canCommit(staged.result))) {
      this.cancelControlApply(revision)
      return { kind: 'stale' }
    }
    // Every other same-sheet pivot must be untouched since staging: an
    // independent commit, release, or a first commit from no overlay would
    // otherwise have its displayed values silently restored by this publication.
    const live = new Set(this.pivotHandles.values())
    if (!stage.deps.every(dep => live.has(dep.handle) && dep.handle.committed === dep.committed)) {
      this.cancelControlApply(revision)
      return { kind: 'stale' }
    }
    // A handle opened after staging (absent from deps) is also a change:
    // its later commit would be wiped by the staged composite.
    const sheetIds = new Set(stage.targets.map(target => target.sheetId))
    const stagedHandles = new Set([...stage.targets.map(target => target.handle), ...stage.deps.map(dep => dep.handle)])
    for (const handle of this.pivotHandles.values()) {
      if (sheetIds.has(handle.sheetId) && !stagedHandles.has(handle)) {
        this.cancelControlApply(revision)
        return { kind: 'stale' }
      }
    }
    for (const sheetId of sheetIds) if (!this.store(sheetId).setValueOverlay) {
      this.cancelControlApply(revision)
      return { kind: 'refused', feature: 'pivot-overlay-unavailable', message: 'A linked-control source cannot publish pivot values.' }
    }
    // All candidates were produced by these exact sessions and no await occurs here; commit() cannot become stale between checks.
    for (const { handle, staged } of stage.targets) {
      if (!handle.session.commit(staged.result)) throw new Error('Preflighted linked pivot commit became stale inside a synchronous worker turn')
    }
    const sheets = new Map<string, WorkerPivotHandle[]>()
    for (const entry of stage.targets) {
      const previous = entry.handle.committed
      entry.handle.committed = entry.staged; entry.handle.staged = undefined
      entry.handle.def = entry.staged.result.def; entry.handle.cache = entry.staged.result.cache
      entry.handle.committedWireRevision = entry.revision
      if (previous && previous !== entry.staged && previous.entry !== entry.staged.entry) previous.entry.release()
      const list = sheets.get(entry.sheetId) ?? []; list.push(entry.handle); sheets.set(entry.sheetId, list)
    }
    const valueGens = [...sheets.keys()].sort().map(sheetId => {
      const store = this.store(sheetId)
      if (!store.setValueOverlay) throw new Error('Prevalidated linked-control target lost value-overlay capability')
      store.setValueOverlay(stage.composites.get(sheetId)); this.publishValues(sheetId)
      this.linkedCompositeCharges.get(sheetId)?.release()
      this.linkedCompositeCharges.set(sheetId, stage.compositeCharges.get(sheetId)!)
      return { sheetId, valueGen: store.stamp.valueGen }
    })
    this.linkedControlStage = undefined
    stage.compositeCharges.clear()
    stage.replyCharge.release()
    this.startFormulaOutsidePivotsScan()
    return { kind: 'controlCommit', revision, selection: stage.selection, valueGens }
  }
  cancelControlApply(revision?: number): boolean {
    const stage = this.linkedControlStage
    if (!stage || revision !== undefined && stage.revision !== revision) return false
    this.linkedControlStage = undefined
      for (const target of stage.targets) this.cancelPivotApply(target.sheetId, target.pivot, target.staged.requestRevision)
    stage.replyCharge.release()
    for (const charge of stage.compositeCharges.values()) charge.release()
    return true
  }
  async pivotCommit(sheetId: string, pivot: number, revision: number, signal: AbortSignal): Promise<WorkerPivotOutcome> {
    const handle = this.pivotHandles.get(pivotHandleKey(sheetId, pivot)), staged = handle?.staged
    if (!handle || !staged || staged.wireRevision !== revision) return { kind: 'stale' }
    if (this.linkedControlStage?.targets.some(target => target.key === pivotHandleKey(sheetId, pivot))) return { kind: 'stale' }
    const store = this.store(sheetId)
    if (!store.setValueOverlay) { staged.result.hold?.release(); staged.entry.release(); handle.staged = undefined; return { kind: 'refused', feature: 'pivot-overlay-unavailable', message: 'This source cannot publish pivot values.' } }
    if (signal.aborted || !handle.session.commit(staged.result)) { staged.result.hold?.release(); staged.entry.release(); handle.staged = undefined; return signal.aborted ? { kind: 'cancelled' } : { kind: 'stale' } }
    const previous = handle.committed
    handle.committed = staged; handle.staged = undefined; handle.def = staged.result.def; handle.cache = staged.result.cache
    handle.committedWireRevision = revision
    store.setValueOverlay(this.combinedPivotOverlay(sheetId))
    this.linkedCompositeCharges.get(sheetId)?.release(); this.linkedCompositeCharges.delete(sheetId)
    this.publishValues(sheetId)
    if (previous && previous !== staged && previous.entry !== staged.entry) previous.entry.release()
    this.startFormulaOutsidePivotsScan()
    return { kind: 'commit', revision, valueGen: store.stamp.valueGen }
  }
  /** Ruling S3-AG: one workbook formula scan per document. The flag is workbook-level and computed from the saved
   * pivot regions, so it does not depend on the commit that asked for it: a later commit reuses the in-flight scan (or
   * the cached flag) and never restarts it; only close (`release`) aborts it. A scan that could not decide (undefined)
   * leaves the flag unknown, and the next commit starts a fresh one. */
  private startFormulaOutsidePivotsScan(): void {
    if (this.closed || this.formulaOutsidePivots !== undefined || this.formulaOutsidePivotsScan || !this.source.scanFormulaCellsOutsidePivots) return
    const controller = new AbortController(), epoch = ++this.formulaOutsidePivotsEpoch
    this.formulaOutsidePivotsAbort = controller
    const scan = Promise.resolve().then(() => this.source.scanFormulaCellsOutsidePivots!(controller.signal)).then(result => {
      if (!this.closed && !controller.signal.aborted && epoch === this.formulaOutsidePivotsEpoch && result !== undefined) this.formulaOutsidePivots = result
      return result
    }, () => {
      if (!this.closed && !controller.signal.aborted && epoch === this.formulaOutsidePivotsEpoch) this.formulaOutsidePivots = true
      return this.formulaOutsidePivots
    }).finally(() => {
      if (this.formulaOutsidePivotsAbort === controller) { this.formulaOutsidePivotsAbort = undefined; this.formulaOutsidePivotsScan = undefined }
    })
    this.formulaOutsidePivotsScan = scan
  }
  async pivotFormulaStatus(signal: AbortSignal): Promise<boolean | undefined> {
    if (this.closed || signal.aborted) return undefined
    if (this.formulaOutsidePivots !== undefined) return this.formulaOutsidePivots
    const scan = this.formulaOutsidePivotsScan
    if (!scan) return undefined
    return new Promise(resolve => {
      const finish = (value: boolean | undefined) => { signal.removeEventListener('abort', onAbort); resolve(value) }
      const onAbort = () => finish(undefined)
      signal.addEventListener('abort', onAbort, { once: true })
      if (signal.aborted) { onAbort(); return }
      void scan.then(finish, () => finish(this.formulaOutsidePivots))
    })
  }
  /** The display parts with each committed pivot's live definition (Task 28): its buttons, regions and styles
   * follow the committed layout, matched by part path. */
  private livePivotDisplay<T extends { pivotTables: readonly PivotTableDefinition[] }>(sheetId: string, payload: T): T {
    const live = new Map<string, PivotTableDefinition>()
    for (const handle of this.pivotHandles.values()) if (handle.sheetId === sheetId && handle.committed) live.set(handle.def.partPath, handle.def)
    return live.size ? { ...payload, pivotTables: payload.pivotTables.map(def => live.get(def.partPath) ?? def) } : payload
  }
  /** Releases the pivot only while `handle` is still its session: an open's cleanup never ends a later reopen (R2-3). */
  pivotReleaseHandle(sheetId: string, pivot: number, handle: object): void {
    if (this.pivotHandles.get(pivotHandleKey(sheetId, pivot)) === handle) this.pivotRelease(sheetId, pivot)
  }
  pivotRelease(sheetId: string, pivot: number): WorkerPivotOutcome {
    const key = pivotHandleKey(sheetId, pivot), handle = this.pivotHandles.get(key)
    if (!handle) return { kind: 'release', released: false }
    if (this.linkedControlStage?.targets.some(target => target.key === key)) this.cancelControlApply()
    this.pivotHandles.delete(key)
    this.dropPivotBlockers(sheetId)
    if (handle.staged) { handle.staged.result.hold?.release(); handle.staged.entry.release() }
    let valueGen: number | undefined
    if (handle.committed) {
      const store = this.store(sheetId)
      store.setValueOverlay?.(this.combinedPivotOverlay(sheetId))
      this.linkedCompositeCharges.get(sheetId)?.release(); this.linkedCompositeCharges.delete(sheetId)
      if (!this.closed && store.stamp.valueGen > this.state(sheetId).valueGen) this.publishValues(sheetId)
      valueGen = store.stamp.valueGen
      handle.committed.entry.release()
    }
    handle.session.release()
    handle.share.refs--
    if (handle.share.refs <= 0) {
      handle.share.entry?.release()
      if (this.pivotStores.get(handle.share.key) === handle.share) this.pivotStores.delete(handle.share.key)
    }
    if (handle.runtimeHeld) this.releasePivotRuntime(handle.assets.runtimeKey)
    handle.releaseAssets?.()
    return { kind: 'release', released: true, ...(valueGen === undefined ? {} : { valueGen }) }
  }
  cancelPivotApply(sheetId: string, pivot: number, revision: number): void {
    const handle = this.pivotHandles.get(pivotHandleKey(sheetId, pivot))
    if (handle?.staged?.requestRevision !== revision) return
    handle.staged.result.hold?.release(); handle.staged.entry.release()
    handle.staged = undefined
  }
  /** Releases every pivot session (close), or those of the other sheets. With `keepChanged` (a sheet switch, Ruling
   * S3-AK) a pivot showing a committed change keeps its session and overlay, charged, until it is reset or the document
   * closes, as on the resident path; only its staged candidate goes. */
  releasePivotsExcept(sheetId?: string, keepChanged = false): void {
    this.cancelControlApply()
    for (const handle of [...this.pivotHandles.values()]) {
      if (sheetId !== undefined && handle.sheetId === sheetId) continue
      if (keepChanged && handle.committed && handle.committed.result.def !== handle.savedDef) {
        if (handle.staged) { handle.staged.result.hold?.release(); handle.staged.entry.release() }
        handle.staged = undefined
      } else this.pivotRelease(handle.sheetId, handle.pivot)
    }
  }
  /** The sheet's committed overlays combined (called on every commit and release, so the sheet's blocker index, which
   * reads the commits, is rebuilt with it). */
  private combinedPivotOverlay(sheetId: string): import('../xlsx/view/contracts').ValueOverlay | undefined {
    this.dropPivotBlockers(sheetId)
    return combinePivotOverlays([...this.pivotHandles.values()].filter(handle => handle.sheetId === sheetId && handle.committed?.overlay.rects.length).map(handle => handle.committed!.overlay))
  }
  private readonly pivotBlockerIndexes = new Map<string, { index: OwnedRects<{ pivot: number; measured: boolean }>; entry: PoolEntry }>()
  private pivotBlockerSerial = 0
  /** Per sheet: every pivot's saved area and each committed pivot's protected rectangles, by pivot (Task 33 perf).
   * Retained in the pool as rebuildable (perf round 2): evicted, it is rebuilt by the next check; refused, the apply
   * that asked is refused for memory. */
  private pivotBlockers(sheetId: string, tables: readonly PivotTableDefinition[], savedRects: (table: PivotTableDefinition) => SourceRect[]): OwnedRects<{ pivot: number; measured: boolean }> {
    const cached = this.pivotBlockerIndexes.get(sheetId)
    if (cached?.entry.live) return cached.index
    // By pivot: its current area (measured, S3-AO) and, once it committed a change, the rest of what it protects
    // (its saved and earlier areas: unmeasured, S3-AC).
    const entries: { rect: SourceRect; owner: { pivot: number; measured: boolean } }[] = []
    const committed = new Map<number, WorkerPivotHandle>()
    for (const handle of this.pivotHandles.values()) if (handle.sheetId === sheetId && handle.committed) committed.set(handle.pivot, handle)
    tables.forEach((table, pivot) => {
      const handle = committed.get(pivot)
      for (const rect of savedRects(table)) entries.push({ rect, owner: { pivot, measured: !handle } })
      if (handle) {
        for (const rect of pivotOutputRects(handle.committed!.result.layout)) entries.push({ rect, owner: { pivot, measured: true } })
        for (const rect of handle.committed!.overlay.protectedRects) entries.push({ rect, owner: { pivot, measured: false } })
      }
    })
    // Admitted before it is built (its upper bound, transiently), then kept at its measured size.
    this.dropPivotBlockers(sheetId)
    const upper = OwnedRects.upperBytesFor(entries.length)
    const charge = this.memory.charge()
    let index: OwnedRects<{ pivot: number; measured: boolean }>
    try {
      if (!charge.set(upper)) throw new PivotIndexQuota(upper, this.memory.limitBytes)
      index = new OwnedRects(entries)
    } finally { charge.release() }
    const key = `pivot-blockers:${this.docId}:${sheetId}:${++this.pivotBlockerSerial}`
    const entry = this.memory.retain(key, { tier: 'rebuildable', owner: sheetId, bytes: index.estimatedBytes, evictable: true,
      onRelease: () => { if (this.pivotBlockerIndexes.get(sheetId)?.entry.key === key) this.pivotBlockerIndexes.delete(sheetId) } })
    if (!entry) throw new PivotIndexQuota(index.estimatedBytes, this.memory.limitBytes)
    this.pivotBlockerIndexes.set(sheetId, { index, entry })
    return index
  }
  private dropPivotBlockers(sheetId: string): void {
    const cached = this.pivotBlockerIndexes.get(sheetId)
    if (!cached) return
    this.pivotBlockerIndexes.delete(sheetId)
    cached.entry.release()
  }
  /** Font readiness (§10.1): advances fontGen only; no view revision, order or
   * mask changes, but every owner captured before it is superseded. */
  publishFonts(): void {
    if (this.closed) throw new RangeError('Session closed')
    this.fontGen++
    this.stopSearch()
  }
  /** Document-wide ledger (one pool across sheets and operations). */
  memoryStats(): SessionMemoryStats {
    const pool = this.memory.stats()
    return {
      transientBytes: pool.transientBytes, peakTransientBytes: this.peakTransient, preparedBytes: this.preparedBytes,
      viewBytes: pool.byTier.view, structureBytes: this.structureBytes, sourceBytes: pool.byTier.source,
      retainedBytes: pool.retainedBytes, totalBytes: pool.totalBytes, peakBytes: pool.peakBytes, limitBytes: pool.limitBytes,
      evictions: pool.evictions,
    }
  }
  /** A per-operation share of the pool's transient ledger, released in the
   * operation's finally on every outcome (commit, refusal, cancel, stale).
   * Growing a charge evicts retained caches first; false when it cannot fit.
   * A late provider cannot revive a share after cancellation unwinds it. */
  /** queryPayloadBytes through the worker's one payload walker (spec §10.2):
   * checkpointed by `check`, with real yields, its workspace admitted to this
   * document's pool; synchronous when no pause is due. A refused workspace is a
   * typed retryable resource-limit (FindError). */
  /** The session's injected yield for walks (tests), else the host's. */
  private get queryYield(): (() => Promise<void>) | undefined { const injected = this.options.yield; return injected ? () => injected('query') : undefined }
  private async queryBytes(value: unknown, limit: number, check: () => void): Promise<number> {
    const accounted = accountQueryBytes(value, limit, check, this.memory, this.queryYield)
    const bytes = accounted instanceof Promise ? await accounted : accounted
    if (bytes === undefined) throw queryWorkspaceRefusal()
    return bytes
  }
  private charge(): Charge {
    const share = this.memory.charge()
    let released = false
    return {
      set: bytes => {
        if (released || !share.set(bytes)) return false
        this.peakTransient = Math.max(this.peakTransient, this.memory.transientBytes)
        return true
      },
      adopt: (targets, bytes, held) => share.adopt(targets, bytes, held),
      release: () => { released = true; share.release() },
    }
  }
  /** Shared CF construction account for this document's preparations. Loaded
   * lazily so the CF service graph stays out of the paged worker chunk. */
  private async cfAccount(): Promise<CfMemory> {
    if (!this.cfMemory) {
      const { createCfMemory } = await import('../xlsx/cf/limits')
      // Ordinary worker sessions own this.memory and supply no main-control
      // allocation: adapt CF reservations to the real session pool, so a
      // full worker pool refuses CF construction instead of isolating it on
      // an independent ledger. Only CfMemory's reserve/trySet/release (plus
      // headroom/closed probes) run against this context.
      const context = this.options.allocation ?? poolCfContext(this.memory)
      this.cfMemory ??= createCfMemory({ context })
    }
    return this.cfMemory
  }
  private async afterYield(work: Promise<void>, signal: AbortSignal): Promise<void> {
    try {
      await awaitQueryDeadline(work, signal)
      if (this.options.waitForForeground) await awaitQueryDeadline(this.options.waitForForeground(signal), signal)
    } catch (cause) { if (!signal.aborted) throw cause }
    // Each kernel's post-yield guard translates abort into its typed outcome.
  }
  private slice(signal: AbortSignal): CooperativeSlice<string> {
    const options: CooperativeOptions<string> = { awaitYield: work => this.afterYield(work, signal) }
    if (this.options.now) options.now = this.options.now
    if (this.options.yield) options.yield = this.options.yield
    return new CooperativeSlice<string>(options)
  }
  /** Shared post-yield recheck: cancellation first, then ownership. */
  private halted(owner: CacheIdentity, signal: AbortSignal): { kind: 'cancelled' } | { kind: 'stale' } | null {
    if (signal.aborted) return { kind: 'cancelled' }
    if (!this.isCurrent(owner)) return { kind: 'stale' }
    return null
  }
  /** Cooperative run of the single S2.1 projection (projectVisibilitySteps):
   * yields on the shared budget per reported chunk of projected rows and
   * rechecks cancellation and ownership after every yield. */
  private async projectDraft(
    owner: CacheIdentity, filter: FilterSpec | null, order: RowOrder,
    matches: (row: SourceRow, filter: FilterSpec) => boolean,
    slice: CooperativeSlice<string>, signal: AbortSignal, charge: Charge, heldBytes: number,
  ): Promise<{ kind: 'projected'; visibility: CompactRowVisibility } | { kind: 'cancelled' } | { kind: 'stale' } | { kind: 'quota'; requiredBytes: number; limitBytes: number }> {
    const baseHidden = this.source.geometry(owner.sheetId).baseHidden
    // The draft mask words (one bit per display slot) live while projecting.
    const maskWords = Math.ceil(MAX_ROWS / 32) * 4
    if (!charge.set(heldBytes + maskWords + (this.options.allocation ? maskWords + 4 * (Math.ceil(MAX_ROWS / 1024) + 1) + 1024 : 0))) return this.refusal(heldBytes + maskWords)
    const steps = projectVisibilitySteps(baseHidden, filter, order, matches, MAX_ROWS)
    let next = steps.next()
    for (; !next.done; next = steps.next()) {
      if (slice.due(next.value)) {
        await slice.pause('project')
        const halt = this.halted(owner, signal)
        if (halt) return halt
      }
    }
    const visibility = next.value.visibility
    if (!charge.set(heldBytes + maskBytes(visibility) + (this.options.allocation ? 1024 : 0))) return this.refusal(heldBytes + maskBytes(visibility))
    return { kind: 'projected', visibility }
  }
  /** Captures the aggregate owner an async whole-workbook index is built under. */
  beginWorkbookIndex(): WorkbookOwner { return this.workbookOwner() }
  /** Publishes only when no sheet view, value or font changed since capture. */
  publishWorkbookIndex(captured: WorkbookOwner): boolean {
    if (this.closed || !sameWorkbookOwner(captured, this.workbookOwner())) return false
    this.published = captured
    return true
  }
  private preparedKey(stamp: SourceStamp, col: number): string {
    return JSON.stringify([stamp.docId, stamp.sheetId, stamp.valueGen, col])
  }
  isPrepared(sheetId: string, col: number): boolean {
    return this.prepared.has(this.preparedKey(this.store(sheetId).stamp, col))
  }
  /** Resident prepared columns of a sheet's current value generation, ascending. */
  preparedColumns(sheetId: string): number[] {
    const stamp = this.store(sheetId).stamp
    return [...this.prepared.values()].filter(column => sameStamp(column.stamp, stamp)).map(column => column.col).sort((a, b) => a - b)
  }
  /** Measured retention of one prepared column (lane byteLengths + charges). */
  preparedFootprint(sheetId: string, col: number): PreparedFootprint | undefined {
    const column = this.prepared.get(this.preparedKey(this.store(sheetId).stamp, col))
    if (!column) return undefined
    const laneBytes = column.laneBytes
    return {
      entries: column.count, laneBytes, pageOverheadBytes: column.pageOverheadBytes, stringBytes: column.stringBytes, uniqueStrings: column.strings.length,
      extraObjects: column.extras.size, extraBytes: column.extraBytes, bytes: column.bytes,
    }
  }
  /** Cached structural handles (diagnostic). */
  structureCacheSize(): number { return this.structures.size }
  /** Retained prepared working set (document-wide, all sheets). */
  preparedStats(): { columns: number; bytes: number } {
    return { columns: this.prepared.size, bytes: this.preparedBytes }
  }
  /** Resident prepared columns, value-owned: they survive view commits and are
   * read from the store at most once per value generation while they stay in
   * the admitted working set. Transactions are serialized, so two overlapping
   * batches never double-charge a column or evict each other mid-flight. A batch
   * is atomic: staged lanes are charged against the profile budget BEFORE they
   * are retained (including spare capacity and the per-column overhead), and
   * nothing is kept when admission fails. Room is made by dropping least-recently
   * used prepared columns outside the batch, and unleased S13.5 display-text
   * lanes, which share this budget and counter; admitted columns are `rebuildable`
   * entries of the document pool, which may evict them under aggregate pressure
   * (S4.3) and charges their staging to the same budget. */
  prepareColumns(owner: CacheIdentity, cols: readonly number[], signal: AbortSignal, hooks: OperationHooks = {}): Promise<PrepareOutcome> {
    const run = this.prepareQueue.then(() => this.prepareTransaction(owner, cols, signal, hooks))
    this.prepareQueue = run.catch(() => undefined)
    return run
  }
  /** Staged lanes are charged to the transient ledger while they are built and
   * released on every outcome; admitted columns move to the prepared ledger.
   * Each populated entry or blank run is one unit of the shared yield budget.
   * Progress counts rows covered by completed pages (a resident column counts
   * whole), over `batch × MAX_ROWS`. */
  private async prepareTransaction(owner: CacheIdentity, cols: readonly number[], signal: AbortSignal, hooks: OperationHooks): Promise<PrepareOutcome> {
    if (!Array.isArray(cols) || !cols.every(col => isValidCoordinate(0, col))) {
      return { kind: 'error', error: failure('invalid-coordinate', 'Columns must be valid zero-based column indexes') }
    }
    if (signal.aborted) return { kind: 'cancelled' }
    if (!this.isCurrent(owner)) return { kind: 'stale' }
    const batch = [...new Set(cols)]
    if (batch.length > MAX_PREPARE_BATCH) {
      return { kind: 'resource-limit', message: `At most ${MAX_PREPARE_BATCH} columns are prepared per batch` }
    }
    const budget = this.budget
    if (batch.length > budget.maxColumns) {
      return {
        kind: 'quota', limitBytes: budget.maxBytes, requiredBytes: batch.length * PREPARED_COLUMN_OVERHEAD,
        diagnostics: [{ code: 'prepared-column-limit', message: `Profile working set holds at most ${budget.maxColumns} prepared columns` }],
      }
    }
    // Admitted: acknowledge with zero completed batches over the batch total.
    hooks.progress?.(0, batch.length * MAX_ROWS)
    const slice = this.slice(signal)
    const charge = this.charge()
    try {
      return await this.stageColumns(owner, batch, signal, hooks, slice, charge, budget)
    } finally {
      // Every outcome (commit, quota, cancel, stale, error) ends the staging.
      this.preparedStaging = 0
      this.preparedStagingColumns = 0
      this.stagingKeep = new Set()
      charge.release()
      slice.dispose()
    }
  }
  private async stageColumns(
    owner: CacheIdentity, batch: readonly number[], signal: AbortSignal, hooks: OperationHooks,
    slice: CooperativeSlice<string>, charge: Charge, budget: PreparedBudget,
  ): Promise<PrepareOutcome> {
    const store = this.store(owner.sheetId)
    const stamp = store.stamp
    const keys = batch.map(col => this.preparedKey(stamp, col))
    const keep = new Set(keys)
    this.stagingKeep = keep
    const staged: { key: string; column: PreparedColumn }[] = []
    let stagedBytes = 0, covered = 0
    const total = batch.length * MAX_ROWS
    const quota = (required: number): PrepareOutcome => ({ kind: 'quota', limitBytes: budget.maxBytes, requiredBytes: required })
    // Staging `bytes` in `columns` dense lanes must fit beside what this batch
    // cannot evict, re-read at every step: this batch's resident columns,
    // pinned columns, and leased, retired-but-leased or building display lanes
    // (a lane admitted while this batch runs bounds the rest of it). Idle
    // columns and unleased lanes are evicted (LRU) before the staging grows, so
    // retained plus staged bytes and slots never pass the budget: a later cache
    // hit pins an entry that already fits beside the staging.
    const stage = (bytes: number, columns: number): PrepareOutcome | null => {
      const floor = this.unevictablePrepared(keep)
      if (floor.bytes + bytes > budget.maxBytes) return quota(floor.bytes + bytes)
      if (floor.columns + columns > budget.maxColumns) {
        return { kind: 'quota', limitBytes: budget.maxBytes, requiredBytes: floor.bytes + bytes, diagnostics: [{ code: 'prepared-column-limit', message: 'Prepared readers and display lanes pin the working set' }] }
      }
      this.preparedStaging = bytes
      this.preparedStagingColumns = columns
      // The floor fits, so evicting every idle entry would do: this cannot fail.
      if (!this.makePreparedRoom(0, keep)) return quota(this.preparedBytes + bytes)
      return null
    }
    for (let i = 0; i < batch.length; i++) {
      const col = batch[i], key = keys[i]
      if (this.prepared.has(key)) { covered += MAX_ROWS; continue }
      const builder = new ColumnBuilder(col)
      // Reserve the column overhead (and its dense-lane slot) before reading anything.
      const building = staged.length + 1
      const reserved = stage(stagedBytes + builder.heldBytes, building)
      if (reserved) return reserved
      if (!charge.set(stagedBytes + builder.heldBytes)) return this.prepareRefusal(stagedBytes + builder.heldBytes)
      let cursor: string | undefined
      // Next row the full-axis query must cover (§4.1 column page ordering).
      let expected = 0
      const seen = new Set<string>()
      do {
        const page = await store.queryColumn({
          col, rows: { kind: 'intervals', intervals: [{ r0: 0, r1: MAX_ROWS - 1 }] }, limit: PREPARE_PAGE_LIMIT, cursor,
        }, { signal, stamp })
        if (signal.aborted) return { kind: 'cancelled' }
        if (this.closed) return { kind: 'stale' }
        if (page.error) return page.error.code === 'cancelled' ? { kind: 'cancelled' } : { kind: 'error', error: page.error }
        if (!sameStamp(page.stamp, stamp)) return { kind: 'stale' }
        for (const item of page.items) {
          // The lanes are binary-searched later, so the order is enforced, not
          // assumed: entries must cover rows ascending and contiguously.
          const first = 'row' in item ? item.row : item.r0, last = 'row' in item ? item.row : item.r1
          if (first !== expected || !(last >= first) || last >= MAX_ROWS) return { kind: 'error', error: UNORDERED_PAGE }
          expected = last + 1
          if (item.kind === 'unknown') return { kind: 'incomplete', missing: [{ r0: item.r0, r1: item.r1, c0: col, c1: col }] }
          if (item.kind === 'error') return { kind: 'error', error: failure(item.code, 'Column source failed', item.retryable) }
          // Lanes are never requested here; treating one as a blank run would hide its values.
          if (item.kind === 'lanes') return { kind: 'error', error: failure('page-error', 'Unrequested column lanes') }
          if (item.kind === 'cell' || item.kind === 'unavailable') {
            const cell = item.cell
            if (cell.row !== item.row || cell.col !== col || cell.id !== cellId(item.row, col)
              || cell.value !== null && !['number', 'string', 'boolean'].includes(typeof cell.value)) {
              return { kind: 'error', error: failure('page-error', 'Malformed prepared cell identity/value') }
            }
            const staging = stagedBytes + builder.heldBytes + builder.costOf(item)
            const grown = stage(staging, building)
            if (grown) return grown
            if (!charge.set(staging)) return this.prepareRefusal(staging)
            builder.append(item)
            stage(stagedBytes + builder.heldBytes, building)
            if (!charge.set(stagedBytes + builder.heldBytes)) return this.prepareRefusal(stagedBytes + builder.heldBytes)
            if (builder.full) {
              const peak = stagedBytes + builder.heldBytes + builder.encodingPeakBytes
              const encoding = stage(peak, building)
              if (encoding) return encoding
              if (!charge.set(peak)) return this.prepareRefusal(peak)
              if (!(await builder.compact(slice, () => this.halted(owner, signal) !== null))) return this.halted(owner, signal) ?? { kind: 'stale' }
              stage(stagedBytes + builder.heldBytes, building)
              if (!charge.set(stagedBytes + builder.heldBytes)) return this.prepareRefusal(stagedBytes + builder.heldBytes)
            }
          }
          if (slice.due()) {
            await slice.pause('prepare')
            const halt = this.halted(owner, signal)
            if (halt) return halt
          }
        }
        if (page.completeness !== 'complete') return { kind: 'incomplete', missing: [{ r0: 0, r1: MAX_ROWS - 1, c0: col, c1: col }] }
        // Validated contiguous from row 0: `expected` is the covered prefix.
        if (expected > 0) hooks.progress?.(covered + expected, total)
        cursor = page.nextCursor
        if (cursor !== undefined) {
          if (seen.has(cursor)) return { kind: 'error', error: failure('invalid-cursor', 'Column cursor made no progress') }
          seen.add(cursor)
        }
      } while (cursor !== undefined)
      if (expected !== MAX_ROWS) return { kind: 'error', error: UNORDERED_PAGE }
      covered += MAX_ROWS
      // Final partial page is encoded under the same old-plus-new reservation.
      const peak = stagedBytes + builder.heldBytes + builder.encodingPeakBytes
      const encoding = stage(peak, building)
      if (encoding) return encoding
      if (!charge.set(peak)) return this.prepareRefusal(peak)
      if (!(await builder.compact(slice, () => this.halted(owner, signal) !== null))) return this.halted(owner, signal) ?? { kind: 'stale' }
      const column = builder.finish(stamp)
      staged.push({ key, column })
      stagedBytes += column.bytes
      stage(stagedBytes, staged.length)
      if (!charge.set(stagedBytes)) return this.prepareRefusal(stagedBytes)
    }
    if (signal.aborted) return { kind: 'cancelled' }
    if (!this.isCurrent(owner)) return { kind: 'stale' }
    // Commit (no await from here): the staged columns are admitted below as
    // `stagedBytes` and `staged.length`, not as staging as well.
    this.preparedStaging = 0
    this.preparedStagingColumns = 0
    let minimumColumns = this.prepared.size + staged.length + this.laneSlots(), minimumBytes = this.preparedBytes + stagedBytes
    for (const [key, column] of this.prepared) {
      if (keep.has(key) || this.preparedPins.has(key)) continue
      minimumColumns--
      minimumBytes -= column.bytes
    }
    for (const lane of this.displayLanes.values()) if (lane.pins === 0) { minimumColumns--; minimumBytes -= lane.bytes }
    // Refuse impossible admission before discarding useful idle columns.
    if (minimumColumns > budget.maxColumns || minimumBytes > budget.maxBytes) {
      return { kind: 'quota', limitBytes: budget.maxBytes, requiredBytes: minimumBytes, diagnostics: [{ code: 'prepared-column-limit', message: 'Prepared readers pin the working set' }] }
    }
    // Evict columns outside this batch or display lanes, least recently used
    // first across both, until the bytes and the dense-lane count fit.
    if (!this.makePreparedRoom(stagedBytes, keep, staged.length)) {
      return { kind: 'quota', limitBytes: budget.maxBytes, requiredBytes: this.preparedBytes + stagedBytes, diagnostics: [{ code: 'prepared-column-limit', message: 'Prepared readers pin the working set' }] }
    }
    for (const key of keys) {
      const existing = this.prepared.get(key)
      if (existing) { this.prepared.delete(key); this.prepared.set(key, existing); this.preparedEntries.get(key)?.touch(); this.preparedUse.set(key, ++this.useClock) }
    }
    // The staged bytes move from the transient ledger to retained entries.
    charge.set(0)
    for (const { key, column } of staged) {
      const entry = this.memory.retain(JSON.stringify(['prepared', key]), {
        tier: 'rebuildable', bytes: column.bytes, owner: owner.sheetId, onRelease: () => this.dropPrepared(key),
      })
      if (!entry) return this.prepareRefusal(column.bytes)
      this.prepared.set(key, column)
      this.preparedEntries.set(key, entry)
      this.preparedUse.set(key, ++this.useClock)
      this.preparedBytes += column.bytes
    }
    return { kind: 'complete' }
  }
  /** The single uncharge point of a prepared column (owner drop or pool
   * eviction/close): removes it from the working set exactly once. */
  private dropPrepared(key: string): void {
    const column = this.prepared.get(key)
    if (!column) return
    this.prepared.delete(key)
    this.preparedUse.delete(key)
    this.preparedBytes -= column.bytes
    const entry = this.preparedEntries.get(key)
    this.preparedEntries.delete(key)
    entry?.release()
  }
  /** Whether a prepared column may be evicted for room: not pinned by a reader,
   * not in `keep`, and not a resident column of the running prepare batch. */
  private evictableColumn(key: string, keep: ReadonlySet<string>): boolean {
    return !keep.has(key) && !this.stagingKeep.has(key) && !this.preparedPins.has(key)
  }
  /** The prepared working set nothing can evict for room right now (bytes and
   * dense lanes): pinned and kept columns, leased (also retired) lanes and lane
   * builds. Raw staging is excluded; its owner adds it. */
  private unevictablePrepared(keep: ReadonlySet<string>): { bytes: number; columns: number } {
    let bytes = this.preparedBytes, columns = this.prepared.size + this.laneSlots()
    for (const [key, column] of this.prepared) if (this.evictableColumn(key, keep)) { bytes -= column.bytes; columns-- }
    for (const lane of this.displayLanes.values()) if (lane.pins === 0) { bytes -= lane.bytes; columns-- }
    return { bytes, columns }
  }
  /** Dense lanes held against maxColumns besides prepared columns: retained
   * (including retired-but-leased) display lanes and lane builds in progress. */
  private laneSlots(): number {
    return this.displayLanes.size + this.displayLaneBuildSlots
  }
  /** Makes `bytes` and `columns` more dense lanes fit the prepared budget
   * (maxBytes and maxColumns) beside the running batch's raw staging, by
   * evicting unpinned columns (outside `keep` and the batch) and unleased
   * display lanes, least recently used first across both kinds. Evicts nothing
   * and returns false when even all of them would not do. */
  private makePreparedRoom(bytes: number, keep: ReadonlySet<string>, columns = 0): boolean {
    const limit = this.budget.maxBytes, maxColumns = this.budget.maxColumns
    const extraBytes = this.preparedStaging + bytes, extraColumns = this.preparedStagingColumns + columns
    const fits = () => this.preparedBytes + extraBytes <= limit && this.prepared.size + this.laneSlots() + extraColumns <= maxColumns
    if (fits()) return true
    const floor = this.unevictablePrepared(keep)
    if (floor.bytes + extraBytes > limit || floor.columns + extraColumns > maxColumns) return false
    while (!fits()) {
      let oldest: { used: number; drop: () => void } | null = null
      for (const [key] of this.prepared) {
        if (!this.evictableColumn(key, keep)) continue
        const used = this.preparedUse.get(key) ?? 0
        if (!oldest || used < oldest.used) oldest = { used, drop: () => this.dropPrepared(key) }
      }
      for (const lane of this.displayLanes.values()) {
        if (lane.pins === 0 && (!oldest || lane.used < oldest.used)) oldest = { used: lane.used, drop: lane.evict }
      }
      if (!oldest) return false
      oldest.drop()
    }
    return true
  }
  /** S13.5: the display-lane port of one filter operation (see FilterEvaluator).
   * Bytes under construction are in preparedBytes and this operation's
   * transient pool share; `retain` moves a completed lane's bytes onto its pool
   * entry, after which that entry (released by its owner, evicted here or by
   * the pool) is their single uncharge point. Session close refuses new
   * reservations at once but never uncharges bytes a build or reader still
   * holds: a build's share ends with the build (a closed pool cannot shrink a
   * share, so it is released whole when the operation's builds have ended), and
   * a leased lane is held by its record until its last lease ends. */
  private displayLaneAdmission(sheetId: string): DisplayLaneAdmissionPort {
    let share: PoolCharge | null = null, building = 0
    let formatShare: PoolCharge | null = null, formatBytes = 0
    const setShare = (bytes: number) => (share ??= this.memory.charge()).set(bytes)
    const shrinkShare = () => {
      if (building === 0) { share?.release(); share = null } else share?.set(building)
    }
    return {
      workspace: {
        reserve: bytes => {
          if (!(formatShare ??= this.memory.charge()).set(formatBytes + bytes)) throw new ValueIndexError('quota', 'Formatting exceeds the worker memory budget')
          formatBytes += bytes
        },
        release: bytes => {
          formatBytes -= bytes
          if (formatBytes) formatShare?.set(formatBytes)
          else { formatShare?.release(); formatShare = null }
        },
      },
      budget: {
        reserve: bytes => {
          if (this.closed) throw new ValueIndexError('cancelled', 'Session closed')
          if (!this.makePreparedRoom(bytes, new Set())) {
            throw new ValueIndexError('quota', `Formatted display text does not fit the ${this.budget.maxBytes}-byte prepared-column budget beside the pinned working set; narrow the filter range or use a values filter.`,
              { resource: 'memory', requiredBytes: this.preparedBytes + this.preparedStaging + bytes, limitBytes: this.budget.maxBytes })
          }
          if (!setShare(building + bytes)) {
            throw new ValueIndexError('quota', 'The worker memory budget cannot hold the formatted display text.',
              { resource: 'memory', requiredBytes: this.memory.totalBytes + bytes, limitBytes: this.memory.limitBytes })
          }
          building += bytes
          this.displayLaneBuilding += bytes
          this.displayLaneBytes += bytes
          this.preparedBytes += bytes
        },
        // Also after close: the build has ended, so its bytes are free now.
        release: bytes => {
          building -= bytes
          this.displayLaneBuilding -= bytes
          this.displayLaneBytes -= bytes
          this.preparedBytes -= bytes
          shrinkShare()
        },
        acquireSlot: () => {
          if (this.closed) throw new ValueIndexError('cancelled', 'Session closed')
          if (!this.makePreparedRoom(0, new Set(), 1)) {
            throw new ValueIndexError('quota', `Formatted display text needs a prepared-column slot, but ${this.budget.maxColumns} are pinned; retry when the running operation ends.`,
              { resource: 'memory', limitBytes: this.budget.maxBytes })
          }
          this.displayLaneBuildSlots++
        },
        releaseSlot: () => { this.displayLaneBuildSlots-- },
      },
      retain: (key, bytes, onRelease) => {
        if (this.closed) return null
        const id = JSON.stringify(['display-lane', key])
        // The transient share shrinks first so the retained entry can take its
        // room; the build's slot moves to the retained record below.
        building -= bytes
        this.displayLaneBuilding -= bytes
        shrinkShare()
        let live = true
        let held: PoolCharge | null = null
        // The lane's single uncharge point (owner release, eviction, pool close,
        // or the last lease after a session close).
        const forget = () => {
          if (!live) return
          live = false
          this.displayLanes.delete(id)
          this.displayLaneBytes -= bytes
          this.preparedBytes -= bytes
          held?.release()
          held = null
        }
        const entry = this.memory.retain(id, { tier: 'rebuildable', bytes, owner: sheetId, onRelease: () => { forget(); onRelease() } })
        if (!entry) {
          // Back to the build's charge; the caller's refusal path releases all
          // of it, so a restore the full pool cannot re-admit changes nothing.
          building += bytes
          this.displayLaneBuilding += bytes
          setShare(building)
          return null
        }
        const record: DisplayLaneRecord = {
          bytes, pins: 0, used: ++this.useClock,
          evict: () => { forget(); entry.release(); onRelease() },
          hold: () => {
            // Same total: the retained bytes become a transient charge.
            held = this.memory.charge()
            entry.release()
            held.set(bytes)
          },
          retire: onRelease,
        }
        this.displayLanes.set(id, record)
        this.displayLaneBuildSlots--
        return {
          release: () => { forget(); entry.release() },
          pin: () => {
            record.pins++
            record.used = ++this.useClock
            const unpin = entry.pin()
            let done = false
            return () => { if (done) return; done = true; record.pins--; unpin() }
          },
        }
      },
    }
  }
  private prepareRefusal(requiredBytes: number): PrepareOutcome {
    return this.closed ? { kind: 'stale' } : { kind: 'quota', limitBytes: this.memory.limitBytes, requiredBytes }
  }
  /** Lease only complete, value-owned columns. The scalar port exposes no
   * writable lane aliases; concurrent preparation must respect these pins. */
  private preparedSortLease(sheetId: string, col: number, expected: SourceStamp): PreparedSortLease | undefined {
    if (this.closed || !sameStamp(this.store(sheetId).stamp, expected)) return undefined
    const key = this.preparedKey(expected, col), column = this.prepared.get(key), entry = this.preparedEntries.get(key)
    if (!column || !entry?.live) return undefined
    this.prepared.delete(key); this.prepared.set(key, column)
    entry.touch()
    this.preparedUse.set(key, ++this.useClock)
    const unpin = entry.pin()
    this.preparedPins.set(key, (this.preparedPins.get(key) ?? 0) + 1)
    let released = false
    return {
      stamp: Object.freeze({ ...column.stamp }),
      read: async (r0, r1, put, cooperate) => {
        const current = () => !released && !this.closed && entry.live && sameStamp(this.store(sheetId).stamp, expected)
        if (!current()) return 'stale'
        let units = 0
        for (const page of column.pages) {
          if (page.firstRow > r1) break
          if (preparedRowAt(page, page.count - 1) < r0) continue
          let low = 0, high = page.count
          while (low < high) {
            const mid = Math.floor((low + high) / 2)
            if (preparedRowAt(page, mid) < r0) low = mid + 1
            else high = mid
          }
          for (let at = low; at < page.count; at++) {
            const row = preparedRowAt(page, at)
            if (row > r1) break
            if (++units === 256) { units = 0; if (!current()) return 'stale' }
            const m = preparedMetadataAt(page, at), code = page.codes[m], tag = code % 4, flags = Math.floor(code / 4), raw = page.values[at]
            const value = tag === TAG_NULL ? null : tag === TAG_NUMBER ? raw : tag === TAG_BOOLEAN ? raw !== 0 : column.strings[raw]
            put(row, value, (flags & F_ERROR) !== 0, (flags & F_UNAVAILABLE) !== 0)
            if (cooperate.due()) { await cooperate.pause(); if (!current()) return 'stale' }
          }
        }
        return current() ? 'complete' : 'stale'
      },
      release: () => {
        if (released) return
        released = true
        unpin()
        const count = this.preparedPins.get(key) ?? 0
        if (count <= 1) {
          this.preparedPins.delete(key)
          // The single uncharge point of a column leased across session close.
          const closing = this.closingPins.get(key)
          if (closing) {
            this.closingPins.delete(key)
            closing.held.release()
            this.preparedBytes -= closing.bytes
          } else if (!this.closed && !sameStamp(this.store(sheetId).stamp, column.stamp)) this.dropPrepared(key)
        }
        else this.preparedPins.set(key, count - 1)
      },
    }
  }
  /** Column page from resident lanes over a residual membership. */
  private preparedPage(column: PreparedColumn, residual: readonly SourceRowInterval[], limit: number): ColumnEntry[] {
    const items: ColumnEntry[] = []
    visitPreparedRows(column.count, k => columnRowAt(column, k), residual, limit,
      k => items.push(preparedEntry(column, k)),
      (r0, r1) => items.push({ kind: 'blank', r0, r1 }),
    )
    return items
  }
  /** Bounded wire lanes avoid rebuilding cell objects for sort keys. Giant
   * repeated strings stay on the cell path: never expand them per row into a
   * multi-gigabyte UTF-16 buffer before the consumer can admit that allocation. */
  private preparedLanes(column: PreparedColumn, residual: readonly SourceRowInterval[], limit: number): ColumnEntry[] {
    const items: ColumnEntry[] = []
    let left = Math.min(limit, PREPARED_PAGE_ENTRIES)
    for (const interval of residual) {
      if (!left) break
      const r0 = interval.r0, r1 = Math.min(interval.r1, r0 + left - 1)
      // Repeated ordinary text is cheaper as dictionary-backed cell entries
      // than UTF-16 encoding/decoding on every sort. Numeric/error pages use lanes.
      if (column.pages.some(page => page.plainText && page.firstRow <= r1 && preparedRowAt(page, page.count - 1) >= r0)) return this.preparedPage(column, residual, limit)
      const builder = new LaneBuilder()
      let textUnits = 0
      visitPreparedRows(column.count, k => columnRowAt(column, k), [{ r0, r1 }], r1 - r0 + 1,
        k => {
          const page = column.pages[Math.floor(k / PREPARED_PAGE_ENTRIES)], at = k % PREPARED_PAGE_ENTRIES
          const m = preparedMetadataAt(page, at), code = page.codes[m], tag = code % 4, flags = Math.floor(code / 4), raw = page.values[at]
          const value = tag === TAG_NULL ? null : tag === TAG_NUMBER ? raw : tag === TAG_BOOLEAN ? raw !== 0 : column.strings[raw]
          textUnits += typeof value === 'string' ? value.length : flags & F_ERROR ? String(value).length : 0
          if (textUnits <= 32768) builder.add(preparedRowAt(page, at), value, (flags & F_ERROR) !== 0, page.styles[m], (flags & F_UNAVAILABLE) !== 0)
        }, () => {},
      )
      if (textUnits > 32768) return this.preparedPage(column, residual, limit)
      items.push(builder.build(r0, r1))
      left -= r1 - r0 + 1
    }
    return items
  }
  /**
   * The sheet store with prepared columns served from resident lanes and with
   * SESSION-OWNED pagination: cursors are positional over the requested
   * membership (`vq1:<query fingerprint>:<interval>:<row>`), and every page asks
   * the backing store for the residual membership without a backend cursor. A
   * cursor therefore stays valid when its column is prepared or evicted between
   * pages, whatever cursor encoding the store uses (§4.1 cursors are opaque).
   *
   * Value-query facade for worker sort/filter/search/viewport value queries,
   * not a general capability proxy. Drawing reads bypass it; main-thread value
   * readers use their original source store for payload settlement.
   */
  preparedStore(sheetId: string, backing?: SourceStore): SourceStore {
    const store = backing ?? this.store(sheetId)
    const session = this
    const prepared: BoundedSortLaneStore & PreparedSortStore = {
      [PREPARED_SORT_READER]: (col, stamp) => session.preparedSortLease(sheetId, col, stamp),
      [BOUNDED_SORT_LANES]: true,
      get stamp() { return store.stamp },
      get valuePolicy() { return store.valuePolicy },
      get extent() { return store.extent },
      readCell: (at, options) => store.readCell(at, options),
      readRows: (range, cursor, options) => store.readRows(range, cursor, options),
      scanPopulated: (request, options) => store.scanPopulated(request, options),
      queryStructural: (rect, options) => store.queryStructural(rect, options),
      queryOverview: (request, options) => store.queryOverview(request, options),
      ensureComplete: (rect, options) => store.ensureComplete(rect, options),
      release: () => store.release(),
      queryColumn: (request, options) => session.pagedColumn(store, request, options),
      // A consumer that copied a column page out settles it here: the backing page it re-wraps ends its charge.
      settle: (payload) => store.settle?.(session.columnPages.get(payload) ?? payload),
      // Task 9 worker find prepares CF text scopes through the same wrapper.
      ...(store.readConditionalFormatting ? { readConditionalFormatting: (request, memory, options) => store.readConditionalFormatting!(request, memory, options) } : {}),
    }
    return prepared
  }
  private async pagedColumn(store: SourceStore, request: ColumnQuery, options: { signal: AbortSignal; stamp: SourceStamp }): Promise<Page<ColumnEntry>> {
    const stamp = store.stamp
    if (options.signal?.aborted) return failedPage(stamp, failure('cancelled', 'Request cancelled'))
    if (!options.stamp || !sameStamp(options.stamp, stamp)) return failedPage(stamp, failure('stale-source', 'Source owner changed', true))
    if (!isValidCoordinate(0, request.col)) return failedPage(stamp, failure('invalid-coordinate', 'Invalid column'))
    if (!Number.isSafeInteger(request.limit) || request.limit <= 0) return failedPage(stamp, failure('invalid-source-rect', 'Invalid limit'))
    let intervals: SourceRowInterval[] | null
    try { intervals = rowSetIntervals(request.rows) } catch (cause) {
      return failedPage(stamp, failure('invalid-source-rect', (cause as Error).message))
    }
    // Resident row-set refs are resolved only by the backend (S1.2).
    if (!intervals) return store.queryColumn(request, options)
    const fingerprint = queryFingerprint(request.col, stamp, intervals, request.encoding ?? 'entries')
    let at = 0, row = intervals[0]?.r0 ?? 0
    if (request.cursor !== undefined) {
      const parts = request.cursor.split(':')
      const i = Number(parts[2]), r = Number(parts[3])
      if (parts.length !== 4 || parts[0] !== 'vq1' || parts[1] !== fingerprint || !Number.isSafeInteger(i)
        || i < 0 || i >= intervals.length || !isValidCoordinate(r, 0) || r < intervals[i].r0 || r > intervals[i].r1) {
        return failedPage(stamp, failure('invalid-cursor', 'Invalid or foreign column cursor'))
      }
      at = i; row = r
    }
    const residual = residualIntervals(intervals, at, row)
    if (!residual.length) return { items: [], completeness: 'complete', stamp }
    const key = this.preparedKey(stamp, request.col)
    const prepared = this.prepared.get(key)
    let items: readonly ColumnEntry[]
    let completeness: Page<ColumnEntry>['completeness'] = 'complete'
    let backing: Page<ColumnEntry> | undefined
    if (prepared) {
      this.prepared.delete(key)
      this.prepared.set(key, prepared)
      this.preparedEntries.get(key)?.touch()
      items = request.encoding === 'lanes' ? this.preparedLanes(prepared, residual, request.limit) : this.preparedPage(prepared, residual, request.limit)
    } else {
      const page = await store.queryColumn({ col: request.col, rows: { kind: 'intervals', intervals: residual }, limit: request.limit, ...(request.encoding ? { encoding: request.encoding } : {}) }, options)
      if (page.error) return { ...page, nextCursor: undefined }
      if (!sameStamp(page.stamp, stamp)) return failedPage(stamp, failure('stale-source', 'Column page owner changed', true))
      items = page.items
      completeness = page.completeness
      backing = page
    }
    // Advance the position by the rows these entries cover; entries must cover the
    // residual membership contiguously, in order, or the page is malformed.
    let j = 0, next = residual[0].r0
    for (const item of items) {
      const first = 'row' in item ? item.row : item.r0, last = 'row' in item ? item.row : item.r1
      if (j >= residual.length || first !== next || last < first || last > residual[j].r1) {
        return failedPage(stamp, failure('page-error', 'Column page does not cover its rows contiguously'))
      }
      next = last + 1
      if (next > residual[j].r1) { j++; if (j < residual.length) next = residual[j].r0 }
    }
    if (j < residual.length && !items.length) return failedPage(stamp, failure('page-error', 'Column page made no progress'))
    const out: Page<ColumnEntry> = {
      items, completeness, stamp,
      ...(j < residual.length ? { nextCursor: `vq1:${fingerprint}:${at + j}:${next}` } : {}),
    }
    if (backing) this.columnPages.set(out, backing)
    return out
  }
  /** The backing store page each re-wrapped column page carries, for `preparedStore`'s `settle`. */
  private readonly columnPages = new WeakMap<object, object>()
  /** Structural handles are value-owned and shared by every guard (§6.3). Only a
   * complete index is cached; incomplete coverage is re-queried next time. */
  private async structure(sheetId: string, signal: AbortSignal): Promise<StructuralIndex> {
    const store = this.store(sheetId)
    const stamp = store.stamp
    const cached = this.structures.get(sheetId)
    if (cached && sameStamp(cached.stamp, stamp)) return cached
    const result = await store.queryStructural(FULL_SHEET, { signal, stamp })
    const index = this.options.allocation ? controlStructure(result, this.options.allocation) : new StructuralIndex(result)
    // The index cloned every record: the query result's own charge ends here.
    if (this.options.allocation) store.settle?.(result)
    // Cache only a complete index for the generation it was queried under.
    if (index.completeness === 'complete' && sameStamp(index.stamp, stamp) && !this.closed) {
      this.dropStructure(sheetId)
      const bytes = STRUCTURE_BASE_BYTES + index.recordCount * STRUCTURE_RECORD_BYTES
      const entry = this.memory.retain(structureKey(sheetId), {
        mainOwned: !this.options.allocation, tier: 'rebuildable', bytes, owner: sheetId, onRelease: () => this.dropStructure(sheetId),
      })
      // Not admitted: the index still serves this operation, uncached.
      if (entry) {
        this.structures.set(sheetId, index)
        this.structureEntries.set(sheetId, entry)
        this.structureBytes += bytes
      }
    } else if (cached && !sameStamp(cached.stamp, stamp)) this.dropStructure(sheetId)
    return index
  }
  /** The single uncharge point of a cached structural handle. */
  private dropStructure(sheetId: string): void {
    this.structures.delete(sheetId)
    const entry = this.structureEntries.get(sheetId)
    if (!entry) return
    this.structureEntries.delete(sheetId)
    this.structureBytes -= entry.bytes
    entry.release()
  }
  /** Populated-cell feed for outside-column guards over resident readRows pages.
   * Honors the caller's per-page limit: a store page larger than the limit is
   * served in slices, resuming at an offset within that same store page. With a
   * slice, each served page (at most 200 source rows) steps the shared budget.
   * Each store page is settled once its cells are copied out: its admission
   * charge ends with the read, not when the collector reclaims the page. */
  populatedSource(sheetId: string, signal: AbortSignal, slice?: CooperativeSlice<string>): PopulatedCellSource {
    const store = this.store(sheetId), backing = this.source.store(sheetId)
    return {
      async iterate(range, cursor, limit) {
        if (limit !== undefined && (!Number.isSafeInteger(limit) || limit <= 0)) throw new RangeError('Invalid populated page limit')
        let storeCursor: string | undefined, skip = 0
        if (cursor !== undefined) {
          let decoded: unknown
          try { decoded = JSON.parse(cursor) } catch { decoded = undefined }
          if (!Array.isArray(decoded) || decoded.length !== 2 || !(decoded[0] === null || typeof decoded[0] === 'string')
            || !Number.isSafeInteger(decoded[1]) || decoded[1] < 0) throw new RangeError('Invalid populated cursor')
          storeCursor = decoded[0] ?? undefined
          skip = decoded[1]
        }
        const page = await store.readRows(range, storeCursor, { signal, stamp: store.stamp })
        const all = page.items.flatMap(row => row.cells
          .filter(cell => cell.value !== null || cell.formula !== undefined)
          .map(cell => ({ row: cell.row, col: cell.col })))
        const complete = page.completeness === 'complete' && page.error === undefined
        backing.settle?.(page)
        if (!complete) return { items: [], completeness: 'incomplete', missing: [range] }
        const end = limit === undefined ? all.length : Math.min(all.length, skip + limit)
        const items = all.slice(skip, end)
        const nextCursor = end < all.length ? JSON.stringify([storeCursor ?? null, end])
          : page.nextCursor !== undefined ? JSON.stringify([page.nextCursor, 0]) : undefined
        await slice?.step('guard', Math.max(1, items.length))
        return { items, completeness: 'complete', missing: [], ...(nextCursor !== undefined ? { nextCursor } : {}) }
      },
    }
  }
  private coverageDiagnostics(sheetId: string): readonly WorkerDiagnostic[] {
    return this.source.coverageDiagnostics?.(sheetId) ?? []
  }
  /** Sort draft: structural guard, cooperative key sort, cooperative mask
   * projection, then one validated commit. The draft order/inverse and mask are
   * charged to the transient ledger until the operation ends. */
  async sort(owner: CacheIdentity, spec: SortSpec | null, signal: AbortSignal, hooks: OperationHooks = {}): Promise<OperationOutcome> {
    const drained = retainUntilDrained(signal)
    try { return await this.sortOwned(owner, spec, signal, hooks) }
    finally { drained() }
  }
  private async sortOwned(owner: CacheIdentity, spec: SortSpec | null, signal: AbortSignal, hooks: OperationHooks = {}): Promise<OperationOutcome> {
    if (!this.isCurrent(owner)) return { kind: 'stale' }
    const resident = this.residentNow(owner.sheetId) ?? await this.residentFor(owner, signal)
    if ('kind' in resident) return resident
    const state = resident.state
    // The captured view must not be evicted while this draft reads it.
    const unpin = this.pinView(owner.sheetId)
    const slice = this.slice(signal)
    const charge = this.charge()
    try {
      if (spec !== null) {
        const guard = await guardSort(spec.range, await this.structure(owner.sheetId, signal), this.populatedSource(owner.sheetId, signal, slice))
        // Hand over to the sort kernel's own budget at a yield.
        await slice.flush('guard')
        const halt = this.halted(owner, signal)
        if (halt) return halt
        if (!guard.ok) return guardOutcome(guard, this.coverageDiagnostics(owner.sheetId))
      }
      hooks.progress?.(1, VIEW_OPERATION_STAGES)
      const store = this.preparedStore(owner.sheetId)
      // Make room for the kernel's working set, then let its own budget admit
      // against the AGGREGATE document pool (every sheet's retained bytes).
      this.memory.trim(Math.max(0, this.memory.limitBytes - this.sortEstimate(spec)))
      const result = await sortRowOrder(store, spec, {
        signal, stamp: store.stamp, locale: this.options.locale,
        awaitYield: work => this.afterYield(work, signal),
        hidden: hiddenSourceRowsFromDisplay(state.order, state.visibility),
        residentWorkerBytes: this.memory.totalBytes, maxWorkerBytes: this.memory.limitBytes,
        ...(this.options.allocation ? { allocation: this.options.allocation } : {}),
        ...(this.source.retainsKeyStrings?.(owner.sheetId) === true ? { sourceRetainsStrings: true } : {}),
        ...(this.options.yield ? { yield: phase => awaitQueryDeadline(this.options.yield!(phase), signal) } : {}),
        ...(this.options.now ? { now: this.options.now } : {}),
      })
      if (result.kind !== 'complete') return sortFailure(result, spec)
      // Guards and kernels awaited: continue only if nothing superseded the base.
      const halt = this.halted(owner, signal)
      if (halt) return halt
      hooks.progress?.(2, VIEW_OPERATION_STAGES)
      const orderBytes = result.ledger.orderBytes + result.ledger.inverseBytes
      // The kernel's bookkeeping is read: its charge ends here (the order keeps its own).
      this.options.allocation?.settle?.(result.metadata)
      if (!charge.set(this.options.allocation ? 0 : orderBytes)) return this.refusal(orderBytes)
      const projected = await this.projectDraft(owner, state.filter, result.order, state.matches ?? matchAll, slice, signal, charge, this.options.allocation ? 0 : orderBytes)
      if (projected.kind !== 'projected') return projected
      hooks.progress?.(3, VIEW_OPERATION_STAGES)
      // The draft's bytes become the retained view: uncharge them first so the
      // commit never counts them twice. Recipe: the sort pinned exactly the rows
      // hidden by the filter it ran under.
      charge.adopt?.([projected.visibility, projected.visibility.words, projected.visibility.words.buffer, projected.visibility.summaries, projected.visibility.summaries.buffer], maskBytes(projected.visibility) + (this.options.allocation ? 1024 : 0), true)
      charge.set(0)
      return this.commitOutcome(() => this.commitDraft(owner, {
        order: result.order, visibility: projected.visibility, sort: spec, filter: state.filter, matches: state.matches,
      }, Object.freeze({ sortFilter: state.filter, sortMatches: state.matches })))
    } finally {
      charge.release()
      slice.dispose()
      unpin()
    }
  }
  /** Maps a validated commit to an outcome; an unadmittable view is quota. */
  private commitOutcome(commit: () => CommittedView | null): OperationOutcome {
    try {
      const view = commit()
      return view ? { kind: 'committed', view } : { kind: 'stale' }
    } catch (cause) {
      if (cause instanceof ViewQuotaError) return this.refusal(cause.requiredBytes)
      throw cause
    }
  }
  /** Resident view without awaiting (no extra scheduling turn for the common
   * case); null when an evicted order needs the async rebuild. */
  private residentNow(sheetId: string): { state: ResidentState } | null {
    const state = this.state(sheetId)
    if (isResidentState(state)) return { state }
    if (state.order === null) return null
    try { return { state: this.residentSync(sheetId) } } catch { return null }
  }
  /** Materializes the owner's sheet view for an operation and rechecks the owner. */
  private async residentFor(owner: CacheIdentity, signal: AbortSignal): Promise<{ state: ResidentState } | OperationOutcome> {
    const resident = await this.materialize(owner.sheetId, signal)
    if ('kind' in resident) return resident
    if (signal.aborted) return { kind: 'cancelled' }
    if (!this.isCurrent(owner)) return { kind: 'stale' }
    return { state: resident.state }
  }
  /** Filter draft: rule evaluation, cooperative mask projection, the drawing
   * geometry guard over before/after metrics, then one validated commit. */
  async filter(owner: CacheIdentity, spec: FilterSpec | null, nowMs: number, signal: AbortSignal, hooks: OperationHooks = {}): Promise<OperationOutcome> {
    const drained = retainUntilDrained(signal)
    try { return await this.filterOwned(owner, spec, nowMs, signal, hooks) }
    finally { drained() }
  }
  private async filterOwned(owner: CacheIdentity, spec: FilterSpec | null, nowMs: number, signal: AbortSignal, hooks: OperationHooks = {}): Promise<OperationOutcome> {
    if (!this.isCurrent(owner)) return { kind: 'stale' }
    let normalized: FilterSpec | null
    try { normalized = normalizeFilter(spec) } catch (cause) {
      return { kind: 'refused', refusal: { reason: 'invalid-rule', message: (cause as Error).message } }
    }
    const evaluator = this.options.filterEvaluator
    if (normalized && !evaluator) {
      return { kind: 'refused', refusal: { reason: 'unsupported', message: 'Typed filter rule evaluation is not available yet (S8)' } }
    }
    const resident = this.residentNow(owner.sheetId) ?? await this.residentFor(owner, signal)
    if ('kind' in resident) return resident
    const state = resident.state
    const unpin = this.pinView(owner.sheetId)
    const slice = this.slice(signal)
    const charge = this.charge()
    const metricsCharge = this.charge()
    try {
      let matches: ((row: SourceRow, filter: FilterSpec) => boolean) | undefined
      if (normalized && evaluator) {
        // §4.4: an unavailable (cache-less formula) value inside the rule
        // columns' body refuses the filter with its count and first address;
        // unavailable cells elsewhere never block. Checked before any rule runs.
        // Engine documents have no unavailable values (§4.4): nothing to scan.
        const domain = this.store(owner.sheetId).valuePolicy === 'cached' ? filterValueDomain(normalized) : null
        // A completed scan of a domain is fixed for its value generation: a
        // repeated filter over the same columns and band reuses its outcome
        // rather than re-reading every row (clear or refused only; incomplete,
        // cancelled and failed scans are never kept).
        const domainKey = domain ? JSON.stringify([this.store(owner.sheetId).stamp, domain]) : ''
        const knownScan = domain ? this.domainScans.get(domainKey) : undefined
        if (knownScan && knownScan.kind === 'refused') return { kind: 'refused', refusal: knownScan.refusal }
        if (domain && !knownScan) {
          const store = this.preparedStore(owner.sheetId)
          // Its own yield budget, charged in batches of scanned entries (like
          // the guard's 32-row words) and created on first charge: a small
          // domain samples no clock, and the rule/guard phases keep the
          // operation slice's accounting unchanged.
          let scanSlice: CooperativeSlice<string> | undefined
          let pending = 0
          let scan: Awaited<ReturnType<typeof scanValueDomain>>
          try {
            scan = await scanValueDomain(store, domain, { signal, stamp: store.stamp }, async units => {
              pending += units
              if (pending < DOMAIN_SCAN_CHARGE) return
              scanSlice ??= this.slice(signal)
              const due = scanSlice.due(pending)
              pending = 0
              if (due) await scanSlice.pause('filter-domain')
            })
          } finally { scanSlice?.dispose() }
          const halt = this.halted(owner, signal)
          if (halt) return halt
          if (scan.kind === 'clear' || scan.kind === 'refused') {
            if (this.domainScans.size >= DOMAIN_SCAN_CACHE) this.domainScans.delete(this.domainScans.keys().next().value!)
            this.domainScans.set(domainKey, scan)
          }
          switch (scan.kind) {
            case 'clear': break
            case 'refused': return { kind: 'refused', refusal: scan.refusal }
            case 'incomplete': return { kind: 'incomplete', missing: scan.missing }
            case 'cancelled': return { kind: 'cancelled' }
            case 'error': return scan.error.code === 'stale-source' ? { kind: 'stale' } : { kind: 'error', error: scan.error }
          }
        }
        const displayLanes = this.displayLaneAdmission(owner.sheetId)
        const evaluation = await awaitQueryDeadline(evaluator({ store: this.preparedStore(owner.sheetId), spec: normalized, nowMs, signal, cooperate: slice, displayLanes }), signal)
        if (evaluation.kind !== 'complete') return evaluation
        const halt = this.halted(owner, signal)
        if (halt) return halt
        matches = evaluation.matches
      }
      hooks.progress?.(1, VIEW_OPERATION_STAGES)
      const projected = await this.projectDraft(owner, normalized, state.order, matches ?? matchAll, slice, signal, charge, 0)
      if (projected.kind !== 'projected') return projected
      hooks.progress?.(2, VIEW_OPERATION_STAGES)
      const geometry = this.source.geometry(owner.sheetId)
      const guardRange = normalized?.range ?? state.filter?.range
      if (guardRange) {
        // Admit both transient projections (dense sections per order band) first.
        const metricsBytes = 2 * metricsUpperBound(state.order)
        if (!metricsCharge.set(metricsBytes)) return this.refusal(metricsBytes)
        const before = createSheetMetrics({ rows: geometry.rows, cols: geometry.cols, order: state.order, visibility: state.visibility })
        const after = createSheetMetrics({ rows: geometry.rows, cols: geometry.cols, order: state.order, visibility: projected.visibility })
        let guard: GuardOutcome
        try {
          guard = await guardFilter({
            range: guardRange, candidateVisibility: projected.visibility, currentVisibility: state.visibility,
            projectionBefore: before, projectionAfter: after, structure: await this.structure(owner.sheetId, signal),
            scratch: {
              // A separate share: the guard bitmap is live alongside the draft mask.
              charge: bytes => {
                const scratch = this.charge()
                if (!scratch.set(bytes)) throw new QuotaHalt(bytes)
                return () => scratch.release()
              },
            },
            cooperate: {
              due: units => slice.due(units),
              pause: async () => {
                await slice.pause('guard')
                const halt = this.halted(owner, signal)
                if (halt) throw new GuardHalt(halt)
              },
            },
          })
        } catch (cause) {
          if (cause instanceof GuardHalt) return cause.outcome
          if (cause instanceof QuotaHalt) return this.refusal(cause.requiredBytes)
          throw cause
        }
        if (!guard.ok) return guardOutcome(guard, this.coverageDiagnostics(owner.sheetId))
      }
      const halt = this.halted(owner, signal)
      if (halt) return halt
      hooks.progress?.(3, VIEW_OPERATION_STAGES)
      // The draft mask becomes the retained view (no double count at commit).
      charge.adopt?.([projected.visibility, projected.visibility.words, projected.visibility.words.buffer, projected.visibility.summaries, projected.visibility.summaries.buffer], maskBytes(projected.visibility) + (this.options.allocation ? 1024 : 0), true)
      charge.set(0)
      metricsCharge.set(0)
      return this.commitOutcome(() => this.commitDraft(owner, {
        order: state.order, visibility: projected.visibility, sort: state.sort, filter: normalized, matches,
      }))
    } catch (cause) {
      // The AbortError comes from the session's own interruptibleStore facade (interruptibleStore,
      // installed in DocumentSession.store) plus the evaluator's throwIfAborted; sort() handles
      // the facade through its own path. Map that abort to { kind: 'cancelled' } rather than
      // an unhandled rejection.
      if (signal.aborted && cause instanceof DOMException && cause.name === 'AbortError') return { kind: 'cancelled' }
      throw cause
    } finally {
      metricsCharge.release()
      charge.release()
      slice.dispose()
      unpin()
    }
  }
  /** Re-checks cancellation and the full owner after the await: a page computed
   * while a newer view committed is never published under the old owner. */
  async valueQuery(owner: CacheIdentity, query: ColumnQuery, signal: AbortSignal): Promise<Page<ColumnEntry> | { kind: 'stale' } | { kind: 'cancelled' }> {
    if (!this.isCurrent(owner)) return { kind: 'stale' }
    const store = this.preparedStore(owner.sheetId)
    const page = await store.queryColumn(query, { signal, stamp: store.stamp })
    if (signal.aborted) return { kind: 'cancelled' }
    if (!this.isCurrent(owner)) return { kind: 'stale' }
    return page
  }
  /** Reuse one admitted projection per current sheet geometry/owner. Its charge
   * includes borrowed order/mask/axes, so eviction of a view cannot uncharge
   * buffers still held by a cached or in-flight projection. */
  private async queryVisibility(view: SheetViewSnapshot, geometry: SheetGeometry, signal: AbortSignal): Promise<CompactRowVisibility> {
    if (view.filter !== null) return view.visibility
    if (view.order.kind === 'identity' || !geometry.baseHidden.intervals.length) return visibilityFromHidden(geometry.baseHidden)
    const steps = projectVisibilitySteps(geometry.baseHidden, null, view.order, matchAll)
    const slice = this.slice(signal)
    try {
      for (;;) {
        if (signal.aborted) throw new FindError('cancelled', 'Query cancelled')
        if (!this.isCurrent(view.identity)) throw new FindError('stale', 'Query owner changed')
        const next = steps.next()
        if (next.done) return next.value.visibility
        if (slice.due(next.value)) await slice.pause('query-projection')
      }
    } finally { slice.dispose() }
  }
  async viewport(owner: CacheIdentity, window: LogicalViewport, signal: AbortSignal, scope?: 'frame' | 'tile'): Promise<{ result: ViewportResult; diagnostics: readonly WorkerDiagnostic[] } | Halt> {
    if (!this.isCurrent(owner)) return { kind: 'stale' }
    const ready = await this.ensureView(owner.sheetId, signal)
    if (ready.kind !== 'resident') return ready
    const halted = this.halted(owner, signal)
    if (halted) return halted
    const geometry = this.source.geometry(owner.sheetId), view = ready.view
    const profile = this.options.profile ?? 'D', budget = WORKER_QUERY_BYTES[profile], workspace = 2 * budget
    const charge = this.charge()
    const unpinView = this.pinView(owner.sheetId)
    let unpinProjection: (() => void) | undefined
    let producers = 0, ended = false
    // Closing the session closes its own pool to admission, but this share stays
    // owned until late provider observers drain. Other document pools are separate.
    const drained = () => { if (ended && producers === 0) charge.release() }
    const track = <T>(start: () => Promise<T>): Promise<T> => {
      producers++
      let work: Promise<T>
      try { work = start() } catch (cause) { producers--; drained(); throw cause }
      // This observer schedules drainage behind the interruptible facade's late
      // fulfillment/rejection observer. A cancelled public request cannot end
      // ownership while that observer still receives the provider's page.
      const finish = () => { void Promise.resolve().then(() => { producers--; drained() }) }
      void work.then(finish, finish)
      return work
    }
    try {
      if (!charge.set(workspace)) return this.refusal(workspace)
      const key = cacheKey(owner)
      let cached = this.projections.get(owner.sheetId)
      if (cached && (cached.key !== key || cached.geometry !== geometry || !cached.entry.live)) {
        cached.retired = true
        if (!cached.readers) cached.entry.release()
        this.projections.delete(owner.sheetId); cached = undefined
      }
      if (!cached) {
        const borrowed = orderBytes(view.order) + maskBytes(view.visibility) + axisBytes(geometry.rows) + axisBytes(geometry.cols)
        const upper = metricsUpperBound(view.order) + (2 * geometry.rowOverrides.length + 2 * view.order.bands.length + 1) * 160 + borrowed
        if (!charge.set(workspace + upper)) return this.refusal(workspace + upper)
        const visibility = await this.queryVisibility(view, geometry, signal)
        const halt = this.halted(owner, signal)
        if (halt) return halt
        const raced = this.projections.get(owner.sheetId)
        if (raced?.key === key && raced.geometry === geometry && raced.entry.live) {
          cached = raced
          charge.set(workspace)
        } else {
          const metrics = createSheetMetrics({ rows: geometry.rows, cols: geometry.cols, order: view.order, visibility })
          const bytes = projectionBytes(metrics) + borrowed
          charge.set(workspace)
          const entry = this.memory.retain(JSON.stringify(['viewport', key, ++this.projectionSerial]), { tier: 'rebuildable', owner: owner.sheetId, bytes, onRelease: () => {
            const current = this.projections.get(owner.sheetId)
            if (current?.key === key && current.geometry === geometry) this.projections.delete(owner.sheetId)
          } })
          if (!entry?.live) return this.refusal(bytes)
          cached = { key, geometry, metrics, entry, readers: 0, retired: false }
          this.projections.set(owner.sheetId, cached)
        }
      }
      cached.readers++
      const borrowed = cached, unpin = cached.entry.pin()
      unpinProjection = () => { unpin(); borrowed.readers--; if (borrowed.retired && !borrowed.readers) borrowed.entry.release() }
      const raw = this.source.store(owner.sheetId)
      const tracked = interruptibleStore({
        ...this.preparedStore(owner.sheetId),
        readCell: (at, options) => track(() => raw.readCell(at, options)),
        readRows: (range, cursor, options) => track(() => raw.readRows(range, cursor, options)),
        queryStructural: (rect, options) => track(() => raw.queryStructural(rect, options)),
        queryOverview: (query, options) => track(() => raw.queryOverview(query, options)),
      })
      const store = boundedQueryStore(tracked, budget, undefined, VIEWPORT_DETAIL_LIMITS[profile].records, false, false, this.memory, this.queryYield)
      const overflow = new ViewportOverflowCollector(budget)
      const out = await queryViewport(store, cached.metrics, window, owner, { profile, signal, scope, overflowCapture: overflow, textDependencies: true, isCurrent: captured => this.isCurrent(captured) })
      if (out.kind === 'diagnostic') return { kind: 'error', error: failure('invalid-coordinate', out.diagnostics[0]?.message ?? 'Invalid viewport') }
      if (out.kind !== 'viewport') return { kind: out.kind }
      const live = () => {
        if (signal.aborted) throw new FindError('cancelled', 'Viewport cancelled')
        if (!this.isCurrent(owner)) throw new FindError('stale', 'Viewport owner changed')
      }
      if (await this.queryBytes(out, budget, live) > budget) return { kind: 'error', error: failure('resource-limit', 'Viewport reply exceeds its bounded byte budget') }
      const { results, active } = toViewportResults(out)
      const result = { ...results[0], merges: out.merges, coarse: out.coarse, rowLines: out.rowLines, colLines: out.colLines, work: out.work, completeness: out.completeness, ...(out.error ? { error: out.error } : {}), ...(results.length > 1 ? { groups: out.groups } : {}), ...(active ? { active } : {}) } as ViewportResult
      const steps = overflow.finish(cached.metrics, out.cells, owner, window, profile, scope ?? 'frame'), slice = this.slice(signal)
      let proof: ReturnType<typeof steps.next>
      try {
        for (;;) {
          const halt = this.halted(owner, signal)
          if (halt) return halt
          proof = steps.next()
          if (proof.done) break
          if (slice.due(proof.value)) await slice.pause('viewport-overflow')
        }
      } finally { steps.return(undefined as never); slice.dispose() }
      const measured = { ...result, overflowProof: proof.value, queryBytes: 0 }
      // The stamp is counted in the measure (a number slot costs the same at any value).
      const queryBytes = await this.queryBytes({ result: measured, diagnostics: out.diagnostics }, budget, live)
      if (queryBytes > budget - 1024) return { kind: 'error', error: failure('resource-limit', 'Viewport reply exceeds its bounded byte budget') }
      measured.queryBytes = queryBytes
      return { result: measured, diagnostics: out.diagnostics }
    } catch (cause) {
      if (signal.aborted || cause instanceof FindError && cause.code === 'cancelled') return { kind: 'cancelled' }
      if (cause instanceof FindError && cause.code === 'stale') return { kind: 'stale' }
      if (cause instanceof FindError && cause.code === 'resource-limit') return { kind: 'error', error: failure('resource-limit', cause.message, cause.retryable) }
      throw cause
    } finally { unpinProjection?.(); unpinView(); ended = true; drained() }
  }
  /** One resident bounded search per document. Cursors are one-use capabilities
   * of the full workbook owner/query; replacement, abort and close reclaim it. */
  async search(owner: WorkbookOwner, query: SearchQuery, cursor: string | undefined, signal: AbortSignal): Promise<FindPage | Halt> {
    if (this.closed || !sameWorkbookOwner(owner, this.workbookOwner())) return { kind: 'stale' }
    const key = JSON.stringify([workbookIndexKey(owner), query.text, query.caseSensitive, query.sheetIds ?? null])
    let state = this.searchState
    if (cursor !== undefined) {
      if (!state || state.key !== key || state.cursor !== cursor || state.busy) return { kind: 'error', error: failure('invalid-cursor', 'Search cursor expired or does not belong to this query') }
    } else {
      this.stopSearch()
      state = { key, controller: new AbortController(), charge: this.charge(), unpins: [], busy: false, stopped: false, emittedBytes: 0, formattedHitBytes: 0, diagnosticBytes: 0, producers: 0, drained: false, bytes: 0, incomplete: new Set(), regionCharges: [] }
      this.searchState = state
    }
    const current = state!
    current.busy = true
    current.cursor = undefined
    current.emittedBytes = 0
    current.formattedHitBytes = 0
    const abort = () => this.stopSearch(current)
    signal.addEventListener('abort', abort, { once: true })
    const profile = this.options.profile ?? 'D', budget = WORKER_QUERY_BYTES[profile]
    try {
      if (!current.engine) {
        current.bytes = 2 * budget + 32 * FIND_HIT_BUFFER_BUDGET
        if (!current.charge.set(current.bytes)) { this.stopSearch(current); return this.refusal(current.bytes) }
        const sheets: FindSheetInput[] = []
        const regions = new Map<string, RegionStyleResolver>()
        // Stores behind the bounded search wrapper, for per-batch CF preparation.
        const textStores = new Map<string, { store: SourceStore; valueGen: number }>()
        // One bounded CF probe per sheet per search: no-CF sheets never pay per-page.
        const cfPresence = new Map<string, boolean>()
        // The session format budget, shared by text formatting and CF scopes.
        let searchFormatBudget!: FormatBudget
        for (const { sheetId } of this.source.sheets) {
          if (query.sheetIds && !query.sheetIds.includes(sheetId)) continue
          // Importing sheets remain searchable. A nonblocking structural probe
          // marks the result provisional until authored visibility is final.
          const store = this.preparedStore(sheetId, interruptibleStore(this.source.store(sheetId), work => this.observeSearchProducer(current, work)))
          const structure = await store.queryStructural({ r0: 0, r1: 0, c0: 0, c1: 0 }, { signal, stamp: store.stamp })
          if (structure.completeness !== 'complete') current.incomplete.add(sheetId)
          const ready = await this.ensureView(sheetId, signal)
          if (ready.kind !== 'resident') { this.stopSearch(current); return ready }
          if (current.stopped || signal.aborted) return { kind: 'cancelled' }
          if (!sameWorkbookOwner(owner, this.workbookOwner())) { this.stopSearch(current); return { kind: 'stale' } }
          const view = ready.view, geometry = this.source.geometry(sheetId)
          current.unpins.push(this.pinView(sheetId))
          current.bytes += orderBytes(view.order) + maskBytes(view.visibility)
          if (!current.charge.set(current.bytes)) { this.stopSearch(current); return this.refusal(current.bytes) }
          const visibility = await this.queryVisibility(view, geometry, signal)
          if (current.stopped || signal.aborted) return { kind: 'cancelled' }
          // A styled table or pivot formats its cells as the viewer paints them (resident Find does the same).
          const region = await this.findRegionStyles(sheetId, current, signal)
          if (current.stopped || signal.aborted) return { kind: 'cancelled' }
          if (region) regions.set(sheetId, region)
          const bounded = boundedQueryStore(store, budget / 2, bytes => {
            current.emittedBytes += bytes
            if (current.emittedBytes > budget) throw new FindError('resource-limit', 'Search hit page exceeds its bounded byte budget')
          }, 20_000, true, true, this.memory, this.queryYield)
          textStores.set(sheetId, { store: bounded, valueGen: view.identity.valueGen })
          sheets.push({ sheetId, identity: view.identity, order: view.order, visibility,
            isColumnVisible: col => geometry.cols.size(col) > 0,
            store: bounded,
          })
        }
        current.engine = new WorkbookFind({ owner, sheets }, query, {
          signal: current.controller.signal, currentOwner: () => this.workbookOwner(),
          awaitYield: work => this.afterYield(work, current.controller.signal),
          ...(this.options.yield ? { yield: phase => awaitQueryDeadline(this.options.yield!(phase), current.controller.signal) } : {}), ...(this.options.now ? { now: this.options.now } : {}),
          formatBudget: (searchFormatBudget = {
            reserve: bytes => {
              if (!current.charge.set(current.bytes + bytes)) throw new FindError('resource-limit', 'Search formatting exceeds the worker memory budget')
              current.bytes += bytes
            },
            release: bytes => { current.bytes -= bytes; current.charge.set(current.bytes) },
            retain: (targets, bytes, commit, kind) => {
              // A source diagnostic survives the search and belongs to the
              // session: its bytes are already in this share, so keep that
              // ownership through drain without a second copy of headroom.
              if (kind === 'diagnostic') {
                current.charge.adopt?.(targets, bytes)
                current.diagnosticBytes += bytes
                commit()
                return
              }
              // Hit text belongs to the already-reserved query reply.
              if (current.formattedHitBytes + bytes > budget) throw new FindError('resource-limit', 'Search formatted hits exceed the reply memory budget')
              current.formattedHitBytes += bytes
              commit()
              current.bytes -= bytes
              current.charge.set(current.bytes)
            },
          }),
          ...(this.source.displayText ? {
            textOf: (cell, id, allocation, scope) => this.source.displayText!(cell, id, allocation, regions.get(id), scope),
            // Bounded current-generation CF formats for one scan batch (Task 9).
            // Presence is probed once per sheet per search; any other failure
            // keeps base text, never another cell's result.
            prepareScope: async (sheetId, rects, batchSignal) => {
              if (cfPresence.get(sheetId) === false) return undefined
              const entry = textStores.get(sheetId)
              if (!entry?.store.readConditionalFormatting) { cfPresence.set(sheetId, false); return undefined }
              try {
                const text = await import('../xlsx/cf/text')
                const scope = await text.prepareCfWireScope(
                  async chunk => {
                    const result = await entry.store.readConditionalFormatting!({
                      rects: chunk,
                      stamp: { owner: this.docId, sheetId, workbookValueGen: entry.valueGen, cfGen: 0, viewGen: 0, structureGen: 0, clockGen: 0 },
                      grantBytes: text.CF_TEXT_SCOPE_GRANT_BYTES,
                    }, await this.cfAccount(), { signal: batchSignal })
                    return { result, release: () => {} }
                  },
                  rects,
                  {
                    budget: searchFormatBudget,
                    onEmpty: () => cfPresence.set(sheetId, false),
                  },
                )
                if (!scope) return undefined
                cfPresence.set(sheetId, true)
                return scope
              } catch (error) {
                // Typed resource refusals propagate so the engine records the
                // batch and keeps scan/materialization consistent; aborts and
                // anything else stay base (the engine detects cancellation).
                if (error instanceof PackageError && error.code === 'resource-limit') throw error
                return undefined
              }
            },
          } : {}),
        })
      }
      if (signal.aborted) { this.stopSearch(current); return { kind: 'cancelled' } }
      let page = await current.engine.nextPage()
      // Metadata may arrive between continuation requests, or during this scan.
      // Revalidate publication against the latest geometry rather than retaining
      // a hidden-row/column snapshot from the first materialization.
      const visible = new Map<string, { visibility: RowVisibility; geometry: SheetGeometry }>()
      for (const sheetId of new Set(page.hits.map(hit => hit.sheetId))) {
        const view = this.view(sheetId), geometry = this.source.geometry(sheetId)
        visible.set(sheetId, { visibility: await this.queryVisibility(view, geometry, signal), geometry })
      }
      const hits = page.hits.filter(hit => {
        const now = visible.get(hit.sheetId)!
        return now.visibility.visible(hit.displaySlot) && now.geometry.cols.size(hit.source.col) > 0
      })
      const incomplete = [...new Set([...page.incomplete, ...current.incomplete])]
      const { totalKnown, ...partial } = page
      page = { ...partial, hits, incomplete, ...(!incomplete.length && hits.length === partial.hits.length && totalKnown !== undefined ? { totalKnown } : {}) }
      if (current.stopped || signal.aborted) return { kind: 'cancelled' }
      if (!sameWorkbookOwner(owner, this.workbookOwner())) { this.stopSearch(current); return { kind: 'stale' } }
      const bytes = await this.queryBytes(page, budget, () => {
        if (current.stopped || signal.aborted) throw new FindError('cancelled', 'Search cancelled')
        if (!sameWorkbookOwner(owner, this.workbookOwner())) throw new FindError('stale', 'Search owner changed')
      })
      if (bytes > budget) throw new FindError('resource-limit', 'Search reply exceeds its bounded byte budget')
      if (page.complete) this.stopSearch(current)
      else current.cursor = `find:${this.epoch}:${++this.searchSerial}`
      return { ...page, ...(current.cursor ? { cursor: current.cursor } : {}) }
    } catch (cause) {
      this.stopSearch(current)
      if (signal.aborted || cause instanceof FindError && (cause.code === 'closed' || cause.code === 'cancelled')) return { kind: 'cancelled' }
      if (cause instanceof FindError && cause.code === 'stale') return { kind: 'stale' }
      if (cause instanceof FindError && cause.code === 'resource-limit') return { kind: 'error', error: failure('resource-limit', cause.message, cause.retryable) }
      throw cause
    } finally {
      signal.removeEventListener('abort', abort)
      current.busy = false
      if (current.stopped) this.drainSearch(current)
    }
  }
  /**
   * The region layer one search formats a sheet with: the sheet's styled tables and pivots, read through the
   * same bounded descriptors the viewer decodes (regionStyles and pivotDisplay reads) and built by the same lazy
   * module, so Find matches the text the viewer paints. Only a sheet with styled tables or pivots loads style
   * code. Descriptors and the decoded layer are charged to this search and released with it; a descriptor over
   * the search budget, or a refused charge, leaves the sheet formatted by its own styles.
   */
  private async findRegionStyles(sheetId: string, current: NonNullable<DocumentSession['searchState']>, signal: AbortSignal): Promise<RegionStyleResolver | undefined> {
    const tables = this.source.hasRegionStyles?.(sheetId) ?? false, pivots = this.source.hasPivotDisplay?.(sheetId) ?? false
    if (!tables && !pivots) return undefined
    const store = this.source.store(sheetId)
    const options = { signal, stamp: store.stamp }
    const grant = WORKER_QUERY_BYTES[this.options.profile ?? 'D']
    const charged = () => { const charge = this.charge(); current.regionCharges.push(charge); return charge }
    try {
      const payloads = [
        ...(tables && store.readRegionStyles ? [await store.readRegionStyles(options, grant, charged())] : []),
        ...(pivots && store.readPivotDisplay ? [await store.readPivotDisplay(options, grant, charged(), this.options.profile ?? 'D')] : []),
      ].filter(payload => ('pivotTables' in payload ? payload.pivotTables.length : payload.tables.length) > 0)
      if (!payloads.length || signal.aborted || current.stopped) return undefined
      const remote = await import('../xlsx/tableStyles/remoteLayer')
      const layers: RegionStyleResolver[] = []
      for (const payload of payloads) {
        const charge = charged()
        if (!charge.set(await remote.decodedRegionLayerBytes(payload))) continue
        const layer = await remote.buildRemoteRegionLayer(sheetId, payload, () => {})
        if (layer) layers.push(layer)
      }
      if (!layers.length) return undefined
      // Tables, then pivots: the order the viewer merges them in (mergeRegionStyleLayers).
      return { styleAt: (row, col, own, mode) => layers.reduce((style, layer) => layer.styleAt(row, col, style, mode), own) }
    } catch {
      // A style layer that cannot be read or built leaves Find with the cells' own formats.
      return undefined
    }
  }
  private stopSearch(state = this.searchState): void {
    if (!state || state.stopped) return
    state.stopped = true
    state.controller.abort()
    state.engine?.close()
    if (!state.busy) this.drainSearch(state)
    if (this.searchState === state) this.searchState = undefined
  }
  private drainSearch(state: NonNullable<DocumentSession['searchState']>): void {
    if (state.drained || !state.stopped || state.busy) return
    // The stopped engine no longer reads its views, reply budget or hit buffer.
    for (const unpin of state.unpins.splice(0)) unpin()
    if (state.producers > 0 && !this.sourceReleased) {
      // A raw read that ignores its abort keeps only what it can still
      // materialize: one page, which boundedQueryStore caps at half the reply
      // budget. Source close ends even a read that never settles.
      const allowance = state.diagnosticBytes + state.producers * WORKER_QUERY_BYTES[this.options.profile ?? 'D'] / 2
      if (allowance !== state.bytes && state.charge.set(allowance)) state.bytes = allowance
      this.parkedSearches.add(state)
      return
    }
    state.drained = true
    this.parkedSearches.delete(state)
    for (const charge of state.regionCharges.splice(0)) charge.release()
    if (state.diagnosticBytes && !this.sourceReleased) {
      // A closed pool cannot resize shares: retain its conservative old charge
      // until the actual source close ends, rather than refunding live bytes.
      state.charge.set(state.diagnosticBytes)
      this.formatDiagnosticCharges.push(state.charge)
    } else state.charge.release()
  }
  private observeSearchProducer(state: NonNullable<DocumentSession['searchState']>, work: Promise<unknown>): void {
    state.producers++
    // A producer observed after the terminal (a queued return()) gets its own allowance.
    if (this.parkedSearches.has(state)) this.drainSearch(state)
    const finish = () => { void Promise.resolve().then(() => { state.producers--; this.drainSearch(state) }) }
    void work.then(finish, finish)
  }
  releaseSearch(cursor: string): boolean {
    if (!this.searchState || this.searchState.cursor !== cursor) return false
    this.stopSearch()
    return true
  }
  /** Compact source-space layout of a sheet (S5.4): what the main thread needs
   * to build the same axis metrics and base visibility as this session. */
  layout(sheetId: string): SheetLayout {
    const geometry = this.source.geometry(sheetId)
    const used = this.store(sheetId).extent.used
    return {
      rowOverrides: geometry.rowOverrides.map(interval => ({ ...interval })),
      colOverrides: geometry.colOverrides.map(interval => ({ ...interval })),
      hidden: geometry.baseHidden.intervals.map(interval => ({ ...interval })),
      ...(geometry.hiddenCols?.length ? { hiddenCols: geometry.hiddenCols.map(interval => ({ ...interval })) } : {}),
      ...(used ? { used: { ...used } } : {}),
      ...(this.source.hasSparklines ? { hasSparklines: this.source.hasSparklines(sheetId) } : {}),
      ...(this.source.hasConditionalFormatting ? { hasConditionalFormatting: this.source.hasConditionalFormatting(sheetId) } : {}),
      ...(this.source.hasRegionStyles ? { hasRegionStyles: this.source.hasRegionStyles(sheetId) } : {}),
      ...(this.source.regionStyleTableCount ? { regionStyleTableCount: this.source.regionStyleTableCount(sheetId) } : {}),
      ...(this.source.hasPivotDisplay ? { hasPivotDisplay: this.source.hasPivotDisplay(sheetId) } : {}),
      ...(this.source.pivotTableCount ? { pivotTableCount: this.source.pivotTableCount(sheetId) } : {}),
      ...(geometry.frozen ? { frozen: { ...geometry.frozen } } : {}),
      ...(geometry.defaultRowPt !== undefined ? { defaultRowPt: geometry.defaultRowPt } : {}),
      ...(geometry.nonUniformFontRows ? { nonUniformFontRows: geometry.nonUniformFontRows.map(interval => ({ ...interval })) } : {}),
      ...(geometry.page ? { page: { ...(geometry.page.setup ? { setup: { ...geometry.page.setup } } : {}), ...(geometry.page.margins ? { margins: { ...geometry.page.margins } } : {}) } } : {}),
    }
  }
  /** One bounded source read for the paged viewer (S5.4), owned by the sheet's
   * committed view: a newer commit, a close or a cancellation withholds it.
   * Store pages carry their own bounds (rows: READ_ROWS_PAGE_ROWS/MAX_CELLS);
   * a scan page is capped at MAX_SCAN_PAGE and continues a resident iterator. */
  /** `retain` (FC-T2): takes over a finished result's worker share so it ends
   * after the kernel posted the reply carrying it (or ended without one). */
  async read(owner: CacheIdentity, query: SourceReadQuery, signal: AbortSignal, retain?: (release: () => void) => void, replyEnvelopeBytes = 1024): Promise<SourceReadResult | { kind: 'stale' } | { kind: 'cancelled' }> {
    if (!this.isCurrent(owner)) return { kind: 'stale' }
    const store = this.store(owner.sheetId)
    const options = { signal, stamp: { ...store.stamp } }
    let result: SourceReadResult
    switch (query?.op) {
      case 'drawings': {
        // The read's working set is a transient share of the document pool (S4.3).
        // A provider that ignores its signal keeps building after a deadline or
        // cancel settled this read: its share is handed on when the RAW provider
        // settles. The result it returned (the outgoing clone) stays charged
        // until the kernel posted it: `retain` ends the share after the sink.
        const charge = this.charge()
        let raw: Promise<unknown> | undefined, drained = false
        const observed = interruptibleStore(this.source.store(owner.sheetId), work => { raw = work; const done = () => { drained = true }; void work.then(done, done) })
        const handOff = () => { if (retain) retain(() => charge.release()); else charge.release() }
        try { result = { op: 'drawings', result: await readSheetDrawings(observed, options, this.options.profile ?? 'D', charge) } }
        finally { if (!raw || drained) handOff(); else void raw.then(handOff, handOff) }
        break
      }
      case 'sparklines': {
        const charge = this.charge()
        let raw: Promise<unknown> | undefined, drained = false
        const handOff = () => { if (retain) retain(() => charge.release()); else charge.release() }
        try {
          if (!Number.isSafeInteger(query.grantBytes) || query.grantBytes <= 0) {
            result = { op: 'sparklines', result: { sparklines: [], groups: [], diagnostics: [{ kind: 'unsupported', feature: 'sparkline-resource-limit', message: 'Sparkline transfer requires a receiver grant' }] } }
          } else {
            const work = this.source.store(owner.sheetId).readSparklines?.(options, query.grantBytes, charge, replyEnvelopeBytes)
              ?? Promise.resolve({ sparklines: [], groups: [], diagnostics: [{ kind: 'unsupported' as const, feature: 'sparkline-unavailable', message: 'This source cannot resolve sparklines' }] })
            raw = work
            void work.then(() => { drained = true }, () => { drained = true })
            result = { op: 'sparklines', result: await work }
          }
        } finally { if (!raw || drained) handOff(); else void raw.then(handOff, handOff) }
        break
      }
      case 'regionStyles': {
        const charge = this.charge()
        try {
          const payload = await store.readRegionStyles?.(options, query.grantBytes, charge) ?? {
            sheetId: owner.sheetId, stamp: store.stamp, tables: [],
            diagnostics: [{ kind: 'unsupported' as const, feature: 'table-style-read-failed', message: 'This source cannot resolve table styles.' }],
          }
          result = { op: 'regionStyles', result: payload }
        } finally { if (retain) retain(() => charge.release()); else charge.release() }
        break
      }
      case 'pivotDisplay': {
        const charge = this.charge()
        let raw: Promise<unknown> | undefined, drained = false
        const handOff = () => { if (retain) retain(() => charge.release()); else charge.release() }
        try {
          const work = store.readPivotDisplay?.(options, query.grantBytes, charge, this.options.profile ?? 'D') ?? Promise.resolve({
            sheetId: owner.sheetId, stamp: store.stamp, pivotTables: [], pivotStyles: [],
            diagnostics: [{ kind: 'unsupported' as const, feature: 'pivot-display-read-failed', message: 'This source cannot resolve pivot display metadata.' }],
          })
          raw = work
          void work.then(() => { drained = true }, () => { drained = true })
          const payload = await work
          result = { op: 'pivotDisplay', result: this.livePivotDisplay(owner.sheetId, payload) }
        } finally { if (!raw || drained) handOff(); else void raw.then(handOff, handOff) }
        break
      }
      case 'conditionalFormatting': {
        // The provider builds under the session-scoped CF account: the
        // ordinary worker pool when no main-control allocation is present
        // (shared by every preparation of this document), the document
        // allocation otherwise. A ready provider transfers a live outgoing
        // lease on that account; the session holds it through posting and
        // releases after drain, so the live result is never uncharged
        // between return and post. Without a lease (fallback or refusal
        // payloads) the session charge admits the measured payload instead.
        const charge = this.charge()
        let raw: Promise<unknown> | undefined, drained = false
        const outgoings: Array<() => void> = []
        let outgoingsReleased = false
        const releaseOutgoings = () => {
          if (outgoingsReleased) return
          outgoingsReleased = true
          for (const release of outgoings.splice(0)) {
            try { release() } catch { /* release-only path */ }
          }
        }
        const handOff = () => { if (retain) retain(() => { charge.release(); releaseOutgoings() }); else { charge.release(); releaseOutgoings() } }
        try {
          if (!Number.isSafeInteger(query.grantBytes) || query.grantBytes <= 0) {
            result = {
              op: 'conditionalFormatting',
              result: {
                sheetId: owner.sheetId, stamp: { owner: owner.docId, sheetId: owner.sheetId, workbookValueGen: owner.valueGen, cfGen: 0, viewGen: 0, structureGen: 0, clockGen: 0 },
                kind: 'unresolved', reason: 'cf-resource-limit', states: [], definitions: [], definitionsVersion: 0,
                diagnostics: [{ kind: 'resource-limit' as const, feature: 'cf-grant-required', message: 'Conditional formatting transfer requires a receiver grant' }],
              },
            }
          } else {
            // The kernel passes its measured reply envelope; the provider uses
            // the larger of that floor and its own framed wrapper bound.
            const work = store.readConditionalFormatting?.(
              { rects: query.rects, stamp: query.stamp, grantBytes: query.grantBytes },
              await this.cfAccount(),
              { signal, envelopeBytes: replyEnvelopeBytes, retainOutgoing: release => { outgoings.push(release) } },
            ) ?? Promise.resolve({
              sheetId: owner.sheetId,
              stamp: { owner: owner.docId, sheetId: owner.sheetId, workbookValueGen: owner.valueGen, cfGen: 0, viewGen: 0, structureGen: 0, clockGen: 0 },
              kind: 'unresolved' as const, reason: 'cf-unavailable',
              states: [], definitions: [], definitionsVersion: 0,
              diagnostics: [{ kind: 'unsupported' as const, feature: 'cf-unavailable', message: 'This source cannot resolve conditional formatting.' }],
            })
            raw = work
            void work.then(() => { drained = true }, () => { drained = true })
            const payload = await work
            // The outgoing walk is admitted on the shared account (grown
            // incrementally as the traversal needs workspace), not merely
            // capped: a pool at its hard limit refuses the walk itself
            // instead of allocating visited-set/stack storage first. The pool
            // charge below is skipped when a provider lease already owns the
            // bytes, so the same payload is never admitted twice.
            const cfLimits = await import('../xlsx/cf/limits')
            const account = await this.cfAccount()
            const outgoing = cfLimits.measureCfWalkedBytes(payload, account)
            if (outgoing === undefined || (outgoings.length === 0 && !charge.set(outgoing))) {
              releaseOutgoings()
              result = {
                op: 'conditionalFormatting',
                result: {
                  sheetId: owner.sheetId,
                  stamp: { owner: owner.docId, sheetId: owner.sheetId, workbookValueGen: owner.valueGen, cfGen: 0, viewGen: 0, structureGen: 0, clockGen: 0 },
                  kind: 'unresolved', reason: 'cf-resource-limit', states: [], definitions: [], definitionsVersion: 0,
                  diagnostics: [{ kind: 'resource-limit' as const, feature: 'cf-grant-required', message: 'Conditional formatting transfer exceeds the worker memory budget' }],
                },
              }
            } else result = { op: 'conditionalFormatting', result: payload }
          }
        } finally { if (!raw || drained) handOff(); else void raw.then(handOff, handOff) }
        break
      }
      case 'cell': result = { op: 'cell', read: await store.readCell(query.at, options) }; break
      case 'rows': result = { op: 'rows', page: await store.readRows(query.range, query.cursor, options) }; break
      case 'structural': result = { op: 'structural', result: await store.queryStructural(query.rect, options) }; break
      case 'complete': result = { op: 'complete', result: await store.ensureComplete(query.rect, options) }; break
      case 'overview': {
        const cap = VIEWPORT_DETAIL_LIMITS[this.options.profile ?? 'D'].overviewGroups
        const budget = WORKER_QUERY_BYTES[this.options.profile ?? 'D']
        const valid = Array.isArray(query.request?.groups) && query.request.groups.length <= cap && Number.isSafeInteger(query.request.maxGroups) && query.request.maxGroups > 0 && query.request.maxGroups <= cap
        const charge = this.charge()
        try {
          const bytes = await this.queryBytes(query.request, budget, () => { if (signal.aborted) throw new FindError('cancelled', 'Overview cancelled') })
          if (!valid || bytes > budget) result = { op: 'overview', page: failedPage(store.stamp, failure('resource-limit', `Overview is limited to ${cap} bounded groups`)) }
          else if (!charge.set(bytes + budget)) result = { op: 'overview', page: failedPage(store.stamp, failure('quota', 'Overview exceeds the worker memory budget')) }
          else result = { op: 'overview', page: await boundedQueryStore(store, budget, undefined, undefined, false, false, this.memory, this.queryYield).queryOverview(query.request, options) }
        } catch (cause) {
          if (cause instanceof FindError && cause.code === 'cancelled') return { kind: 'cancelled' }
          if (!(cause instanceof FindError) || cause.code !== 'resource-limit') throw cause
          result = { op: 'overview', page: failedPage(store.stamp, failure('resource-limit', cause.message, cause.retryable)) }
        } finally { charge.release() }
        break
      }
      case 'scan': result = { op: 'scan', page: await this.scanPage(owner, store, query, signal) }; break
      case 'layout': result = { op: 'layout', layout: this.layout(owner.sheetId) }; break
      case 'detectRange': result = { op: 'detectRange', detection: await detectRangeInStore(store, query, options) }; break
      default: result = { op: 'rows', page: failedPage(store.stamp, failure('unsupported', 'Unknown read operation')) }
    }
    if (signal.aborted) return { kind: 'cancelled' }
    if (!this.isCurrent(owner)) return { kind: 'stale' }
    return result
  }
  /** Open scan continuations (bounded by MAX_OPEN_SCANS). */
  get openScans(): number { return this.scans.size }
  /** Ends an abandoned continuation; owned by the document, not a view generation. */
  releaseScan(cursor: string): boolean {
    const scan = this.scans.get(cursor)
    if (!scan) return false
    scan.controller.abort()
    this.scans.delete(cursor)
    return true
  }
  private async scanPage(owner: CacheIdentity, store: SourceStore, query: Extract<SourceReadQuery, { op: 'scan' }>, signal: AbortSignal): Promise<Page<AuthoritativeCell>> {
    const request = { range: query.request.range, limit: Math.min(MAX_SCAN_PAGE, query.request.limit) }
    const key = JSON.stringify([owner.sheetId, store.stamp.valueGen, request.range, request.limit])
    let scan: OpenScan | undefined
    if (query.cursor !== undefined) {
      scan = this.scans.get(query.cursor)
      this.scans.delete(query.cursor)
      // A cursor belongs to its query and source generation (§4.1).
      if (!scan || scan.key !== key) {
        scan?.controller.abort()
        return failedPage(store.stamp, failure('invalid-cursor', 'Scan cursor expired; restart the scan'))
      }
    } else {
      const controller = new AbortController()
      scan = { key, sheetId: owner.sheetId, valueGen: store.stamp.valueGen, controller,
        iterator: store.scanPopulated(request, { signal: controller.signal, stamp: { ...store.stamp } })[Symbol.asyncIterator]() }
    }
    const open = scan
    // Cancelling the command abandons its scan; the client restarts from page 0.
    const abort = () => open.controller.abort()
    signal.addEventListener('abort', abort, { once: true })
    let step: IteratorResult<Page<AuthoritativeCell>>, ahead: IteratorResult<Page<AuthoritativeCell>> | undefined
    try {
      step = open.ahead ?? await open.iterator.next()
      open.ahead = undefined
      if (!step.done && step.value.completeness !== 'incomplete' && !signal.aborted) ahead = await open.iterator.next()
    } finally { signal.removeEventListener('abort', abort) }
    if (step.done) return { items: [], completeness: 'complete', stamp: store.stamp }
    const page = step.value
    if (!ahead || ahead.done || signal.aborted) { open.controller.abort(); return page }
    open.ahead = ahead
    const cursor = `scan:${this.epoch}:${++this.scanSerial}`
    this.scans.set(cursor, open)
    while (this.scans.size > MAX_OPEN_SCANS) {
      const oldest = this.scans.keys().next().value as string
      this.scans.get(oldest)!.controller.abort()
      this.scans.delete(oldest)
    }
    return { ...page, nextCursor: cursor }
  }
  /** Close: every retained entry is released through the pool ('closed'), so
   * views, prepared columns and structural handles are uncharged exactly once;
   * in-flight operations release their transient shares in their own finally. */
  async release(): Promise<void> {
    if (this.closed) return
    // Closed first: every new reservation, slot and retain is refused from here.
    this.closed = true
    this.formulaOutsidePivotsEpoch++
    this.formulaOutsidePivotsAbort?.abort()
    this.formulaOutsidePivotsAbort = undefined
    this.formulaOutsidePivotsScan = undefined
    this.releasePivotsExcept()
    this.stopSearch()
    this.projections.clear()
    // Lanes a reader still leases keep their bytes charged (pool and prepared
    // counter) until that reader's last lease ends, after the pool is closed.
    const leased = [...this.displayLanes.values()].filter(lane => lane.pins > 0)
    for (const lane of leased) lane.hold()
    // Likewise a prepared column a sort reader still leases: same bytes, moved
    // from its pool entry (released without onRelease) to a transient charge
    // that the closed pool keeps until the lease's release() returns it.
    let closingBytes = 0
    for (const key of this.preparedPins.keys()) {
      const column = this.prepared.get(key), entry = this.preparedEntries.get(key)
      if (!column || !entry) continue
      const held = this.memory.charge()
      held.take(entry)
      this.prepared.delete(key)
      this.preparedEntries.delete(key)
      this.closingPins.set(key, { bytes: column.bytes, held })
      closingBytes += column.bytes
    }
    this.memory.close()
    for (const lane of leased) lane.retire()
    this.states.clear()
    this.prepared.clear()
    this.preparedEntries.clear()
    this.preparedUse.clear()
    // What stays charged is what readers and builds still hold: leased lanes,
    // lane builds in progress and leased raw columns (preparedPins keeps their
    // lease counts), each released by its reader or build.
    this.preparedBytes = this.displayLaneBytes + closingBytes
    this.structures.clear()
    this.structureEntries.clear()
    this.structureBytes = 0
    for (const scan of this.scans.values()) scan.controller.abort()
    this.scans.clear()
    await this.source.release()
    this.sourceReleased = true
    for (const charge of this.formatDiagnosticCharges.splice(0)) charge.release()
    for (const state of [...this.parkedSearches]) this.drainSearch(state)
  }
}
function sortFailure(result: Exclude<SortResult, { kind: 'complete' }>, spec: SortSpec | null): OperationOutcome {
  switch (result.kind) {
    case 'cancelled': return { kind: 'cancelled' }
    case 'incomplete': return { kind: 'incomplete', missing: spec ? [{ r0: spec.range.r0, r1: spec.range.r1, c0: spec.range.c0, c1: spec.range.c1 }] : [] }
    case 'refused': return { kind: 'refused', refusal: result.refusal }
    case 'error':
      if (result.error.code === 'cancelled') return { kind: 'cancelled' }
      // The kernel's stamp check: the source owner moved mid-sort.
      if (result.error.code === 'stale-source') return { kind: 'stale' }
      return { kind: 'error', error: result.error }
    case 'resource-limit': return { kind: 'quota', requiredBytes: result.requiredBytes, limitBytes: result.limitBytes }
  }
}

/** S10.2: the range detectors run against the worker's own store (no strip
 * pages cross the worker boundary). The structural snapshot is taken from the
 * same store and stamp the detection reads; ownership is checked by the caller. */
async function detectRangeInStore(store: SourceStore, query: Extract<SourceReadQuery, { op: 'detectRange' }>, options: { signal: AbortSignal; stamp: SourceStamp }): Promise<RangeDetection> {
  const structure = new StructuralIndex(await store.queryStructural(FULL_SHEET, options))
  const detect = query.kind === 'sort' ? admitSortRange : detectOperationRange
  return detect({ store, structure, selection: query.selection, options, override: query.override ?? null })
}
