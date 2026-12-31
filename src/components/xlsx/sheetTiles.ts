import type { CanvasColors } from '../canvasColors'
/**
 * Base-tile painter for the interactive sheet viewport (plan S5.2, spec §§11.1,
 * 11.3, 12.4). Base tiles are 512×512 device-pixel Canvas2D surfaces keyed by
 * the complete cache owner plus zoom/DPR/backend/grid cell and retained in the
 * bitmap pool through TileCache. Presenting a frame draws cached tiles into the
 * pane surface; only a missing tile calls renderSheetViewport. Overlays
 * (selection, search) live on their own surface, so moving them never reaches
 * this module; the watermark is stamped into the pane after the tiles.
 */
import type { XlsxSheet } from '../../xlsx/types'
import { frozenViewportSize, paneRegions, type FrozenExtent } from '../../xlsx/view/frozenPanes'
import { TILE_CANVAS_BYTES, shapeCacheBytes } from '../../xlsx/view/mainLedger'
import type { CacheIdentity, LogicalCellBox, LogicalViewport, ProfileId } from '../../xlsx/view/contracts'
import type { RenderSheetAssets } from '../../xlsx/render'
import type { TextShaper } from '../../core/shaping/types'
import type { SparklineViewState } from '../../xlsx/view/renderViewport'
import { renderSheetViewport } from '../../xlsx/view/renderViewport'
import { drawnIn, drawnKey } from '../../drawing/drawnText'
import { paintNoticeText, VIEWPORT_WORDS, type ViewportWords } from '../../xlsx/view/viewportWords'
import { paintWatermark, type ResolvedWatermark } from '../../core/watermark'
import type { StreamTileSource } from './streamTiles'
import { LayoutAdmissionError, type CellLayoutHost, type LayoutAdmission, type LayoutCache } from '../../xlsx/view/textLayout'
import { emptyWork, frameBudgetFor, planViewport, type FrameBudget, type MergeQueryCache, type SheetGeometryResult, type ViewportPlan } from '../../xlsx/view/viewport'
import {
  BITMAP_BUDGETS, bitmapPoolPlan, MemoryPool, RGBA_BYTES, TILE_DEVICE_PX, TILE_PREFETCH_RING, TileCache,
  prefetchTiles, tileLogicalBox, tileRangeFor, type TileIndexRange, type TileKey, type TileSurface,
} from '../../xlsx/view/tileCache'

export const TILE_BACKEND = 'canvas2d'
export interface CanvasTile extends TileSurface {
  readonly canvas: HTMLCanvasElement
  close(): void
  /** Detail work the tile embodies, charged whenever it is presented. */
  cost?: { records: number; gridlines: number; resourceNotice?: string }
  /** The "zoom in" notice painted on it: a tile that shows an older one is painted again. */
  coarseNotice?: string
  /** The interface text in its drawings, and how it read when painted. */
  drawn?: { said: ReturnType<typeof drawnIn>; key: string }
}
export interface SheetFrame {
  paletteKey: string
  colors?: Pick<CanvasColors, 'pending' | 'pending-text' | 'freeze'>
  /** Painted notices in the reader's language; absent, they are in English. A server's tiles carry none. */
  words?: ViewportWords
  /** A prepared (worker) plan for a tile; undefined plans it on the main thread. */
  plan?: (window: LogicalViewport, visible: boolean) => ViewportPlan | undefined
  sheet: XlsxSheet
  geometry: SheetGeometryResult
  /** Live view geometry keyed by canonical case-folded sheet name. */
  sparklineViews?: ReadonlyMap<string, SparklineViewState>
  identity: CacheIdentity
  /** Float64 logical origin of the pane. */
  origin: { x: number; y: number }
  /** Pane size in viewport CSS px. */
  viewport: { width: number; height: number }
  zoom: number
  dpr: number
  extent: { width: number; height: number }
  /** Base-only paint while CF recomputes; never retain it as a completed tile. */
  cfPending?: boolean
  cfCoverage?: (box: LogicalCellBox) => boolean
  assets?: RenderSheetAssets
  layoutCache: LayoutCache
  /** Repaint memory admitted per record at construction (spec §§5.6, 12.4). */
  layoutAdmission?: LayoutAdmission
  /** Shared admitted measurement host for record layout. */
  layoutHost?: CellLayoutHost
  /** The shaper `layoutHost` measures with: shaped cell text is painted by it. */
  shaper?: TextShaper
  merges: MergeQueryCache
  /** Stamped into the pane bitmap after the tiles (tiles stay mark-free and
   * cacheable), so it travels with the presented pixels like the page path. */
  watermark?: ResolvedWatermark
  /** Worker-backed sheets (S5.4): logical boxes inside `box` whose records are
   * still loading. They paint a pending tone, never an asserted blank, and a
   * tile holding any is presented but not cached (it repaints once they land). */
  pending?: (box: LogicalCellBox, visible: boolean) => readonly LogicalCellBox[]
  /** Worker layout/merge generation of the geometry (tiles of an older one are dropped by the viewer). */
  structureGen?: number
  /** Pinned frozen strips (ScrollWindow.frozen): drawn from the same tiles with a zero origin on their axis. */
  frozen?: FrozenExtent
  /** Stage 4a (S4 §6.5): a streamed sheet. Its tiles come from the server: a missing tile is requested and painted
   * with the pending fill (never cached), an arrived one is cached under the same key, `renderSheetViewport` is never
   * called and the watermark is never stamped (the server composites the visible mark into each tile). */
  stream?: StreamTileSource
}
export interface SheetTileStats {
  /** renderSheetViewport calls: the only base-cell painting. */
  basePaints: number
  tileHits: number
  prefetched: number
  /** Tiles the bitmap pool refused (painted once, then closed). */
  refused: number
  /** Logical viewports requested by the latest frame (bounded by its tile count). */
  lastRequests: LogicalViewport[]
  /** Peak accounted bitmap bytes: retained tiles + pane surfaces + one in-flight tile. */
  peakBitmapBytes: number
  /** Detail records/gridline instances presented by the latest frame and by the
   * latest prefetch batch; each stays within the §11.1 per-frame caps. */
  frameRecords: number
  frameGridlines: number
  prefetchRecords: number
  /** Largest record count any single tile has built (§11.1 per-tile cap). */
  maxTileRecords: number
  /** Visible tiles of the latest frame that showed pending (loading) records. */
  pendingTiles: number
}
export const TILE_BYTES = TILE_DEVICE_PX * TILE_DEVICE_PX * RGBA_BYTES

/** Device scales tried, highest first, when the native DPR does not fit (§12.4). */
const DEVICE_SCALE_STEPS = [3, 2.5, 2, 1.5, 1.25, 1, 0.75, 0.5]
/** Pane surface bytes (base + overlay) at a device scale. */
export function paneSurfaceBytes(viewport: { width: number; height: number }, dpr: number): number {
  return bitmapPoolPlan({ cssWidth: viewport.width, cssHeight: viewport.height, dpr }).overlayBytes * 2
}
/**
 * Admission BEFORE any backing store is sized (§12.4): the largest device scale
 * not above `dpr` whose two pane surfaces, base tiles with a one-tile ring and
 * one in-flight replacement row/column fit the profile's bitmap budget (less any
 * `reservedBytes` already held); null when
 * none fits (the caller shows a resource outcome instead of allocating).
 */
export function admitDeviceScale(viewport: { width: number; height: number }, dpr: number, profile: ProfileId, reservedBytes = 0): number | null {
  // `reservedBytes`: other live bitmap stores of the viewer (print units).
  const budget = BITMAP_BUDGETS[profile] - reservedBytes
  for (const scale of [dpr, ...DEVICE_SCALE_STEPS.filter(step => step < dpr)]) {
    let plan
    try { plan = bitmapPoolPlan({ cssWidth: viewport.width, cssHeight: viewport.height, dpr: scale }) } catch { continue }
    if (plan.overlayBytes * 2 + plan.baseBytes + plan.replacementBytes <= budget) return scale
  }
  return null
}

export function createCanvasTile(): CanvasTile {
  const canvas = globalThis.document.createElement('canvas')
  // Detached tiles inherit no language, and Chrome resolves generic and
  // fallback faces per language: carry the page's, as attached canvases do.
  const lang = globalThis.document.documentElement?.getAttribute('lang')
  if (lang) canvas.setAttribute('lang', lang)
  canvas.width = TILE_DEVICE_PX
  canvas.height = TILE_DEVICE_PX
  return {
    canvas,
    get width() { return canvas.width },
    get height() { return canvas.height },
    // Releasing the backing store is the Canvas2D equivalent of ImageBitmap.close.
    close() { canvas.width = 0; canvas.height = 0 },
  }
}

/** A resumable prefetch batch (see SheetTileRenderer.prefetchSlice). */
export interface PrefetchBatch { readonly frame: SheetFrame; readonly budget: FrameBudget; painted: number; records: number; done: boolean }

/** Excel's freeze divider: a dark hairline along each pinned edge. */
function paintFreezeLines(target: CanvasRenderingContext2D, frame: SheetFrame): void {
  const size = frozenViewportSize(frame.frozen, frame.zoom)
  target.save()
  target.setTransform(1, 0, 0, 1, 0, 0)
  target.fillStyle = frame.colors?.freeze ?? '#5F6368'
  const w = Math.max(1, Math.round(frame.dpr))
  // On the boundary, inside the scrolling body: frozen-strip pixels (glyphs of a
  // title in row 1, say) are never painted over.
  if (size.x > 0) target.fillRect(Math.round(size.x * frame.dpr), 0, w, target.canvas.height)
  if (size.y > 0) target.fillRect(0, Math.round(size.y * frame.dpr), target.canvas.width, w)
  target.restore()
}

export class SheetTileRenderer {
  readonly stats: SheetTileStats = { basePaints: 0, tileHits: 0, prefetched: 0, refused: 0, lastRequests: [], peakBitmapBytes: 0, frameRecords: 0, frameGridlines: 0, prefetchRecords: 0, maxTileRecords: 0, pendingTiles: 0 }
  readonly budgetBytes: number
  readonly cache: TileCache
  private readonly pool: MemoryPool

  /** `surfaceBytes`: the pane and overlay surfaces, charged before any tile. */
  constructor(readonly profile: ProfileId, readonly surfaceBytes: number, private readonly createTile: () => CanvasTile = createCanvasTile) {
    this.budgetBytes = BITMAP_BUDGETS[profile]
    // One in-flight tile is held outside the pool while it paints.
    const limitBytes = this.budgetBytes - surfaceBytes - TILE_BYTES
    if (!(limitBytes >= TILE_BYTES)) throw new RangeError('Viewport surfaces exceed the bitmap budget')
    this.pool = new MemoryPool({ limitBytes })
    this.cache = new TileCache(this.pool)
  }

  bitmapBytes(): number { return this.cache.stats().bytes + this.surfaceBytes }

  /** Tiles intersecting the pane (and the prefetch ring around them). */
  ranges(frame: SheetFrame): { visible: TileIndexRange; ring: TileIndexRange } {
    const input = { origin: frame.origin, viewport: frame.viewport, zoom: frame.zoom, dpr: frame.dpr, extent: frame.extent }
    return { visible: tileRangeFor(input), ring: tileRangeFor(input, TILE_PREFETCH_RING) }
  }

  /** Paint the pane from tiles. `target` is the device-pixel pane surface; it is
   * repainted only here, so overlay changes never touch it. Returns the device
   * pixel snap applied (the overlay applies the same bias). */
  present(target: CanvasRenderingContext2D, frame: SheetFrame): { bias: { x: number; y: number }; resourceNotice?: string } {
    const scale = frame.zoom * frame.dpr
    const px = Math.round(frame.origin.x * scale), py = Math.round(frame.origin.y * scale)
    const regions = paneRegions(frame.frozen, frame.origin, frame.zoom, frame.viewport)
    const pinned = regions.length > 1
    this.stats.lastRequests = []
    this.stats.pendingTiles = 0
    const budget = frameBudgetFor(this.profile)
    let records = 0, gridlines = 0, resourceNotice: string | undefined
    target.save()
    try {
      target.setTransform(1, 0, 0, 1, 0, 0)
      target.fillStyle = '#ffffff'
      target.fillRect(0, 0, target.canvas.width, target.canvas.height)
      // Frozen panes: each region (body first, then the pinned strips over it)
      // draws the same cached tiles with its own effective origin, clipped.
      // Each tile is obtained (admitted, painted, charged) once per frame and
      // drawn through every region clip that shows it before the next tile is
      // obtained, so at most one transient (unretained) surface is live and no
      // surface is used after the cache evicts it.
      const clipOf = (region: typeof regions[number]) => {
        const x0 = Math.round(region.clip.x * frame.dpr), y0 = Math.round(region.clip.y * frame.dpr)
        return { x0, y0, w: Math.round((region.clip.x + region.clip.width) * frame.dpr) - x0, h: Math.round((region.clip.y + region.clip.height) * frame.dpr) - y0 }
      }
      const plan = regions.map(region => ({
        region, clip: pinned ? clipOf(region) : undefined,
        rx: pinned ? Math.round(region.origin.x * scale) : px, ry: pinned ? Math.round(region.origin.y * scale) : py,
        visible: pinned
          ? tileRangeFor({ origin: { x: region.origin.x + region.clip.x / frame.zoom, y: region.origin.y + region.clip.y / frame.zoom }, viewport: { width: region.clip.width, height: region.clip.height }, zoom: frame.zoom, dpr: frame.dpr, extent: frame.extent })
          : this.ranges(frame).visible,
      }))
      const order: Array<{ col: number; row: number }> = [], seen = new Set<string>()
      if (frame.stream) {
        // Everything another frame asked for and this one no longer shows (or rings) is dropped or cancelled first.
        // Frozen strips: the hull of every region's tiles (a predicate, never enumerated).
        const ring = this.ranges(frame).ring
        const hull = plan.reduce((h, { visible: v }) => ({ c0: Math.min(h.c0, v.c0), c1: Math.max(h.c1, v.c1), r0: Math.min(h.r0, v.r0), r1: Math.max(h.r1, v.r1) }), plan[0]!.visible)
        frame.stream.retain(hull, { c0: Math.min(hull.c0, ring.c0), c1: Math.max(hull.c1, ring.c1), r0: Math.min(hull.r0, ring.r0), r1: Math.max(hull.r1, ring.r1) })
      }
      for (const { visible } of plan) for (let row = visible.r0; row <= visible.r1; row++) for (let col = visible.c0; col <= visible.c1; col++) {
        const id = `${col},${row}`
        if (!seen.has(id)) { seen.add(id); order.push({ col, row }) }
      }
      for (const { col, row } of order) {
        const tile = this.tile(frame, col, row, true, budget)
        const surface = tile.surface
        resourceNotice ??= surface?.cost?.resourceNotice ?? tile.notice
        records += surface?.cost?.records ?? 0
        gridlines += surface?.cost?.gridlines ?? 0
        for (const { visible, clip, rx, ry } of plan) {
          if (col < visible.c0 || col > visible.c1 || row < visible.r0 || row > visible.r1) continue
          if (clip) { target.save(); target.beginPath(); target.rect(clip.x0, clip.y0, clip.w, clip.h); target.clip() }
          // Float64 global device offsets minus the snapped origin: small integers.
          if (surface) target.drawImage(surface.canvas, col * TILE_DEVICE_PX - rx, row * TILE_DEVICE_PX - ry)
          else {
            target.fillStyle = frame.colors?.pending ?? PENDING_FILL
            target.fillRect(col * TILE_DEVICE_PX - rx, row * TILE_DEVICE_PX - ry, TILE_DEVICE_PX, TILE_DEVICE_PX)
            // A stream tile on its way is pending, not refused: no resource notice.
            if (!tile.pending) resourceNotice ??= TILE_REFUSED
          }
          if (clip) target.restore()
        }
        if (!tile.retained) surface?.close()
      }
      if (pinned) paintFreezeLines(target, frame)
      // A stream's tiles carry the server's visible mark: the client never stamps its own (parent §8.3).
      if (frame.watermark && !frame.stream) {
        target.setTransform(frame.dpr, 0, 0, frame.dpr, 0, 0)
        paintWatermark(target, { widthPx: frame.viewport.width, heightPx: frame.viewport.height }, frame.watermark)
      }
    } finally { target.restore() }
    // Measured from the tiles' own work, independent of the budget bookkeeping.
    this.stats.frameRecords = records
    this.stats.frameGridlines = gridlines
    // Drop tiles of an older owner/zoom/DPR only after the new frame is up, so the
    // last committed frame stays presented while the replacement paints (§10.1).
    this.cache.invalidate(key => !sameIdentity(key.identity, frame.identity) || key.zoom !== frame.zoom || key.dpr !== frame.dpr || key.paletteKey !== frame.paletteKey)
    return { bias: { x: (frame.origin.x * scale - px) / frame.dpr, y: (frame.origin.y * scale - py) / frame.dpr }, ...(resourceNotice ? { resourceNotice } : {}) }
  }

  /** Paint up to `limit` missing ring tiles (bounded adjacent prefetch). */
  prefetch(frame: SheetFrame, limit = Number.POSITIVE_INFINITY): number {
    const batch = this.beginPrefetch(frame)
    this.prefetchSlice(batch, () => false, limit)
    return batch.painted
  }
  /** Prefetch is its own bounded batch with its own per-frame budget; a batch
   * may be painted in slices (S10.2) and keeps that ONE budget across them. */
  beginPrefetch(frame: SheetFrame): PrefetchBatch {
    return { frame, budget: frameBudgetFor(this.profile), painted: 0, records: 0, done: false }
  }
  /** Paints ring tiles in order until the batch ends or `shouldYield` asks to
   * pause (checked only after a tile painted in this slice, so every slice
   * progresses). Returns true once the batch is done. */
  prefetchSlice(batch: PrefetchBatch, shouldYield: () => boolean, limit = Number.POSITIVE_INFINITY): boolean {
    if (batch.done) return true
    const { frame } = batch
    const { visible, ring } = this.ranges(frame)
    let paintedNow = 0
    for (const { col, row } of prefetchTiles(visible, ring)) {
      if (batch.painted >= limit) break
      if (this.cache.get(this.key(frame, col, row))) continue
      if (paintedNow > 0 && shouldYield()) { this.stats.prefetchRecords = batch.records; return false }
      const tile = this.tile(frame, col, row, false, batch.budget)
      // A stream ring tile is requested (or an arrived one cached), never painted: every missing one is asked for.
      if (frame.stream) { if (tile.retained) { batch.painted++; this.stats.prefetched++ } else tile.surface?.close(); continue }
      if (!tile.surface) break // not admitted: prefetch stops for this batch
      batch.records += tile.surface.cost?.records ?? 0
      paintedNow++
      if (!tile.retained) { tile.surface.close(); break }
      batch.painted++
      this.stats.prefetched++
    }
    batch.done = true
    this.stats.prefetchRecords = batch.records
    return true
  }

  dispose(): void { this.cache.dispose() }
  private shapeBytes = 0
  /** S10.2 main ledger: main-heap memory a retained tile canvas holds outside
   * its bitmap: the canvas element and its 2D context (TILE_CANVAS_BYTES) plus
   * the browser's text-shaping cache for what it drew (see SHAPE_ENTRY_BYTES);
   * released when the tile is closed. */
  textCacheBytes(): number { return this.shapeBytes }

  private key(frame: SheetFrame, col: number, row: number): TileKey {
    return { identity: frame.identity, paletteKey: frame.paletteKey, backend: TILE_BACKEND, zoom: frame.zoom, dpr: frame.dpr, col, row }
  }

  private tile(frame: SheetFrame, col: number, row: number, visible: boolean, budget: FrameBudget): { surface: CanvasTile | null; retained: boolean; notice?: string; pending?: boolean } {
    const key = this.key(frame, col, row)
    if (frame.stream) return this.streamTile(frame.stream, key, visible)
    const cached = this.cache.get(key) as CanvasTile | undefined
    const cost = cached?.cost, coarseNotice = (frame.words ?? VIEWPORT_WORDS).coarse
    // A cached tile counts its detail work against this frame; one that no longer
    // fits is repainted against what is left (coarse past the budget).
    if (cached && cost && (cached.coarseNotice === undefined || cached.coarseNotice === coarseNotice) && (!cached.drawn || cached.drawn.key === drawnKey(cached.drawn.said, frame.words?.drawn)) && cost.records <= budget.records && cost.gridlines <= budget.gridlines) {
      budget.records -= cost.records
      budget.gridlines -= cost.gridlines
      if (visible) this.stats.tileHits++
      return { surface: cached, retained: true }
    }
    // A new tile's canvas/context (main heap, outside its bitmap) is admitted
    // before it exists; refused, the caller paints the area as a resource notice.
    const admission = frame.layoutAdmission
    if (admission && !admission.admit(TILE_CANVAS_BYTES)) {
      // The planner's own resource diagnosis (no canvas needed) keeps its
      // precedence over the generic notice.
      const box = tileLogicalBox(col, row, frame.zoom, frame.dpr)
      const plan = frame.plan?.({ box, zoom: frame.zoom, deviceScale: frame.dpr }, visible) ?? planViewport(frame.geometry, { box, zoom: frame.zoom, deviceScale: frame.dpr }, this.profile, { merges: frame.merges })
      return { surface: null, retained: false, notice: plan.diagnostics.find(d => d.code === 'overflow-memory')?.message ?? TILE_REFUSED }
    }
    let nativeHeld = admission ? TILE_CANVAS_BYTES : 0
    const surface = this.createTile()
    if (admission) {
      // Until the tile is retained (then the canvas-text charge owns it) or
      // closed, its admitted context/shaping bytes stay held.
      const close = surface.close.bind(surface)
      surface.close = () => { if (nativeHeld) { admission.release(nativeHeld); nativeHeld = 0 } close() }
    }
    this.stats.peakBitmapBytes = Math.max(this.stats.peakBitmapBytes, this.bitmapBytes() + TILE_BYTES)
    const ctx = surface.canvas.getContext('2d')
    const box = tileLogicalBox(col, row, frame.zoom, frame.dpr)
    const viewport: LogicalViewport = { box, zoom: frame.zoom, deviceScale: frame.dpr }
    if (visible) this.stats.lastRequests.push(viewport)
    const full = budget.records >= frameBudgetFor(this.profile).records && budget.gridlines >= frameBudgetFor(this.profile).gridlines
    let kind: string = 'pending', coarsePainted = false
    let work: NonNullable<CanvasTile['cost']> = { records: 0, gridlines: 0 }
    // Distinct texts this tile's context shapes: the browser keeps each one
    // (per font) while the canvas lives, outside the bitmap.
    const shaped = ctx ? countShapedTexts(ctx, admission ? bytes => { if (!admission.admit(bytes)) throw new LayoutAdmissionError(); nativeHeld += bytes } : undefined, frame.colors) : null
    // Row reads are asked for before any worker plan: both spend one frame
    // page budget, and the row cache's reads also make the cells known for
    // the accessible grid. Asked even for a tile that ends up pending: a
    // worker plan with unresolved cells still needs its rows, or it never
    // resolves.
    const pending = frame.pending?.(box, visible) ?? []
    if (ctx) {
      const scale = frame.zoom * frame.dpr
      ctx.setTransform(scale, 0, 0, scale, 0, 0)
      this.stats.basePaints++
      let plan = frame.plan?.(viewport, visible)
      if (plan?.kind === 'detail') {
        plan = { ...plan, work: { ...plan.work } }
        if (plan.work.records > budget.records || plan.work.gridlines > budget.gridlines) {
          plan = { kind: 'coarse', diagnostics: [], groups: [{ groupId: 'frame-budget', bounds: box, slots: { start: 0, end: 0 }, cols: { c0: 0, c1: 0 } }], extent: frame.extent, work: { ...plan.work, records: 0, gridlines: 0 } }
        } else { budget.records -= plan.work.records; budget.gridlines -= plan.work.gridlines }
      }
      let result!: ReturnType<typeof renderSheetViewport>
      try {
        const said = drawnIn(frame.words?.drawn, () => { result = renderSheetViewport(frame.sheet, ctx, frame.geometry, viewport, frame.assets, {
          sparklineViews: frame.sparklineViews,
          colors: frame.colors, ...(frame.words ? { words: frame.words } : {}), preparedPlan: plan, profile: this.profile, owner: frame.identity, cache: frame.layoutCache, merges: frame.merges, frameBudget: budget,
          ...(admission ? { layoutAdmission: admission } : {}), ...(frame.layoutHost ? { layoutHost: frame.layoutHost } : {}), ...(frame.shaper ? { shaper: frame.shaper } : {}),
        }) })
        if (said.length) surface.drawn = { said, key: drawnKey(said, frame.words?.drawn) }
      } catch (error) {
        // Text shaping on this tile's context was not admitted: the declared
        // coarse resource outcome (no further text is shaped for it).
        if (!(error instanceof LayoutAdmissionError) || !shaped) throw error
        shaped.paintNotice(error.message, frame.words)
        result = { kind: 'coarse', diagnostics: [{ code: 'layout-memory', message: error.message }], records: [], coarse: [], work: emptyWork() }
      }
      kind = result.pending ? 'pending' : result.kind
      coarsePainted = result.coarse.length > 0
      const resource = result.diagnostics.find(d => d.code === 'overflow-memory' || d.code === 'layout-memory')
      if (resource) work.resourceNotice = resource.message
      if (result.kind === 'detail') work = { ...work, records: result.work.records, gridlines: result.work.gridlines }
      this.stats.maxTileRecords = Math.max(this.stats.maxTileRecords, work.records)
    }
    surface.cost = work
    if (coarsePainted) surface.coarseNotice = coarseNotice
    if (kind === 'pending' || kind === 'diagnostic') { if (visible) this.stats.pendingTiles++; return { surface, retained: false } }
    if (pending.length) {
      if (visible) this.stats.pendingTiles++
      if (ctx) { try { paintPending(ctx, box, pending, frame.colors, frame.words) } catch (error) { if (!(error instanceof LayoutAdmissionError)) throw error } }
      return { surface, retained: false }
    }
    if (work.resourceNotice || frame.cfPending || (frame.cfCoverage && !frame.cfCoverage(box))) return { surface, retained: false }
    // A tile made coarse only because earlier tiles spent the frame budget is not
    // the tile's own content: present it, but never cache it.
    if (kind === 'coarse' && !full) return { surface, retained: false }
    const retained = this.cache.put(key, surface)
    if (!retained) this.stats.refused++
    else {
      const bytes = TILE_CANVAS_BYTES + (shaped?.bytes ?? 0)
      // Ownership moves from the paint hold to the canvas-text charge
      // (released first, so the ledger never counts it twice).
      if (admission) { admission.release(nativeHeld); nativeHeld = 0; admission.nativeChanged?.(bytes) }
      this.shapeBytes += bytes
      const close = surface.close.bind(surface)
      let open = true
      surface.close = () => { if (open) { open = false; this.shapeBytes -= bytes; admission?.nativeChanged?.(-bytes) } close() }
    }
    return { surface, retained }
  }

  /** A stream frame's tile (S4 §6.5): cached, else arrived (cached now under the same key), else requested and pending
   * (never cached, never painted locally). */
  private streamTile(stream: StreamTileSource, key: TileKey, visible: boolean): { surface: CanvasTile | null; retained: boolean; pending?: boolean } {
    const cached = this.cache.get(key) as CanvasTile | undefined
    if (cached) { if (visible) this.stats.tileHits++; return { surface: cached, retained: true } }
    const arrived = stream.take(key)
    if (arrived) {
      const retained = this.cache.put(key, arrived)
      if (!retained) this.stats.refused++
      if (visible) this.stats.tileHits++
      return { surface: arrived, retained }
    }
    stream.request(key, visible)
    if (visible) this.stats.pendingTiles++
    return { surface: null, retained: false, pending: true }
  }
}

/** Counts, per font, the distinct (direction, text) entries a context draws or
 * measures from now on (the browser keeps one shaping cache per font a context
 * used, keyed by text and direction), as estimated shaping bytes. */
function countShapedTexts(ctx: CanvasRenderingContext2D, admit?: (bytes: number) => void, colors?: CanvasColors): { readonly bytes: number; paintNotice(message: string, words?: ViewportWords): void } {
  const fonts = new Map<string, { seen: Set<string>; units: number }>()
  const out = { bytes: 0 }
  // Each new (font, direction, text) is admitted BEFORE the browser shapes it
  // (O(1)); a refusal throws before drawing or measuring.
  const note = (text: string) => {
    let font = fonts.get(ctx.font)
    if (!font) fonts.set(ctx.font, font = { seen: new Set(), units: 0 })
    const key = `${ctx.direction}\u0000${text}`
    if (font.seen.has(key)) return
    const grown = shapeCacheBytes(font.seen.size + 1, font.units + text.length) - shapeCacheBytes(font.seen.size, font.units)
    admit?.(grown)
    font.seen.add(key)
    font.units += text.length
    out.bytes += grown
  }
  const fillText = ctx.fillText.bind(ctx), measureText = ctx.measureText.bind(ctx)
  ctx.fillText = (text: string, x: number, y: number, maxWidth?: number) => { note(text); if (maxWidth === undefined) fillText(text, x, y); else fillText(text, x, y, maxWidth) }
  ctx.measureText = (text: string) => { note(text); return measureText(text) }
  return Object.assign(out, {
    /** The coarse resource outcome: the pending tone, plus the notice label
     * only if its own shaping is admitted (the viewer status always carries the
     * notice, so a tone-only tile is still a declared state). */
    paintNotice(message: string, words?: ViewportWords) {
      const text = (words ?? VIEWPORT_WORDS).memory(message)
      ctx.save()
      try {
        ctx.setTransform(1, 0, 0, 1, 0, 0)
        ctx.fillStyle = colors?.pending ?? PENDING_FILL
        ctx.fillRect(0, 0, ctx.canvas.width, ctx.canvas.height)
        ctx.fillStyle = colors?.['pending-text'] ?? '#666666'
        ctx.font = '12px sans-serif'
        let admitted = true
        try { note(text) } catch (error) { if (!(error instanceof LayoutAdmissionError)) throw error; admitted = false }
        if (admitted) { if (words) fillText(text, 8, 20, ctx.canvas.width - 16); else fillText(text, 8, 20) }
      } finally { ctx.restore() }
    },
  })
}

/** Unknown records are loading, never blank (spec §§4.1, 10.4): a neutral tone
 * and one notice. ctx carries the tile's logical scale; boxes are logical. */
const PENDING_FILL = '#eceff3'
const TILE_REFUSED = 'Not enough memory to lay out this text; zoom in or close other views.'
function paintPending(ctx: CanvasRenderingContext2D, box: LogicalCellBox, pending: readonly LogicalCellBox[], colors?: CanvasColors, words?: ViewportWords): void {
  ctx.save()
  try {
    ctx.fillStyle = colors?.pending ?? PENDING_FILL
    for (const rect of pending) {
      const top = Math.max(rect.y, box.y), bottom = Math.min(rect.y + rect.height, box.y + box.height)
      if (bottom > top) ctx.fillRect(0, top - box.y, box.width, bottom - top)
    }
    const first = pending[0]
    ctx.fillStyle = colors?.['pending-text'] ?? '#666666'
    ctx.font = '12px sans-serif'
    ctx.textBaseline = 'alphabetic'
    paintNoticeText(ctx, (words ?? VIEWPORT_WORDS).loading, 8, Math.max(0, first.y - box.y) + 16, box.width, words !== undefined)
  } finally { ctx.restore() }
}

function sameIdentity(a: CacheIdentity, b: CacheIdentity): boolean {
  return a.docId === b.docId && a.sheetId === b.sheetId && a.valueGen === b.valueGen && a.fontGen === b.fontGen && a.viewGen === b.viewGen
}
