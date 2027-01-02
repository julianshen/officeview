/**
 * §8.3 `RemoteOfficeDoc`: the provider a remote `<OfficeDoc>` paints from.
 * Replay is 1:1 at a scale bucket; zoom re-requests. Text services (Stage 3a)
 * are server-answered: the client never indexes text. A service the manifest
 * does not offer rejects locally with `text-unavailable`, announced once.
 */
import { canvasBackend, type CanvasBackend, type CanvasLike } from '../../core/canvas-backend'
import type { HighlightRect } from '../../core/overlay'
import type { Manifest } from '../manifest'
import { rasterMime } from '../raster'
import { replayUnit } from '../replay'
import { StreamSessionError } from './errors'
import type { PrintedPage } from './print-wire'
import type { MediaDelivery, MediaRoom, MediaShowAnswer, NotesLease, PrintOptions, ShowMotion, ShowReply, ShowRequestOptions, StreamNotice, UnitLease, UnitPayload } from './session'
import type { SheetFindAnswer, SheetFindHit, SheetFitRequest, SheetOrder, SheetResizeRequest, SheetViewChange, StreamSheetLayout, ValuesPage, WireDetection, WireFilterSpec, WireSelection, WireSortSpec } from '../sheet-wire'
import type { DecodedTile, TilesRequest, TilesResult } from './sheet-channel'
import type { RemoteRange, TextMessage, TextRequest, ValuesRequest } from './text-wire'
import type { UnitBudgetView } from './unit-budget'

export type { RemoteRange } from './text-wire'
export type { PrintedPage } from './print-wire'
export type { PrintOptions } from './session'

export interface SessionLike {
  readonly manifest: Manifest
  /** `onSend` (R16): called once per server-charged send of the request. */
  unit(index: number, bucket: number, signal?: AbortSignal, onSend?: () => void): Promise<UnitLease>
  /** One text request; resolves on the op's terminal message (see StreamSession.text). */
  text(request: TextRequest, on: (m: TextMessage) => void, signal?: AbortSignal): Promise<void>
  /** One checked print job (see StreamSession.print); absent ⇒ print is unavailable. */
  print?(from: number, to: number, opts: PrintOptions): Promise<PrintedPage[]>
  /** One checked notes image (see StreamSession.notes); absent ⇒ notes are unavailable. */
  notes?(unit: number, scale: 1 | 2, signal?: AbortSignal): Promise<NotesLease>
  /** Piece 4 (D1): one slide bundle, keyframe track or Morph pair (see StreamSession.showPlan); absent ⇒ no animated playback.
   * `o.workspace` is charged the retained payloads; `o.onSend` (R16) is called once per server-charged send. */
  showPlan?(unit: number, scale: 1 | 2, motion: ShowMotion, signal: AbortSignal, o: ShowRequestOptions): Promise<ShowReply>
  showTrack?(unit: number, step: number, scale: 1 | 2, motion: ShowMotion, signal: AbortSignal, o: ShowRequestOptions): Promise<ShowReply>
  showMorph?(from: number, to: number, fromStep: number, scale: 1 | 2, motion: ShowMotion, signal: AbortSignal, o: ShowRequestOptions): Promise<ShowReply>
  /** Piece 5 (D1, D12; see StreamSession.mediaShow and friends); absent ⇒ no media in streamed shows. */
  mediaShow?(unit: number): Promise<MediaShowAnswer>
  mediaCursor?(unit: number): void
  mediaRequest?(mediaId: string, signal: AbortSignal, room: MediaRoom, unit?: number): Promise<MediaDelivery>
  mediaEnd?(): void
  close(): void
  readonly ended?: Promise<StreamSessionError | undefined>
  /** Calls `cb` after a resume has replaced `manifest`; returns the unsubscribe. */
  onManifestChange?(cb: () => void): () => void
  /** True once the session has ended (a synchronous barrier; `ended` settles later). */
  isEnded?(): boolean
  /** R28: the session's unit send budget. */
  readonly unitBudget?: UnitBudgetView
  /** Stage 4a (see StreamSession.sheetLayout / tiles); absent ⇒ no tiles mode. */
  sheetLayout?(sheetId: string, signal?: AbortSignal): Promise<StreamSheetLayout>
  tiles?(req: TilesRequest, onTile: (t: DecodedTile) => void, signal?: AbortSignal): Promise<TilesResult>
}

/** Stage 4a (S4 §6.11): a tiles-mode XLSX session's sheets: the visible sheets in tab order, and the tile protocol. */
export interface RemoteSheets {
  readonly list: ReadonlyArray<{ sheetId: string; name: string }>
  layout(sheetId: string, signal?: AbortSignal): Promise<StreamSheetLayout>
  tiles(req: TilesRequest, onTile: (t: DecodedTile) => void, signal?: AbortSignal): Promise<TilesResult>
  /** Stage 4b (P1): present iff `manifest.sheetView === 1`. */
  readonly view?: RemoteSheetOps
  /** Stage 4c (P1): present iff `manifest.sheetSort === 1`. */
  readonly sortOps?: RemoteSortOps
}

/**
 * Stage 4c (S4 §6.6; P4–P8, P13): a `sheetSort` session's sort ops, every answer checked against its request. A sort or
 * filter resolves with the `sheet-order` its commit answered (the whole order and mask of the sheet's new view); `order`
 * fetches the current view's. A refusal rejects `StreamSessionError` with its code; `view-refused` carries `refusal`, the
 * local `OperationRefusal` rebuilt with local message strings. A malformed or hostile answer rejects that request
 * `policy-refused` and the session goes on. An abort of a sent sort or filter sends `sheet-cancel {target}`. On resume,
 * `values`, `detect` and `order` are re-issued; `sort` and `filter` reject `session-rotated` and are never re-sent (P8):
 * the caller re-fetches the layout and the order.
 */
export interface RemoteSortOps {
  /** `manifest.typedFilters === true`: number and date conditions are served (`'full'` only). */
  readonly typedFilters: boolean
  /** A spec with `keys: []` clears the sheet's sort (the filter stays; Task 9 fix round 1), over its `range` (the sort's
   * range, recorded in the audit row). `null` names no range: it rejects `unsupported-op` without sending. */
  sort(sheetId: string, viewGen: number, spec: WireSortSpec | null, signal?: AbortSignal): Promise<SheetOrder>
  /** `null` has no wire form without a range: it rejects `unsupported-op` without sending (`{range, columns: []}` clears). */
  filter(sheetId: string, viewGen: number, spec: WireFilterSpec | null, signal?: AbortSignal): Promise<SheetOrder>
  values(req: ValuesRequest, signal?: AbortSignal): Promise<ValuesPage>
  /** `viewGen` is the sheet's current one (recorded in the audit row; detection reads the identity view). */
  detect(sheetId: string, viewGen: number, kind: 'sort' | 'filter', selection: WireSelection, override?: { header: 0 | 1 }, signal?: AbortSignal): Promise<WireDetection>
  order(sheetId: string, signal?: AbortSignal): Promise<SheetOrder>
}

/**
 * Stage 4b (S4 §6.7; P6, P7, P9–P13): a `sheet-view@1` session's sheet ops, every answer checked against its request.
 * A refusal rejects `StreamSessionError` with its code (and `limit`/`requested` when stated); a malformed or hostile
 * answer rejects that request `policy-refused` and the session goes on. Copy and a11y reject `text-unavailable`
 * without sending while the manifest's `can.copy` / `can.textA11y` is off (read at call time: a resume may change it).
 * On resume, find and fit are re-issued; copy, a11y and resize reject `session-rotated` (P13).
 */
export interface RemoteSheetOps {
  /** Workbook-wide find: positions only, at most 5,000; `truncated` says more existed. A newer find rejects an older
   * pending one `closed`. */
  find(q: { query: string; matchCase?: boolean }, signal?: AbortSignal): Promise<SheetFindAnswer>
  /** The selection's display text as TSV (one empty field per withheld cell), never truncated. */
  copy(sheetId: string, viewGen: number, sel: WireSelection): Promise<string>
  /** The servable non-empty cells of the window (source rows), ≤ 2,000 cells asked. */
  a11y(sheetId: string, viewGen: number, rows: Array<[number, number]>, cols: [number, number]): Promise<Array<{ row: number; col: number; text: string }>>
  /** The auto-fit size of a row or column (it changes nothing; a resize applies it). */
  fit(req: SheetFitRequest): Promise<number>
  /** Resizes (or resets) and resolves with the applied change and the sheet's new viewGen. */
  resize(req: SheetResizeRequest): Promise<SheetViewChange>
}

export interface RemoteOfficeDoc {
  readonly kind: 'remote'
  readonly manifest: Manifest
  /**
   * Python cells: tells `listener` when a second document of the same source, with a run's fresh results, has been
   * opened (at once, if it already has). A view shows that document in place of this one. It belongs to this one:
   * `close()` here closes it too. Answers with the function that stops the telling.
   */
  onFresh?(listener: (fresh: RemoteOfficeDoc) => void): () => void
  /** CSS-pixel unit sizes at scale 1. */
  units(): Promise<Array<{ widthPx: number; heightPx: number }>>
  /**
   * Paints the unit at the bucket for `scale × dpr`; the canvas is resized to the bucket surface.
   * `opts.onSend` (R16) is called once per server-charged unit send, the replay re-request included.
   */
  paint(unit: number, scale: 'fit' | number, dpr: number, canvas: CanvasLike, signal?: AbortSignal, opts?: { onSend?: () => void }): Promise<void>
  /**
   * Server search. Each `onHits` call carries EVERY hit found so far (replace,
   * don't append); after a resume the search is re-issued and `onHits([])`
   * announces that the earlier hits are void. Rejects on abort, refusal or end.
   */
  search(query: string, o?: { caseSensitive?: boolean; signal?: AbortSignal; onHits?: (h: RemoteSearchHit[]) => void }): Promise<{ total: number; truncated: boolean }>
  /** The rects of a range. A newer select rejects a pending older one with
   * code 'closed' (a drag issuing many selects keeps only the newest answer). */
  select(range: RemoteRange, signal?: AbortSignal): Promise<{ units: RemoteSearchHit[]; paragraphs: number }>
  /** The range's text; rejects StreamSessionError with `limit`/`requested` on a cap. */
  copy(range: RemoteRange): Promise<string>
  /** Accessible paragraphs of a unit (one paragraph in 'focused' mode). */
  a11y(unit: number, paragraph?: number): Promise<Array<{ rect: HighlightRect; text?: string }>>
  /** Server-drawn print pages for units `from..to` (inclusive), every page
   * checked against the job (see StreamSession.print for the rejections). */
  print(range: { from: number; to: number }, opts?: PrintOptions): Promise<PrintedPage[]>
  /** Paints the presenter's server-drawn, marked notes image of `unit` at the
   * notes scale for `dpr` (1 or 2); the canvas is resized to the image. Rejects
   * `policy-refused` without sending when `can.notes` is off; otherwise as
   * StreamSession.notes. Nothing is painted after an abort, a close or a refusal. */
  paintNotes(unit: number, dpr: number, canvas: CanvasLike, signal?: AbortSignal): Promise<void>
  /** Calls `cb` after a resume has replaced `manifest` (R3: `can.copy`, `caps` and
   * `can.textA11y` may change); returns the unsubscribe. */
  onManifestChange(cb: () => void): () => void
  close(): void
  /** Settles once when the session ends: its typed error, or undefined after close(). */
  readonly ended: Promise<StreamSessionError | undefined>
  /** R28: the session's unit send budget (every paint's sends are stamped on it). */
  readonly unitBudget?: UnitBudgetView
  /** Stage 4a: present only when `manifest.sheetMode === 'tiles'` (the host opted in and the server agreed). */
  readonly sheets?: RemoteSheets
  /** @internal Piece 4 (Task 11): the session's show requests, read by the lazy streamed show only. */
  readonly session?: Pick<SessionLike, 'showPlan' | 'showTrack' | 'showMorph' | 'mediaShow' | 'mediaCursor' | 'mediaRequest' | 'mediaEnd'>
}

/** Rects of one unit, in page px at scale 1 relative to the unit. */
export interface RemoteSearchHit { unit: number; rects: HighlightRect[] }

/** Flat `[x, y, w, h, …]` (wire) → HighlightRects. */
const toRects = (flat: readonly number[]): HighlightRect[] => {
  const out: HighlightRect[] = []
  for (let i = 0; i + 3 < flat.length; i += 4) out.push({ x: flat[i]!, y: flat[i + 1]!, width: flat[i + 2]!, height: flat[i + 3]! })
  return out
}

/** Smallest bucket ≥ scale × dpr, else the largest (§8.3). */
export function bucketFor(scale: number, dpr: number, buckets: readonly number[]): number {
  const want = scale * dpr, sorted = [...buckets].sort((a, b) => a - b)
  return sorted.find((b) => b >= want - 1e-9) ?? sorted[sorted.length - 1]!
}

export function createRemoteDoc(session: SessionLike, o: { backend?: CanvasBackend; onNotice?: (n: StreamNotice) => void } = {}): RemoteOfficeDoc {
  let closed = false, textNoticed = false
  const backend = () => o.backend ?? canvasBackend()
  const textUnavailable = (): Promise<never> => {
    if (!textNoticed) { textNoticed = true; o.onNotice?.({ code: 'text-unavailable' }) }
    return Promise.reject(new StreamSessionError('text-unavailable', 'text unavailable in this viewing mode'))
  }
  const can = () => session.manifest.can
  /** Draws into an offscreen surface; the visible canvas is touched only on success. */
  async function render(index: number, bucket: number, payload: UnitPayload): Promise<CanvasLike | { image: CanvasImageSource; w: number; h: number }> {
    const b = backend()
    if (payload.kind === 'raster') return { image: await b.decodeImage(payload.png, rasterMime(payload.png)), w: payload.w, h: payload.h }
    const dims = session.manifest.units.list[index]!
    const surface = b.createCanvas(dims.w * bucket, dims.h * bucket)
    await replayUnit(surface.getContext('2d')!, payload, b)
    return surface
  }
  const doc: RemoteOfficeDoc & { session: SessionLike } = {
    kind: 'remote',
    session,
    get manifest() { return session.manifest },
    get unitBudget() { return session.unitBudget },
    async units() { return session.manifest.units.list.map((u) => ({ widthPx: u.w, heightPx: u.h })) },
    async paint(unit, scale, dpr, canvas, signal, po) {
      if (closed) throw new StreamSessionError('closed')
      const bucket = bucketFor(scale === 'fit' ? 1 : scale, dpr, session.manifest.recorder.scalesBuckets)
      let out: Awaited<ReturnType<typeof render>> | undefined
      // §7.6/§10: a unit that fails to replay is re-requested once, then reported.
      for (let attempt = 0; attempt < 2 && !out; attempt++) {
        const payload = await session.unit(unit, bucket, signal, po?.onSend)
        // The admission lease covers decode/replay; release it once that work is done.
        try { out = await render(unit, bucket, payload) } catch { /* retry once */ } finally { payload.release() }
      }
      if (!out) { o.onNotice?.({ code: 'unit-failed', unit }); throw new StreamSessionError('unit-failed') }
      try {
        // Read synchronously: `ended.then` may not have run yet when the render resolves.
        if (closed || session.isEnded?.() || signal?.aborted) return
        const w = 'image' in out ? out.w : out.width, h = 'image' in out ? out.h : out.height
        canvas.width = w; canvas.height = h
        const ctx = canvas.getContext('2d')!
        ctx.setTransform(1, 0, 0, 1, 0, 0)
        ctx.clearRect(0, 0, w, h)
        ctx.drawImage(('image' in out ? out.image : out) as CanvasImageSource, 0, 0)
      } finally {
        // A decoded raster's ImageBitmap frees its native surface now, not at GC.
        if ('image' in out) (out.image as { close?: () => void }).close?.()
      }
    },
    async search(query, so = {}) {
      if (!can().search) return textUnavailable()
      let hits: RemoteSearchHit[] = [], done = { total: 0, truncated: false }
      await session.text({ type: 'search', query, ...(so.caseSensitive !== undefined ? { caseSensitive: so.caseSensitive } : {}) }, (m) => {
        if (m.type === 'restart') { if (hits.length) { hits = []; so.onHits?.(hits) } }
        else if (m.type === 'search-result') { hits = [...hits, ...m.matches.map((x) => ({ unit: x.unit, rects: toRects(x.rects) }))]; so.onHits?.(hits) }
        else if (m.type === 'search-done') done = { total: m.total, truncated: m.truncated }
      }, so.signal)
      return done
    },
    async select(range, signal) {
      if (!can().copy) return textUnavailable()
      // The same unit may repeat across chunks: its rects concatenate.
      let units = new Map<number, number[]>(), paragraphs = 0
      await session.text({ type: 'select', range }, (m) => {
        if (m.type === 'restart') units = new Map()
        else if (m.type === 'select-result') {
          paragraphs = m.paragraphs
          for (const u of m.units) {
            const rects = units.get(u.unit) ?? []
            for (const n of u.rects) rects.push(n)
            units.set(u.unit, rects)
          }
        }
      }, signal)
      return { units: [...units].map(([unit, rects]) => ({ unit, rects: toRects(rects) })), paragraphs }
    },
    async copy(range) {
      if (!can().copy) return textUnavailable()
      const parts: string[] = []
      await session.text({ type: 'copy', range }, (m) => { if (m.type === 'copy-result') parts.push(m.text) })
      return parts.join('')
    },
    async a11y(unit, paragraph) {
      if (!can().textA11y) return textUnavailable()
      const out: Array<{ rect: HighlightRect; text?: string }> = []
      await session.text({ type: 'a11y', unit, ...(paragraph !== undefined ? { paragraph } : {}) }, (m) => {
        if (m.type === 'a11y-result') for (const p of m.paragraphs) out.push({ rect: toRects(p.rect)[0]!, ...(p.text !== undefined ? { text: p.text } : {}) })
      })
      return out
    },
    async print(range, po = {}) {
      if (closed) throw new StreamSessionError('closed')
      if (!session.print) throw new StreamSessionError('policy-refused', 'print unavailable')
      return session.print(range.from, range.to, po)
    },
    async paintNotes(unit, dpr, canvas, signal) {
      if (closed) throw new StreamSessionError('closed')
      if (!can().notes || !session.notes) throw new StreamSessionError('policy-refused', 'notes unavailable')
      // The server takes scale 1 or 2 only; the notes are 720 × scale device px wide.
      const scale = bucketFor(1, dpr, session.manifest.recorder.scalesBuckets.filter((b) => b === 1 || b === 2)) as 1 | 2 | undefined
      if (scale === undefined) throw new StreamSessionError('policy-refused', 'no notes scale')
      const lease = await session.notes(unit, scale, signal)
      let image: CanvasImageSource
      // The admission lease covers the decode; release it once that work is done.
      try { image = await backend().decodeImage(lease.png, 'image/png') } finally { lease.release() }
      try {
        // Read synchronously: `ended.then` may not have run yet when the decode resolves.
        if (closed || session.isEnded?.() || signal?.aborted || !can().notes) return
        canvas.width = lease.w; canvas.height = lease.h
        const ctx = canvas.getContext('2d')!
        ctx.setTransform(1, 0, 0, 1, 0, 0)
        ctx.clearRect(0, 0, lease.w, lease.h)
        ctx.drawImage(image, 0, 0)
      } finally {
        // An ImageBitmap's native surface is freed now, not at GC.
        (image as { close?: () => void }).close?.()
      }
    },
    onManifestChange(cb) { return session.onManifestChange?.(cb) ?? (() => {}) },
    close() { if (closed) return; closed = true; session.close() },
    ended: session.ended ?? new Promise(() => {}),
  }
  /** Stage 4b: the sheet ops over `session.text` (the session checks every answer against its request). */
  function sheetOps(): RemoteSheetOps {
    const ask = (r: TextRequest, on: (m: TextMessage) => void, signal?: AbortSignal) =>
      closed ? Promise.reject(new StreamSessionError('closed')) : session.text(r, on, signal)
    return Object.freeze({
      async find(q, signal) {
        if (!can().search) return textUnavailable()
        let hits: SheetFindHit[] = [], done = { total: 0, truncated: false }
        await ask({ type: 'sheet-find', query: q.query, ...(q.matchCase !== undefined ? { matchCase: q.matchCase } : {}) }, (x) => {
          // A re-issued find (after a resume) starts over: what came before is void.
          if (x.type === 'restart') hits = []
          else if (x.type === 'sheet-find-result') for (const h of x.hits) hits.push(h)
          else if (x.type === 'sheet-find-done') done = { total: x.total, truncated: x.truncated }
        }, signal)
        return { hits, total: done.total, truncated: done.truncated }
      },
      async copy(sheetId, viewGen, selection) {
        if (!can().copy) return textUnavailable()
        const parts: string[] = []
        await ask({ type: 'sheet-copy', sheetId, viewGen, selection }, (x) => { if (x.type === 'copy-result') parts.push(x.text) })
        return parts.join('')
      },
      async a11y(sheetId, viewGen, rows, cols) {
        if (!can().textA11y) return textUnavailable()
        const out: Array<{ row: number; col: number; text: string }> = []
        await ask({ type: 'sheet-a11y', sheetId, viewGen, rows, cols }, (x) => { if (x.type === 'sheet-a11y-result') for (const c of x.cells) out.push(c) })
        return out
      },
      async fit(req) {
        let size: number | undefined
        await ask({ ...req, type: 'sheet-fit' }, (x) => { if (x.type === 'sheet-fit-result') size = x.size })
        return size!
      },
      async resize(req) {
        let change: SheetViewChange | undefined
        await ask({ ...req, type: 'sheet-resize' }, (x) => { if (x.type === 'sheet-view') change = x.view })
        return change!
      },
    } satisfies RemoteSheetOps)
  }
  /** Stage 4c: the sort ops over `session.text` (the session assembles and checks every answer against its request). */
  function sortOps(): RemoteSortOps {
    const ask = (r: TextRequest, on: (m: TextMessage) => void, signal?: AbortSignal) =>
      closed ? Promise.reject(new StreamSessionError('closed')) : session.text(r, on, signal)
    const orderOf = async (r: TextRequest, signal?: AbortSignal) => {
      let order: SheetOrder | undefined
      await ask(r, (x) => { if (x.type === 'sheet-order') order = x.order }, signal)
      return order!
    }
    const noWire = (what: string) => Promise.reject(new StreamSessionError('unsupported-op', `${what} has no wire form`))
    return Object.freeze({
      get typedFilters() { return session.manifest.typedFilters === true },
      sort(sheetId, viewGen, spec, signal) {
        if (!spec) return noWire('a sort clear without its range')
        return orderOf({ type: 'sheet-sort', sheetId, viewGen, range: spec.range, keys: spec.keys, caseSensitive: spec.caseSensitive }, signal)
      },
      filter(sheetId, viewGen, spec, signal) {
        if (!spec) return noWire('a filter without its range')
        return orderOf({ type: 'sheet-filter', sheetId, viewGen, range: spec.range, columns: spec.columns }, signal)
      },
      async values(req, signal) {
        let page: ValuesPage | undefined
        await ask({ ...req, type: 'filter-values' }, (x) => { if (x.type === 'filter-values-result') page = x.page }, signal)
        return page!
      },
      async detect(sheetId, viewGen, kind, selection, override, signal) {
        let detection: WireDetection | undefined
        await ask({ type: 'range-detect', sheetId, viewGen, kind, selection, ...(override ? { override } : {}) }, (x) => { if (x.type === 'range-detect-result') detection = x.detection }, signal)
        return detection!
      },
      order(sheetId, signal) { return orderOf({ type: 'sheet-order', sheetId }, signal) },
    } satisfies RemoteSortOps)
  }
  // Stage 4a: tiles mode is fixed for the sid (a resume that changes it ends the session), so it is read once.
  const m = session.manifest
  if (m.sheetMode === 'tiles' && m.sheets && session.sheetLayout && session.tiles) {
    const s = session as Required<Pick<SessionLike, 'sheetLayout' | 'tiles'>>
    const list = Object.freeze(m.sheets.map((x) => Object.freeze({ sheetId: x.sheetId, name: x.name })))
    ;(doc as { sheets?: RemoteSheets }).sheets = {
      list,
      layout: (sheetId, signal) => closed ? Promise.reject(new StreamSessionError('closed')) : s.sheetLayout(sheetId, signal),
      tiles: (req, onTile, signal) => closed ? Promise.reject(new StreamSessionError('closed')) : s.tiles(req, onTile, signal),
      ...(m.sheetView === 1 ? { view: sheetOps() } : {}),
      ...(m.sheetView === 1 && m.sheetSort === 1 ? { sortOps: sortOps() } : {}),
    }
  }
  // A terminal end invalidates every pending paint: nothing commits pixels after it.
  void doc.ended.then((e) => { closed = true; if (e) o.onNotice?.({ code: e.code }) })
  return doc
}
