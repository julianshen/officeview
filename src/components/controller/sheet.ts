/**
 * The controller for InteractiveSheetDoc (in-memory and worker-backed sheets), loaded lazily by the viewer
 * handle's controller(). It acts only through the viewer's published SheetBridge, so what it does is what a
 * person would see. Every call belongs to the document it started on: a swap mid-call resolves document-changed.
 * The bridge is rebuilt every commit and its methods close over that commit's state, so after each wait the
 * controller works on the current bridge of the same epoch, never on one it held across the wait.
 */
import type { RefObject } from 'react'
import { formatA1 } from '../../xlsx/view/coordinates'
import type { SheetBridge, SheetHost } from './sheetBridge'
import { CELLS_MAX, rangeOf, rangeText } from './cells'
import { around, DEFAULT_LIMIT } from './find'
import { hubOf, type SheetHub } from './sheetHub'
import type { ViewerCells, ViewerController, ViewerError, ViewerEvent, ViewerMatch, ViewerPosition, ViewerTarget } from './types'

/** How long a call waits for the viewer chunk to load and publish its bridge. */
const READY_MS = 2000
/** How long a move waits for the sheet to show or the cell to come into view. */
const SETTLE_MS = 2000
/** How long search waits for the viewer's first find page (a worker-backed workbook is scanned off the main thread). */
const FIND_MS = 10_000
/** How long a read waits for a worker-backed sheet's table and pivot styles to load. */
const STYLES_MS = 10_000

const fail = (error: ViewerError['error'], message: string): ViewerError => ({ error, message })
const changed = () => fail('document-changed', 'the viewer opened another document during the call')
const notReady = () => fail('not-ready', 'the viewer is still loading; try again')
const unavailable = () => fail('text-unavailable', 'copying is not allowed for this document, so its text cannot be read')
/** A tiles-mode stream whose session serves no sheet text. */
const noSheetText = (b: SheetBridge) => (b.sheetText && !b.sheetText() ? fail('not-supported', 'this stream does not serve sheet text') : undefined)
/** A stream read's own rejection: the controller's error, as the viewer mapped it. */
const isViewerError = (e: unknown): e is ViewerError => typeof (e as { error?: unknown } | null)?.error === 'string' && typeof (e as { message?: unknown }).message === 'string'

type Hit = ReturnType<SheetBridge['hits']>[number]
/** A match's identity: the same cell and offset, wherever the page lists it. */
const sameHit = (a: Hit, b: Hit) => a.sheetId === b.sheetId && a.row === b.row && a.col === b.col && a.start === b.start
/** A find query the controller set: its text and the query revision its edit made (SheetBridge.queryRev). */
type Asked = { epoch: number; query: string; rev: number }
/**
 * A controller move in flight: the next tab change onto sheet `id`, or (for a search) onto the sheet of the viewer's
 * active hit while the query is still the one `asked`, is the controller's. Each move deletes its own claim when its
 * wait ends.
 */
type Claim = { epoch: number; id?: string; asked?: Asked }

/** `host` is the host's committed viewer generation: a call belongs to the viewer committed when it starts. */
export function createSheetController(ref: RefObject<SheetBridge | null>, host: SheetHost): ViewerController {
  const { controller, wake } = sheetController(ref, hubOf(ref), host)
  host.on = wake
  return controller
}

/**
 * The sheet controller over any source of sheet bridges: `ref.current` is the published sheet bridge or null, `hub`
 * the viewer's notifications. The caller wires `wake` to the host leaving its viewer (createSheetController sets it
 * as `host.on`; the streamed controller calls it from its own).
 */
export function sheetController(ref: { readonly current: SheetBridge | null }, hub: SheetHub, host: SheetHost): { controller: ViewerController; wake: () => void } {
  // The controller's waits: woken at each viewer notification, and when the host leaves its viewer (which may
  // never have published a bridge). Hub listeners hear only the viewer.
  const waits = new Set<() => void>()
  const wake = () => { for (const fn of [...waits]) fn() }
  const listeners = new Set<(e: ViewerEvent) => void>()
  const claims = new Set<Claim>()
  // The query the controller last set: the viewer's search events for it are the controller's until any later edit.
  let mine: Asked | undefined
  // The order of the controller's find commands (search, clearSearch), as called: only the latest may set the query.
  let order = 0
  // The last search's loaded page, as returned, and the query revision it answered: showMatch(n) indexes it.
  let searched: { epoch: number; rev: number; hits: Hit[] } | undefined
  let seen: { epoch: number; active: string; search: string } | undefined
  let unsubscribe: (() => void) | undefined

  /**
   * Resolves at the first viewer notification or host departure where `ok` holds for the current bridge (or null), or
   * after `ms`.
   */
  const until = (ok: (b: SheetBridge | null) => boolean, ms: number): Promise<void> => new Promise((resolve) => {
    if (ok(ref.current)) return resolve()
    let off = () => {}
    const check = () => { if (ok(ref.current)) done() }
    const done = () => { clearTimeout(timer); off(); waits.delete(check); resolve() }
    const timer = setTimeout(done, ms)
    off = hub.subscribe(check)
    waits.add(check)
  })

  /**
   * The current bridge. While the host shows the sheet path and its viewer has not published yet (the chunk or the
   * worker still loading, the first time or after the path returned), it waits up to READY_MS for it. A viewer the host
   * left meanwhile (another document, even the same one again, an unmount, the paged viewer), whether or not it ever
   * published, is document-changed, and so is a call while the sheet path is gone. A published bridge is the committed
   * viewer's (a leaving viewer clears its own before the next publishes), so it answers for the path even inside the
   * commit, before the host's own effect marks the path up.
   */
  const ready = async (): Promise<SheetBridge | ViewerError> => {
    const want = host.n
    if (!ref.current && host.up) await until((b) => !!b || host.n !== want, READY_MS)
    const b = ref.current
    if (host.n !== want) return changed()
    return b ?? (host.up ? notReady() : changed())
  }
  /**
   * The current bridge if it still shows the document of `epoch` and (a tiles-mode stream) its session has not ended.
   * A bridge's epoch is read live and moves when its session ends: a call compares the number it captured.
   */
  const live = (epoch: number) => {
    const b = ref.current
    return b?.epoch === epoch && !b.ended?.() ? b : null
  }
  /** A bridge handed across an await, re-acquired: the current bridge of the same document, or document-changed. */
  const fresh = (x: SheetBridge | ViewerError): SheetBridge | ViewerError => ('error' in x ? x : live(x.epoch) ?? changed())

  /** A sheet by name or 0-based index. */
  const sheetOf = (b: SheetBridge, sheet: string | number): { id: string; index: number; name: string } | ViewerError => {
    const sheets = b.sheets()
    const index = typeof sheet === 'number' ? sheet : sheets.findIndex((s) => s.name === sheet)
    const found = Number.isInteger(index) ? sheets[index] : undefined
    if (!found) return fail('no-such-sheet', `sheet ${typeof sheet === 'number' ? sheet : `"${sheet}"`} does not exist; sheets are ${sheets.map((s) => `"${s.name}"`).join(', ')} (0 to ${sheets.length - 1})`)
    return { id: found.id, index, name: found.name }
  }

  /** Shows sheet `id` as a tab click does and waits until it is active. */
  const show = async (epoch: number, id: string): Promise<SheetBridge | ViewerError> => {
    const b = live(epoch)
    if (!b) return changed()
    if (b.activeSheet() === id) return b
    const claim: Claim = { epoch, id }
    claims.add(claim)
    b.activate(id)
    await until((x) => x?.epoch !== epoch || x.activeSheet() === id, SETTLE_MS)
    // A listener heard the change inside the notify that ended the wait; any later change is not this move's.
    claims.delete(claim)
    const now = live(epoch)
    if (!now) return changed()
    return now.activeSheet() === id ? now : fail('not-moved', 'the sheet could not be shown')
  }

  /** Shows sheet `id` and brings the cell into view; a hidden cell, or a sheet the person left meanwhile, is not-moved. */
  const reveal = async (epoch: number, id: string, row: number, col: number): Promise<SheetBridge | ViewerError> => {
    const shown = await show(epoch, id)
    if ('error' in shown) return shown
    const b = live(epoch)
    if (!b) return changed()
    if (!b.cellInView(id, row, col)) {
      b.reveal(id, row, col)
      await until((x) => x?.epoch !== epoch || x.cellInView(id, row, col), SETTLE_MS)
    }
    const now = live(epoch)
    if (!now) return changed()
    return now.cellInView(id, row, col) ? now : fail('not-moved', `the view could not bring ${formatA1({ row, col })} into view (it may be hidden)`)
  }

  /**
   * Reads through the bridge once the sheet's table and pivot styles have loaded (a worker-backed sheet loads them on
   * first use), so no text comes back in base formats; resolves document-changed (and aborts the read) as soon as the
   * document goes.
   */
  const read = async (epoch: number, id: string, rect: { top: number; left: number; bottom: number; right: number }): Promise<Awaited<ReturnType<SheetBridge['readCells']>> | ViewerError> => {
    live(epoch)?.reload?.(id)
    await until((x) => x?.epoch !== epoch || x.stylesReady(id), STYLES_MS)
    const now = live(epoch)
    if (!now) return changed()
    // A stream's sheet waits for its layout only (the server formats its text).
    if (!now.stylesReady(id)) return fail('not-ready', now.sheetText ? 'the sheet is still loading; try again' : 'the table and pivot styles of the sheet are still loading; try again')
    // Copying may have been turned off during the wait (the server's or the host's): no read, so no copy op, starts then.
    if (!now.copyAllowed()) return unavailable()
    const abort = new AbortController()
    let off = () => {}
    // The host leaving its viewer (its layout cleanup) can come a task before the viewer's own notification: either
    // aborts the read, so nothing it was preparing is installed for a viewer already gone.
    const gen = host.n
    const gone = new Promise<ViewerError>((resolve) => {
      const check = () => { if (!live(epoch) || host.n !== gen) { abort.abort(); resolve(changed()) } }
      const unhub = hub.subscribe(check)
      waits.add(check)
      off = () => { unhub(); waits.delete(check) }
    })
    const reading = now.readCells(id, rect, CELLS_MAX, abort.signal).catch((e: unknown): ViewerError => {
      if (abort.signal.aborted || !live(epoch)) return changed()
      if (isViewerError(e)) return e
      return fail('not-ready', `the sheet could not be read: ${e instanceof Error ? e.message : String(e)}; try again`)
    })
    return Promise.race([reading, gone]).finally(() => off())
  }

  const where = (): ViewerPosition => {
    const b = ref.current
    if (!b) return { kind: 'sheets', page: 0, count: 0, presenting: false }
    const sheets = b.sheets(), index = sheets.findIndex((s) => s.id === b.activeSheet())
    const at: ViewerPosition = { kind: 'sheets', page: Math.max(0, index), count: sheets.length, presenting: false }
    if (index < 0) return at
    at.sheet = sheets[index].name
    const cell = b.activeCell()
    if (cell) at.cell = formatA1(cell)
    return at
  }

  /** Whether the query is still the one `asked` set: no edit since, the person's or another call's. */
  const still = (x: SheetBridge, asked: Asked) => x.queryRev() === asked.rev && x.query() === asked.query
  /**
   * The person's query replaced the one a call relied on: the view moves that follow are theirs. A call drops only its
   * own claim and its own query; another call's stay.
   */
  const lost = (b: SheetBridge, own: { claim?: Claim; mine?: Asked } = {}, message = `the find query was changed to "${b.query()}" during the call; search again`) => {
    if (own.claim) claims.delete(own.claim)
    if (own.mine && mine === own.mine) mine = undefined
    return fail('search-changed', message)
  }

  /** A settled search, as a key: a new key is a search event. Undefined while the query's search runs. */
  const searchKey = (b: SheetBridge) => {
    const q = b.query()
    if (!q) return ''
    return b.searchSettled() ? `${b.totalKnown() ?? 'partial'}:${q}` : undefined
  }
  const baseline = (b: SheetBridge) => ({ epoch: b.epoch, active: b.activeSheet(), search: searchKey(b) ?? '' })
  const emit = (e: ViewerEvent) => { for (const fn of [...listeners]) fn(e) }
  /**
   * The viewer went away (unmounted, or the host switched to another viewer path): its document is over for this
   * controller. Checked after the commit, so a StrictMode remount that republishes at once is not a departure. A viewer
   * that comes back later is a fresh baseline: the listeners already heard this document end.
   */
  const departed = () => {
    if (ref.current || !seen) return
    seen = undefined
    claims.clear()
    mine = searched = undefined
    emit({ type: 'document', source: 'user' })
  }
  const observe = () => {
    const b = ref.current
    if (!b) { if (seen) queueMicrotask(departed); return }
    if (!seen) { seen = baseline(b); return }
    if (b.epoch !== seen.epoch) {
      seen = baseline(b)
      claims.clear()
      emit({ type: 'document', source: 'user' })
      return
    }
    if (mine && (mine.epoch !== b.epoch || b.queryRev() !== mine.rev)) mine = undefined
    const key = searchKey(b)
    if (key !== undefined && key !== seen.search) {
      seen.search = key
      const query = b.query()
      emit({ type: 'search', query, total: query ? b.totalKnown() ?? b.hits().length : 0, source: mine && still(b, mine) ? 'controller' : 'user' })
    }
    const active = b.activeSheet()
    if (active === seen.active) return
    seen.active = active
    const index = b.sheets().findIndex((s) => s.id === active)
    if (index < 0) return
    const shown = b.hits()[b.activeHit()]
    const claim = [...claims].find((c) => c.epoch === b.epoch && (c.id === active || (!!c.asked && still(b, c.asked) && b.searchSettled() && shown?.sheetId === active)))
    if (claim) claims.delete(claim)
    emit({ type: 'navigate', page: index, source: claim ? 'controller' : 'user' })
  }

  const targetSheet = (t: ViewerTarget): string | number | ViewerError => {
    if ('sheet' in t) return t.sheet
    if ('page' in t) return t.page
    return fail('not-supported', 'this viewer shows sheets; use { sheet } or { page }')
  }

  const controller: ViewerController = {
    async outline() {
      const b = fresh(await ready())
      if ('error' in b) return b
      const sheets = b.sheets().map((s) => s.name)
      return { kind: 'sheets', count: sheets.length, sheets, copyAllowed: b.copyAllowed() }
    },

    async text() {
      const b = fresh(await ready())
      if ('error' in b) return b
      if (!b.copyAllowed()) return unavailable()
      return fail('not-supported', 'an interactive sheet has no page text; read it with cells(sheet, range)')
    },

    async cells(sheet, range, opts = {}) {
      const b = fresh(await ready())
      if ('error' in b) return b
      const refused = noSheetText(b)
      if (refused) return refused
      if (!b.copyAllowed()) return unavailable()
      const target = sheetOf(b, sheet)
      if ('error' in target) return target
      const r = rangeOf(range)
      if (!r) return fail('bad-range', `"${range}" is not an A1 cell or range such as B2 or A1:C10`)
      const epoch = b.epoch
      const got = await read(epoch, target.id, { top: r.r0, left: r.c0, bottom: r.r1, right: r.c1 })
      // Whatever the read answered, a document gone or copying turned off meanwhile answers first.
      const now = live(epoch)
      if (!now) return changed()
      if (!now.copyAllowed()) return unavailable()
      if ('error' in got) return got
      const out: ViewerCells = { sheet: target.name, range: rangeText(r), cells: got.cells.map((c) => ({ ref: formatA1(c), text: c.text })), truncated: got.truncated }
      if (got.unavailable?.length) out.unavailable = got.unavailable.map((c) => formatA1(c))
      if (opts.reveal) {
        const moved = await reveal(epoch, target.id, r.r0, r.c0)
        if ('error' in moved) return moved
        const after = live(epoch)
        if (!after) return changed()
        if (!after.copyAllowed()) return unavailable()
      }
      return out
    },

    async search(query, opts = {}) {
      if (opts.caseSensitive) return fail('not-supported', 'the sheet find is not case-sensitive; search without caseSensitive')
      if (!query.trim()) return fail('empty-query', 'the query is empty')
      const turn = ++order
      const superseded = () => fail('search-changed', 'a later search or clearSearch replaced this search; use its result')
      // An edit made before the call resumes wins, unless it is the controller's own latest query (committed or not).
      const start = ref.current?.queryRev() ?? 0
      let b = fresh(await ready())
      if ('error' in b) return b
      const refused = noSheetText(b)
      if (refused) return refused
      const epoch = b.epoch
      if (b.queryRev() !== start && !(mine?.epoch === epoch && mine.rev === b.queryRev())) return lost(b)
      // The controller's own latest query, asked for but not shown yet: this call decides whether to set its query on
      // what the viewer shows, so it waits for that one to commit.
      const pending = mine?.epoch === epoch && mine.rev === b.queryRev() && mine.query !== b.query() ? mine : undefined
      if (pending) {
        await until((x) => x?.epoch !== epoch || x.queryRev() !== pending.rev || x.query() === pending.query, SETTLE_MS)
        b = live(epoch) ?? changed()
        if ('error' in b) return b
        if (b.queryRev() !== pending.rev) return lost(b)
        if (b.query() !== pending.query) return fail('not-ready', 'the viewer has not shown the previous query yet; call search again')
      }
      if (turn !== order) return superseded()
      searched = undefined
      // A query already showing is whoever set it: only a query this call sets, and the viewer's reveal of its first
      // hit (a tab change onto that hit's sheet), are this search's.
      const own: { claim?: Claim; mine?: Asked } = {}
      const before = b.queryRev()
      if (b.query() !== query) b.setQuery(query)
      const rev = b.queryRev()
      if (rev !== before) {
        mine = own.mine = { epoch, query, rev }
        claims.add(own.claim = { epoch, asked: own.mine })
      }
      const drop = () => { if (own.claim) claims.delete(own.claim) }
      // Any edit after this call's (the person's, or a later call's) wins, even one back to the same text.
      await until((x) => x?.epoch !== epoch || x.queryRev() !== rev || (x.query() === query && x.searchSettled()), FIND_MS)
      let now = live(epoch)
      if (!now) { drop(); return changed() }
      if (now.queryRev() !== rev) return lost(now, own)
      if (now.query() !== query || !now.searchSettled()) { drop(); return fail('not-ready', 'the search is still running; call search again') }
      const stopped = now.searchError()
      if (stopped && !now.hits().length) { drop(); return fail('not-ready', `the ${stopped}; try again`) }
      const first = now.hits()[now.activeHit()]
      if (own.claim && first && now.activeSheet() !== first.sheetId) {
        // Wait for that reveal, so a showMatch that follows is not undone by it.
        await until((x) => x?.epoch !== epoch || x.queryRev() !== rev || x.activeSheet() === first.sheetId, SETTLE_MS)
        now = live(epoch)
        if (!now) { drop(); return changed() }
        if (now.queryRev() !== rev) return lost(now, own)
      }
      drop()
      const hits = [...now.hits()], sheets = now.sheets(), copy = now.copyAllowed()
      searched = { epoch, rev, hits }
      const matches = hits.slice(0, Math.max(0, opts.limit ?? DEFAULT_LIMIT)).map((h, index): ViewerMatch => {
        const page = sheets.findIndex((s) => s.id === h.sheetId)
        const match: ViewerMatch = { index, page: Math.max(0, page), cell: formatA1(h) }
        if (page >= 0) match.sheet = sheets[page].name
        // A stream's hits are positions only: no text, no snippet.
        if (copy && h.text) match.snippet = around(h.text, h.start, h.end)
        return match
      })
      return { query, total: now.totalKnown() ?? hits.length, matches }
    },

    async showMatch(n) {
      const b = fresh(await ready())
      if ('error' in b) return b
      if (!searched) return fail('no-such-match', 'there is no search to show a match from; call search first')
      if (searched.epoch !== b.epoch) return changed()
      const { epoch, rev, hits } = searched
      // Any edit since the search, even one back to the same text, is a new search the person made.
      if (b.queryRev() !== rev) return lost(b, {}, `the find query is now "${b.query()}", not the one searched; search again`)
      const want = Number.isInteger(n) ? hits[n] : undefined
      if (!want) return fail('no-such-match', hits.length ? `match ${n} is not loaded; ${hits.length} matches are loaded (0 to ${hits.length - 1})` : 'the search found no matches')
      const i = b.hits().findIndex((h) => sameHit(h, want))
      if (i < 0) return fail('search-changed', 'the viewer no longer lists that match (its find page changed); search again')
      const claim: Claim = { epoch, id: want.sheetId }
      claims.add(claim)
      b.setActiveHit(i)
      // The requested match by identity, never by index: the page may be rebuilt meanwhile.
      const active = (x: SheetBridge) => { const h = x.hits()[x.activeHit()]; return !!h && sameHit(h, want) }
      const shown = (x: SheetBridge) => active(x) && x.activeSheet() === want.sheetId && x.cellInView(want.sheetId, want.row, want.col)
      await until((x) => x?.epoch !== epoch || x.queryRev() !== rev || shown(x), SETTLE_MS)
      claims.delete(claim)
      const now = live(epoch)
      if (!now) return changed()
      if (now.queryRev() !== rev) return lost(now)
      if (!active(now)) return fail('not-moved', 'another match was made active during the call')
      if (!shown(now)) return fail('not-moved', `the view could not bring ${formatA1(want)} into view (it may be hidden)`)
      return { page: Math.max(0, now.sheets().findIndex((s) => s.id === want.sheetId)) }
    },

    clearSearch() {
      order++
      searched = undefined
      const b = ref.current
      if (!b) return
      const before = b.queryRev()
      b.setQuery('')
      // Clearing a query already asked to be empty is no edit, so it claims nothing.
      if (b.queryRev() !== before) mine = { epoch: b.epoch, query: '', rev: b.queryRev() }
    },

    async goTo(t) {
      const b = fresh(await ready())
      if ('error' in b) return b
      const sheet = targetSheet(t)
      if (typeof sheet === 'object') return sheet
      const target = sheetOf(b, sheet)
      if ('error' in target) return target
      const epoch = b.epoch
      const moved = await show(epoch, target.id)
      if ('error' in moved) return moved
      return live(epoch) ? where() : changed()
    },

    where,
    // A workbook has no slideshow.
    slideshow: () => null,
    presentFrom() {
      const b = ref.current
      if (!b) return host.up ? notReady() : changed()
      if (b.ended?.()) return changed()
      return fail('not-supported', 'a workbook has no slideshow')
    },

    on(listener) {
      listeners.add(listener)
      if (!unsubscribe) {
        const b = ref.current
        seen = b ? baseline(b) : undefined
        unsubscribe = hub.subscribe(observe)
      }
      return () => {
        listeners.delete(listener)
        if (listeners.size) return
        unsubscribe?.()
        unsubscribe = undefined
      }
    },
  }
  return { controller, wake }
}
