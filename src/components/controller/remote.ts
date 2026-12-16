/**
 * The controller for a streamed document (RemoteDocView), loaded lazily by the viewer handle's controller(). One
 * controller serves the remote viewer whichever path it shows: each call dispatches on the bridge published when it
 * starts. A units-mode view (RemoteBridge) is served here; a tiles-mode sheet (SheetBridge) by the sheet controller
 * (sheet.ts) over the same ref and hub. A call spanning a swap of documents, or of paths, is document-changed.
 *
 * Units mode: pages are units (hidden slides included). Text comes only from the server copy op of one page, the
 * same op (audited and counted) as a person's copy; `copyAllowed` is read live from the manifest after every wait.
 * Search goes through the view's find bar, whose effect is the one caller of the server search (the server supersedes
 * a session's running search): the controller sets the query and waits for its answer, positions only.
 * Reads never move the view. The bridge is rebuilt every commit, so after each wait the controller works on the
 * current bridge of the same epoch, never on one it held across the wait. A call captures its epoch as a number when it
 * starts (a bridge's epoch is read live, and moves when its session ends), and every result after a wait, the sheet
 * half's included, is checked against it.
 */
import type { RefObject } from 'react'
import { DEFAULT_LIMIT } from './find'
import { MAX_QUERY_UNITS, type RemoteBridge, type RemoteHit } from './remoteBridge'
import { pageRange, viewerErrorOf } from './remoteText'
import { sheetController } from './sheet'
import type { SheetBridge, SheetHost } from './sheetBridge'
import { hubOf } from './sheetHub'
import { viewerShow } from './show'
import type { ViewerController, ViewerError, ViewerEvent, ViewerMatch, ViewerOutline, ViewerPosition, ViewerShow, ViewerTarget } from './types'

/** How long a call waits for the viewer chunk to load and publish its bridge. */
const READY_MS = 2000
/** How long a move waits for the unit to become the one in view. */
const SETTLE_MS = 250
/** How long search waits for the server's answer (after the bar's debounce). */
const FIND_MS = 10_000

const KIND = { docx: 'document', pptx: 'slides', xlsx: 'sheets' } as const

const fail = (error: ViewerError['error'], message: string): ViewerError => ({ error, message })
const swapped = () => fail('document-changed', 'the viewer opened another document during the call')
const over = () => fail('document-changed', 'the stream session ended; the host must reopen the document')
const notReady = () => fail('not-ready', 'the viewer is still loading; try again')
const unavailable = () => fail('text-unavailable', 'copying is not allowed for this document, so its text cannot be read')
const notSheets = () => fail('not-a-spreadsheet', 'this document is not a spreadsheet')
const sheetPages = () => fail('not-supported', 'this stream serves sheets as pages; use text')
const NO_HEIGHT = 'a viewer sized to its content does not scroll: the host must give the viewer a height'
const stuck = (page: number) => fail('not-moved', `the view could not bring page ${page} into sight; ${NO_HEIGHT}`)
const movedAway = (page: number) => fail('not-moved', `the view moved away from page ${page} during the call (a move the person made wins); call again to bring it back`)
const atEnd = (page: number) => fail('not-moved', `page ${page} is in view, as close as the view can scroll; another page shows more of the view and stays the current one`)
const superseded = () => fail('search-changed', 'a later search or clearSearch replaced this search; use its result')

type Bridge = RemoteBridge | SheetBridge
/** Whether the bridge's stream session has ended (a units view, or a tiles-mode sheet viewer over a stream). */
const ended = (b: Bridge | null) => !!b && (b.type === 'units' ? b.ended() : !!b.ended?.())
/** A match's identity: its unit and first box, wherever the bar lists it. */
const sameHit = (a: RemoteHit, b: RemoteHit) => {
  const p = a.rects[0], q = b.rects[0]
  return a.unit === b.unit && (p === q || (!!p && !!q && p.x === q.x && p.y === q.y && p.w === q.w && p.h === q.h))
}
/** A find query the controller set: the query revision its edit made. */
type Asked = { epoch: number; rev: number }

/**
 * `host` is the host's committed viewer generation: a call belongs to the viewer committed when it starts. A move in
 * flight claims the page changes it causes: the change its own scroll makes, and any change onto its page until its
 * wait ends; every other change is the person's.
 */
export function createRemoteController(ref: RefObject<Bridge | null>, host: SheetHost): ViewerController {
  const hub = hubOf(ref)
  /** Document-changed, saying why: the view now shows a session that ended, or another document. */
  const changed = () => (ended(ref.current) ? over() : swapped())
  const tiles = sheetController({ get current() { const b = ref.current; return b?.type === 'sheet' ? b : null } }, hub, host)
  const sheets = tiles.controller
  // The units half's waits, woken at each viewer notification and when the host leaves its viewer, as the sheet half's.
  const waits = new Set<() => void>()
  host.on = () => { tiles.wake(); for (const fn of [...waits]) fn() }
  const listeners = new Set<(e: ViewerEvent) => void>()
  type Claim = { epoch: number; page: number; first: boolean }
  const claims = new Set<Claim>()
  let seen: { epoch: number; page: number; presenting: boolean; search: string } | undefined
  let unsubscribe: (() => void) | undefined
  // The query the controller last set: the view's search events for it are the controller's until any later edit.
  let mine: Asked | undefined
  // The order of the controller's find commands (search, clearSearch), as called, whichever bridge each meets: only the
  // latest sets the query. The sheet half keeps its own order too, for the calls dispatched to it.
  let order = 0
  // The last search's hits, as returned, and the query revision it answered: showMatch(n) picks hit n by identity.
  let searched: { epoch: number; rev: number; hits: RemoteHit[] } | undefined

  /**
   * Resolves at the first viewer notification or host departure where `ok` holds for the current bridge (or null), or
   * after `ms`.
   */
  const until = (ok: (b: Bridge | null) => boolean, ms: number): Promise<void> => new Promise((resolve) => {
    if (ok(ref.current)) return resolve()
    let off = () => {}
    const check = () => { if (ok(ref.current)) done() }
    const done = () => { clearTimeout(timer); off(); waits.delete(check); resolve() }
    const timer = setTimeout(done, ms)
    off = hub.subscribe(check)
    waits.add(check)
  })

  /**
   * The current bridge, either kind. While the host shows a stream and its view has not published yet (the chunk
   * still loading), it waits up to READY_MS for it. A viewer the host left meanwhile is document-changed, and so is a
   * call while the stream path is gone.
   */
  const ready = async (): Promise<Bridge | ViewerError> => {
    const want = host.n
    if (!ref.current && host.up) await until((b) => !!b || host.n !== want, READY_MS)
    const b = ref.current
    if (host.n !== want) return changed()
    return b ?? (host.up ? notReady() : changed())
  }
  /** The current bridge if it still shows the document of `epoch` and its session has not ended. */
  const live = (epoch: number): Bridge | null => {
    const b = ref.current
    return b?.epoch === epoch && !ended(b) ? b : null
  }
  /**
   * A call the sheet half answered, for the document of `epoch` (captured at dispatch): whatever it answered, a
   * document gone or a session ended meanwhile answers instead (document-changed, saying why), and so does its own
   * document-changed while the view shows a session that ended. A read's text (`reads`) is handed back only while
   * copying is still allowed.
   */
  const via = async <T,>(epoch: number, p: Promise<T | ViewerError>, reads = false): Promise<T | ViewerError> => {
    const r = await p
    const now = live(epoch)
    if (!now) return changed()
    const failed = typeof r === 'object' && r !== null && 'error' in r
    if (reads && !failed && !now.copyAllowed()) return unavailable()
    return failed && (r as ViewerError).error === 'document-changed' && ended(ref.current) ? over() : r
  }
  /** A bridge handed across an await, re-acquired: the current bridge of the same document, or document-changed. */
  const fresh = (x: Bridge | ViewerError): Bridge | ViewerError => ('error' in x ? x : live(x.epoch) ?? changed())
  /** The units bridge of the document of `epoch`, now: an epoch belongs to one bridge kind. */
  const unitsAt = (epoch: number): RemoteBridge | ViewerError => {
    const b = live(epoch)
    return b?.type === 'units' ? b : changed()
  }
  /** Whether unit `page` is the current unit and the person can see some of it (the current unit falls back to 0). */
  const shows = (b: RemoteBridge, page: number) => b.currentUnit() === page && b.unitInView(page)

  /** A page by target: units are pages (and slides, in a deck); a units-mode workbook has no sheet names. */
  const pageOf = (b: RemoteBridge, t: ViewerTarget): number | ViewerError => {
    const kind = KIND[b.kind()]
    if ('sheet' in t) return kind === 'sheets' ? sheetPages() : notSheets()
    const n = 'page' in t ? t.page : kind === 'slides' ? t.slide : undefined
    if (n === undefined) return fail('not-supported', 'this viewer shows pages; use { page }')
    const count = b.units().length
    if (!Number.isInteger(n) || n < 0 || n >= count) return fail('no-such-page', `page ${n} does not exist; pages are 0 to ${count - 1}`)
    return n
  }

  /**
   * Scrolls the view to `page` and waits for it to be the unit in view, visibly: the fallback current unit of a view the
   * person cannot see is never a success. The caller re-acquires the bridge by its epoch after this resolves.
   */
  const reach = async (b: RemoteBridge, page: number): Promise<RemoteBridge | ViewerError> => {
    const epoch = b.epoch
    const claim: Claim = { epoch, page, first: true }
    claims.add(claim)
    b.scrollToUnit(page)
    // The view notifies inside its own scroll, so a change it made is heard by now; any later change is this move's
    // only when it lands on its page.
    claim.first = false
    await until((x) => x?.epoch !== epoch || x.type !== 'units' || x.ended() || shows(x, page), SETTLE_MS)
    claims.delete(claim)
    const now = unitsAt(epoch)
    if ('error' in now) return now
    if (shows(now, page)) return now
    return now.unitInView(page) ? atEnd(page) : stuck(page)
  }

  /**
   * The person's (or a later call's) edit replaced the query a call relied on: the view's moves that follow are theirs.
   * A call drops only its own claim and its own query.
   */
  const lost = (b: RemoteBridge, turn: number, own: { claim?: Claim; mine?: Asked } = {}) => {
    if (own.claim) claims.delete(own.claim)
    if (own.mine && mine === own.mine) mine = undefined
    return turn !== order ? superseded() : fail('search-changed', `the find query was changed to "${b.query()}" during the call; search again`)
  }

  const unitsSearch = async (b: RemoteBridge, query: string, opts: { caseSensitive?: boolean; limit?: number }, turn: number, start: number) => {
    if (!query.trim()) return fail('empty-query', 'the query is empty')
    if (query.length > MAX_QUERY_UNITS) return fail('bad-query', `the query is ${query.length} characters long; the server answers at most ${MAX_QUERY_UNITS}`)
    if (!b.searchAllowed()) return fail('text-unavailable', 'search is not allowed for this document')
    const epoch = b.epoch
    // An edit made before the call resumes wins, unless it is the controller's own.
    if (b.queryRev() !== start && !(mine?.epoch === epoch && mine.rev === b.queryRev())) return lost(b, turn)
    if (turn !== order) return superseded()
    searched = undefined
    const own: { mine?: Asked } = {}
    const before = b.queryRev()
    b.setQuery(query, !!opts.caseSensitive)
    const rev = b.queryRev()
    if (rev !== before) mine = own.mine = { epoch, rev }
    // Any edit after this call's (the person's, or a later call's) wins, even one back to the same text.
    await until((x) => x?.epoch !== epoch || x.type !== 'units' || x.ended() || x.queryRev() !== rev || x.searchSettled(), FIND_MS)
    const now = unitsAt(epoch)
    if ('error' in now) return now
    if (now.queryRev() !== rev) return lost(now, turn, own)
    if (!now.searchAllowed()) return fail('text-unavailable', 'search is not allowed for this document')
    if (!now.searchSettled()) return fail('not-ready', 'the search is still running; call search again')
    const failed = now.searchError()
    if (failed !== undefined) {
      const e = viewerErrorOf({ code: failed })
      return e.error === 'text-unavailable' ? fail('text-unavailable', 'search is not allowed for this document') : e
    }
    const hits = [...now.hits()]
    searched = { epoch, rev, hits }
    const matches = hits.slice(0, Math.max(0, opts.limit ?? DEFAULT_LIMIT)).map((h, index): ViewerMatch => ({ index, page: h.unit }))
    return { query, total: now.searchDone()?.total ?? hits.length, matches }
  }

  const unitsShowMatch = async (b: RemoteBridge, n: number) => {
    if (!searched) return fail('no-such-match', 'there is no search to show a match from; call search first')
    if (searched.epoch !== b.epoch) return changed()
    const { epoch, rev, hits } = searched
    // Any edit since the search, even one back to the same text, is a new search the person made.
    if (b.queryRev() !== rev) return fail('search-changed', `the find query is now "${b.query()}", not the one searched; search again`)
    const want = Number.isInteger(n) ? hits[n] : undefined
    if (!want) return fail('no-such-match', hits.length ? `match ${n} does not exist; matches are 0 to ${hits.length - 1}` : 'the search found no matches')
    const i = b.hits().findIndex((h) => sameHit(h, want))
    if (i < 0) return fail('search-changed', 'the find bar no longer lists that match; search again')
    const claim: Claim = { epoch, page: want.unit, first: true }
    claims.add(claim)
    b.setActiveHit(i)
    claim.first = false
    // The requested match by identity, never by index.
    const active = (x: RemoteBridge) => { const h = x.hits()[x.activeHit()]; return !!h && sameHit(h, want) }
    await until((x) => x?.epoch !== epoch || x.type !== 'units' || x.ended() || x.queryRev() !== rev || (active(x) && x.hitInView(x.activeHit())), SETTLE_MS)
    claims.delete(claim)
    const now = unitsAt(epoch)
    if ('error' in now) return now
    if (now.queryRev() !== rev) return fail('search-changed', `the find query was changed to "${now.query()}" during the call; search again`)
    if (!active(now)) return fail('not-moved', 'another match was made active during the call')
    if (!now.hitInView(now.activeHit())) return fail('not-moved', `the view could not bring match ${n} into sight; ${NO_HEIGHT}`)
    return { page: want.unit }
  }

  /**
   * The server copy op of one page, raced against the document going (a swap, the session's end, the host leaving
   * its viewer): the op takes no signal, so a copy still in flight then is left to settle unread.
   */
  const copy = (b: RemoteBridge, epoch: number, page: number): Promise<string | ViewerError> => {
    const gen = host.n
    let off = () => {}
    const gone = new Promise<ViewerError>((resolve) => {
      const check = () => { if (!live(epoch) || host.n !== gen) resolve(changed()) }
      const unhub = hub.subscribe(check)
      waits.add(check)
      off = () => { unhub(); waits.delete(check) }
    })
    const reading = b.copy(pageRange(b.units(), page)).catch(viewerErrorOf)
    return Promise.race([reading, gone]).finally(() => off())
  }

  /** The units a show plays, by its index: the shown slides, hidden units left out (as show.ts maps them). */
  const shownUnits = (b: RemoteBridge) => b.units().flatMap((u, i) => (u.hidden ? [] : [i]))
  const running = (b: RemoteBridge) => (b.presenting() ? b.show() : null)
  const position = (b: RemoteBridge): ViewerPosition => {
    const show = running(b)
    const page = show ? shownUnits(b)[show.slideIndex] ?? b.currentUnit() : b.currentUnit()
    return { kind: KIND[b.kind()], page, count: b.units().length, presenting: b.presenting() }
  }
  // One ViewerShow per session, so a caller holding it and one asking again see the same show.
  const sessions = new WeakMap<object, ViewerShow>()
  const slideshow = (): ViewerShow | null => {
    const b = ref.current
    if (b?.type !== 'units') return null
    const session = running(b)
    if (!session) return null
    let show = sessions.get(session)
    if (!show) {
      const epoch = b.epoch, units = shownUnits(b)
      show = viewerShow({
        session,
        page: (i) => units[i] ?? 0,
        index: (page) => units.indexOf(page),
        state: () => {
          const now = ref.current
          if (now?.type !== 'units' || now.epoch !== epoch) return 'changed'
          return running(now) !== session ? 'ended' : 'live'
        },
      })
      sessions.set(session, show)
    }
    return show
  }
  const presentFrom = (page: number): number | ViewerError => {
    const b = ref.current
    if (!b) return host.up ? notReady() : changed()
    if (ended(b)) return changed()
    if (b.type !== 'units' || b.kind() !== 'pptx') return fail('not-supported', 'only a presentation can be shown as a slideshow')
    const shown = shownUnits(b).indexOf(page)
    return shown < 0 ? fail('no-such-page', `page ${page} is hidden or does not exist; it is not in the slideshow`) : shown
  }
  const where = (): ViewerPosition => {
    const b = ref.current
    if (b?.type === 'sheet') return sheets.where()
    if (!b) return { kind: 'document', page: 0, count: 0, presenting: false }
    return position(b)
  }

  /** A settled search, as a key: a new key is a search event. Undefined while the query's search runs. */
  const searchKey = (b: RemoteBridge) => (!b.query() ? '' : b.searchSettled() ? String(b.queryRev()) : undefined)
  const baseline = (b: Bridge) => ({ epoch: b.epoch, page: b.type === 'units' ? b.currentUnit() : 0, presenting: b.type === 'units' && b.presenting(), search: b.type === 'units' ? searchKey(b) ?? '' : '' })
  const emit = (e: ViewerEvent) => { for (const fn of [...listeners]) fn(e) }
  /**
   * The viewer went away (unmounted, or the host switched to another path): its document is over for this controller.
   * Checked after the commit, so a remount that republishes at once is not a departure.
   */
  const departed = () => {
    if (ref.current || !seen) return
    seen = undefined
    claims.clear()
    mine = searched = undefined
    emit({ type: 'document', source: 'user' })
  }
  /** The one `document` event for either half; a tiles bridge's navigation and search events are the sheet half's. */
  const observe = () => {
    const b = ref.current
    if (!b) { if (seen) queueMicrotask(departed); return }
    if (!seen) { seen = baseline(b); return }
    if (b.epoch !== seen.epoch) {
      seen = baseline(b)
      claims.clear()
      mine = searched = undefined
      emit({ type: 'document', source: 'user' })
      return
    }
    if (b.type === 'sheet') return
    if (mine && (mine.epoch !== b.epoch || b.queryRev() !== mine.rev)) mine = undefined
    const key = searchKey(b)
    if (key !== undefined && key !== seen.search) {
      seen.search = key
      const query = b.query()
      emit({ type: 'search', query, total: query ? b.searchDone()?.total ?? b.hits().length : 0, source: mine ? 'controller' : 'user' })
    }
    if (b.presenting() !== seen.presenting) {
      seen.presenting = b.presenting()
      emit({ type: 'slideshow', state: seen.presenting ? 'started' : 'ended' })
    }
    const page = b.currentUnit()
    if (page === seen.page) return
    seen.page = page
    const claim = [...claims].find((c) => c.epoch === b.epoch && (c.first || c.page === page))
    if (claim) claim.first = false
    emit({ type: 'navigate', page, source: claim ? 'controller' : 'user' })
  }

  return {
    async outline() {
      const b = fresh(await ready())
      if ('error' in b) return b
      if (b.type === 'sheet') return via(b.epoch, sheets.outline())
      // No titles or headings: the wire has none, and reading them would spend the session's copy quota.
      const out: ViewerOutline = { kind: KIND[b.kind()], count: b.units().length, copyAllowed: b.copyAllowed() }
      if (out.kind === 'slides') out.hidden = b.units().flatMap((u, i) => (u.hidden ? [i] : []))
      return out
    },

    async text(target, opts = {}) {
      const b = fresh(await ready())
      if ('error' in b) return b
      if (b.type === 'sheet') return via(b.epoch, sheets.text(target, opts), true)
      const epoch = b.epoch
      const page = pageOf(b, target)
      if (typeof page !== 'number') return page
      if (!b.copyAllowed()) return unavailable()
      // The reveal comes first: a page the view cannot bring in spends no copy op.
      if (opts.reveal) {
        const moved = await reach(b, page)
        if ('error' in moved) return moved
      }
      // The copy goes to the call's document only, re-acquired after the reveal's wait, and only while the page it
      // revealed still shows.
      const from = unitsAt(epoch)
      if ('error' in from) return from
      if (opts.reveal && !shows(from, page)) return movedAway(page)
      if (!from.copyAllowed()) return unavailable()
      const got = await copy(from, epoch, page)
      // Whatever the op answered, a document gone or copying turned off meanwhile answers first.
      const now = unitsAt(epoch)
      if ('error' in now) return now
      if (!now.copyAllowed()) return unavailable()
      if (typeof got !== 'string') return got
      return { text: got }
    },

    async cells(sheet, range, opts) {
      const b = fresh(await ready())
      if ('error' in b) return b
      if (b.type === 'sheet') return via(b.epoch, sheets.cells(sheet, range, opts), true)
      return KIND[b.kind()] === 'sheets' ? sheetPages() : notSheets()
    },

    async search(query, opts = {}) {
      const turn = ++order
      const at = ref.current
      // A published sheet viewer gets the call in this tick: its own order then numbers it before any later command.
      if (at?.type === 'sheet') { const epoch = at.epoch; return live(epoch) ? via(epoch, sheets.search(query, opts)) : changed() }
      const start = at?.queryRev() ?? 0
      const b = fresh(await ready())
      if ('error' in b) return b
      if (b.type === 'sheet') return turn !== order ? superseded() : via(b.epoch, sheets.search(query, opts))
      return unitsSearch(b, query, opts, turn, start)
    },

    async showMatch(n) {
      const b = fresh(await ready())
      if ('error' in b) return b
      if (b.type === 'sheet') return via(b.epoch, sheets.showMatch(n))
      return unitsShowMatch(b, n)
    },

    clearSearch() {
      order++
      const b = ref.current
      if (b?.type === 'sheet') return sheets.clearSearch()
      searched = undefined
      if (!b || live(b.epoch) !== b) return
      const before = b.queryRev()
      b.setQuery('', false)
      // Clearing a query already empty is no edit, so it claims nothing.
      if (b.queryRev() !== before) mine = { epoch: b.epoch, rev: b.queryRev() }
    },

    async goTo(target) {
      const b = fresh(await ready())
      if ('error' in b) return b
      if (b.type === 'sheet') return via(b.epoch, sheets.goTo(target))
      const epoch = b.epoch
      const page = pageOf(b, target)
      if (typeof page !== 'number') return page
      const moved = await reach(b, page)
      if ('error' in moved) return moved
      // The position is the call's document's, re-acquired after the wait.
      const now = unitsAt(epoch)
      if ('error' in now) return now
      return shows(now, page) ? position(now) : movedAway(page)
    },

    where,
    slideshow,
    presentFrom,

    on(listener) {
      listeners.add(listener)
      if (!unsubscribe) {
        const b = ref.current
        seen = b ? baseline(b) : undefined
        const offHub = hub.subscribe(observe)
        const offSheets = sheets.on((e) => { if (e.type !== 'document') emit(e) })
        unsubscribe = () => { offHub(); offSheets() }
      }
      return () => {
        listeners.delete(listener)
        if (listeners.size) return
        unsubscribe?.()
        unsubscribe = undefined
      }
    },
  }
}
