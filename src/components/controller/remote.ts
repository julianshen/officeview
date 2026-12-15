/**
 * The controller for a streamed document (RemoteDocView), loaded lazily by the viewer handle's controller(). One
 * controller serves the remote viewer whichever path it shows: each call dispatches on the bridge published when it
 * starts. A units-mode view (RemoteBridge) is served here; a tiles-mode sheet (SheetBridge) by the sheet controller
 * (sheet.ts) over the same ref and hub. A call spanning a swap of documents, or of paths, is document-changed.
 *
 * Units mode: pages are units (hidden slides included). Text comes only from the server copy op of one page, the
 * same op (audited and counted) as a person's copy; `copyAllowed` is read live from the manifest after every wait.
 * Reads never move the view. The bridge is rebuilt every commit, so after each wait the controller works on the
 * current bridge of the same epoch, never on one it held across the wait.
 */
import type { RefObject } from 'react'
import type { RemoteBridge } from './remoteBridge'
import { pageRange, viewerErrorOf } from './remoteText'
import { sheetController } from './sheet'
import type { SheetBridge, SheetHost } from './sheetBridge'
import { hubOf } from './sheetHub'
import type { ViewerController, ViewerError, ViewerEvent, ViewerPosition, ViewerTarget } from './types'

/** How long a call waits for the viewer chunk to load and publish its bridge. */
const READY_MS = 2000
/** How long a move waits for the unit to become the one in view. */
const SETTLE_MS = 250

const KIND = { docx: 'document', pptx: 'slides', xlsx: 'sheets' } as const

const fail = (error: ViewerError['error'], message: string): ViewerError => ({ error, message })
const changed = () => fail('document-changed', 'the viewer opened another document during the call')
const notReady = () => fail('not-ready', 'the viewer is still loading; try again')
const unavailable = () => fail('text-unavailable', 'copying is not allowed for this document, so its text cannot be read')
const notSheets = () => fail('not-a-spreadsheet', 'this document is not a spreadsheet')
const sheetPages = () => fail('not-supported', 'this stream serves sheets as pages; use text')
const stuck = (page: number) => fail('not-moved', `the view could not move to page ${page}: the viewer has no room to scroll (a host may size it to its content)`)

type Bridge = RemoteBridge | SheetBridge

/**
 * `host` is the host's committed viewer generation: a call belongs to the viewer committed when it starts. A move in
 * flight claims the page changes it causes: the change its own scroll makes, and any change onto its page until its
 * wait ends; every other change is the person's.
 */
export function createRemoteController(ref: RefObject<Bridge | null>, host: SheetHost): ViewerController {
  const hub = hubOf(ref)
  const tiles = sheetController({ get current() { const b = ref.current; return b?.type === 'sheet' ? b : null } }, hub, host)
  const sheets = tiles.controller
  // The units half's waits, woken at each viewer notification and when the host leaves its viewer, as the sheet half's.
  const waits = new Set<() => void>()
  host.on = () => { tiles.wake(); for (const fn of [...waits]) fn() }
  const listeners = new Set<(e: ViewerEvent) => void>()
  type Claim = { epoch: number; page: number; first: boolean }
  const claims = new Set<Claim>()
  let seen: { epoch: number; page: number; presenting: boolean } | undefined
  let unsubscribe: (() => void) | undefined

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
  /** The current bridge if it still shows the document of `epoch` and, in units mode, its session has not ended. */
  const live = (epoch: number): Bridge | null => {
    const b = ref.current
    return b?.epoch === epoch && !(b.type === 'units' && b.ended()) ? b : null
  }
  /** A bridge handed across an await, re-acquired: the current bridge of the same document, or document-changed. */
  const fresh = (x: Bridge | ViewerError): Bridge | ViewerError => ('error' in x ? x : live(x.epoch) ?? changed())
  /** As fresh, for a units bridge: an epoch belongs to one bridge kind, so the same epoch is a units bridge again. */
  const again = (b: RemoteBridge): RemoteBridge | ViewerError => (live(b.epoch) as RemoteBridge | null) ?? changed()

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

  /** Scrolls the view to `page` and waits for it to be the unit in view. */
  const reach = async (b: RemoteBridge, page: number): Promise<RemoteBridge | ViewerError> => {
    const claim: Claim = { epoch: b.epoch, page, first: true }
    claims.add(claim)
    b.scrollToUnit(page)
    // The view notifies inside its own scroll, so a change it made is heard by now; any later change is this move's
    // only when it lands on its page.
    claim.first = false
    await until((x) => x?.epoch !== b.epoch || x.type !== 'units' || x.ended() || x.currentUnit() === page, SETTLE_MS)
    claims.delete(claim)
    const now = again(b)
    if ('error' in now) return now
    return now.currentUnit() === page ? now : stuck(page)
  }

  /**
   * The server copy op of one page, raced against the document going (a swap, the session's end, the host leaving
   * its viewer): the op takes no signal, so a copy still in flight then is left to settle unread.
   */
  const copy = (b: RemoteBridge, page: number): Promise<string | ViewerError> => {
    const gen = host.n
    let off = () => {}
    const gone = new Promise<ViewerError>((resolve) => {
      const check = () => { if (!live(b.epoch) || host.n !== gen) resolve(changed()) }
      const unhub = hub.subscribe(check)
      waits.add(check)
      off = () => { unhub(); waits.delete(check) }
    })
    const reading = b.copy(pageRange(b.units(), page)).catch(viewerErrorOf)
    return Promise.race([reading, gone]).finally(() => off())
  }

  const where = (): ViewerPosition => {
    const b = ref.current
    if (b?.type === 'sheet') return sheets.where()
    if (!b) return { kind: 'document', page: 0, count: 0, presenting: false }
    return { kind: KIND[b.kind()], page: b.currentUnit(), count: b.units().length, presenting: b.presenting() }
  }

  const baseline = (b: Bridge) => ({ epoch: b.epoch, page: b.type === 'units' ? b.currentUnit() : 0, presenting: b.type === 'units' && b.presenting() })
  const emit = (e: ViewerEvent) => { for (const fn of [...listeners]) fn(e) }
  /**
   * The viewer went away (unmounted, or the host switched to another path): its document is over for this controller.
   * Checked after the commit, so a remount that republishes at once is not a departure.
   */
  const departed = () => {
    if (ref.current || !seen) return
    seen = undefined
    claims.clear()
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
      emit({ type: 'document', source: 'user' })
      return
    }
    if (b.type === 'sheet') return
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
      if (b.type === 'sheet') return sheets.outline()
      // No titles or headings: the wire has none, and reading them would spend the session's copy quota.
      return { kind: KIND[b.kind()], count: b.units().length, copyAllowed: b.copyAllowed() }
    },

    async text(target, opts = {}) {
      const b = fresh(await ready())
      if ('error' in b) return b
      if (b.type === 'sheet') return sheets.text(target, opts)
      if (!b.copyAllowed()) return unavailable()
      const page = pageOf(b, target)
      if (typeof page !== 'number') return page
      const got = await copy(b, page)
      // Whatever the op answered, a document gone or copying turned off meanwhile answers first.
      const now = again(b)
      if ('error' in now) return now
      if (!now.copyAllowed()) return unavailable()
      if (typeof got !== 'string') return got
      if (opts.reveal) {
        const moved = await reach(now, page)
        if ('error' in moved) return moved
        if (!moved.copyAllowed()) return unavailable()
      }
      return { text: got }
    },

    async cells(sheet, range, opts) {
      const b = fresh(await ready())
      if ('error' in b) return b
      if (b.type === 'sheet') return sheets.cells(sheet, range, opts)
      return KIND[b.kind()] === 'sheets' ? sheetPages() : notSheets()
    },

    async search(query, opts) {
      const b = fresh(await ready())
      if ('error' in b) return b
      if (b.type === 'sheet') return sheets.search(query, opts)
      return fail('not-ready', 'search arrives in the next task')
    },

    async showMatch(n) {
      const b = fresh(await ready())
      if ('error' in b) return b
      if (b.type === 'sheet') return sheets.showMatch(n)
      return fail('not-ready', 'search arrives in the next task')
    },

    clearSearch() {
      if (ref.current?.type === 'sheet') sheets.clearSearch()
    },

    async goTo(target) {
      const b = fresh(await ready())
      if ('error' in b) return b
      if (b.type === 'sheet') return sheets.goTo(target)
      const page = pageOf(b, target)
      if (typeof page !== 'number') return page
      const now = await reach(b, page)
      return 'error' in now ? now : where()
    },

    where,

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
