/**
 * The controller for LegacyOfficeDoc (docx/odt/rtf, pptx, paged xlsx), loaded
 * lazily by the viewer handle's controller(). It acts only through the
 * viewer's own state (find query, active match, page tracking), so what it
 * does is what a person would see, and it never moves the view on a read.
 * Every call belongs to the document it started on: a swap mid-call resolves
 * document-changed.
 */
import type { RefObject } from 'react'
import { findMatches, type SearchMatch, type TextIndex } from '../../core/search'
import { textForRange } from '../../core/selection'
import type { DocxDocument } from '../../docx/types'
import type { PptxDocument, PptxShape } from '../../pptx/types'
import type { XlsxDocument } from '../../xlsx/types'
import type { LocalDocSource } from '../OfficeDoc'
import type { LegacyBridge } from './bridge'
import { rangeOf, readCells } from './cells'
import { around, DEFAULT_LIMIT } from './find'
import { viewerShow } from './show'
import { pptxPackageHandle } from '../../pptx/parse'
import type { ViewerController, ViewerError, ViewerEvent, ViewerKind, ViewerMatch, ViewerOutline, ViewerPosition, ViewerShow, ViewerTarget } from './types'

/** How long a call waits for the viewer to lay out pages and load its chrome. */
const READY_MS = 2000
/**
 * How long a move waits for the viewer to show it before asking whether it can. Past this, a move that the view
 * has made but not yet reported (a busy device) waits on, up to READY_MS; one the view cannot make is not-moved.
 */
const SETTLE_MS = 250
/**
 * Within this window after a controller move, the first page change is the controller's (a revealed match can
 * settle on a neighbouring page), and so is any change onto the page it asked for.
 */
const SOURCE_MS = 1000

const fail = (error: ViewerError['error'], message: string): ViewerError => ({ error, message })
const changed = () => fail('document-changed', 'the viewer opened another document during the call')
const notReady = () => fail('not-ready', 'the viewer is still loading; try again')
const stuck = (page: number) => fail('not-moved', `the view could not move to page ${page}: the viewer has no room to scroll (a host may size it to its content)`)
const unavailable = () => fail('text-unavailable', 'copying is not allowed for this document, so its text cannot be read')
const notSheets = () => fail('not-a-spreadsheet', 'this document is not a spreadsheet')

const kindOf = (doc: LocalDocSource): ViewerKind => ('slides' in doc ? 'slides' : 'sections' in doc ? 'document' : 'sheets')
const squash = (s: string) => s.replace(/\s+/g, ' ').trim()

function headings(doc: DocxDocument): Array<{ level: number; text: string }> {
  const out: Array<{ level: number; text: string }> = []
  for (const section of doc.sections) {
    for (const block of section.blocks) {
      // outlineLevel already folds in the paragraph style's level; 9 is Word's body text level.
      const level = block.kind === 'p' ? block.paragraph.outlineLevel : undefined
      if (block.kind !== 'p' || level === undefined || level < 0 || level > 8) continue
      const text = squash(block.paragraph.runs.map((r) => r.text).join(''))
      if (text) out.push({ level: level + 1, text })
    }
  }
  return out
}

function titleOf(shapes: readonly PptxShape[]): string {
  for (const shape of shapes) {
    const type = shape.placeholder?.type
    if ((type === 'title' || type === 'ctrTitle') && shape.textBody) {
      const text = squash(shape.textBody.paragraphs.map((p) => p.runs.map((r) => r.text).join('')).join(' '))
      if (text) return text
    }
    const nested = shape.children ? titleOf(shape.children) : ''
    if (nested) return nested
  }
  return ''
}

const titles = (deck: PptxDocument) => deck.slides.flatMap((s, slide) => {
  const text = titleOf(s.shapes)
  return text ? [{ slide, text }] : []
})

/** The match's own line, centred on the match. */
const snippet = (index: TextIndex, m: SearchMatch) => around(index.pages[m.pageIndex]?.lines[m.lineIndex]?.text ?? '', m.start, m.end)

/**
 * `subscribe` is the viewer's own listener set, stable for the viewer's life: a listener added before the
 * viewer publishes its bridge, or between commits, still hears every later commit.
 */
export function createLegacyController(ref: RefObject<LegacyBridge | null>, subscribe: LegacyBridge['subscribe']): ViewerController {
  const listeners = new Set<(e: ViewerEvent) => void>()
  type Asked = { page: number; at: number; first: boolean; pendingEpoch?: number }
  let asked: Asked | undefined
  const move = (page: number): Asked => ({ page, at: Date.now(), first: true })
  let searched: { epoch: number; query: string; caseSensitive: boolean; found: SearchMatch[] } | undefined
  // The epoch of a clearSearch that emptied a query: the next search event, if it is that clear, is the controller's.
  let cleared: number | undefined
  let seen: { presenting: boolean; epoch: number; page: number; matches: SearchMatch[]; search: string } | undefined
  let unsubscribe: (() => void) | undefined
  // Whether this controller ever saw its viewer: a missing bridge afterwards means the viewer unmounted.
  let attached = !!ref.current

  /**
   * Resolves once `ok` holds (now or at a viewer notification), the bridge is gone, or after `ms`. It hands back no
   * bridge: the caller re-acquires the current one when it resumes.
   */
  const until = (ok: (b: LegacyBridge) => boolean, ms: number): Promise<{ heard: boolean }> => new Promise((resolve) => {
    const first = ref.current
    // `heard`: the viewer notified (committed) at least once during the wait.
    let heard = false
    if (!first || ok(first)) return resolve({ heard })
    let off = () => {}
    const done = () => { clearTimeout(timer); off(); resolve({ heard }) }
    const timer = setTimeout(done, ms)
    off = subscribe(() => { heard = true; const b = ref.current; if (!b || ok(b)) done() })
  })

  /** The bridge for a call that started at `epoch`, once pages are laid out (and page tracking loaded, for a move). */
  const ready = async (epoch: number | undefined, move: boolean): Promise<LegacyBridge | ViewerError> => {
    if (ref.current) attached = true
    await until((x) => x.epoch !== epoch || (x.pageCount() > 0 && (!move || x.tracking())), READY_MS)
    const b = ref.current
    // A bridge gone (unmount, before or during the call) ends the document the controller was showing.
    if (!b) return attached ? changed() : notReady()
    if (b.epoch !== epoch) return changed()
    return b.pageCount() > 0 && (!move || b.tracking()) ? b : notReady()
  }
  const live = (b: LegacyBridge) => (ref.current?.epoch === b.epoch ? ref.current : null)
  /** A bridge handed across an await, re-acquired: the current bridge of the same document, or document-changed. */
  const fresh = (x: LegacyBridge | ViewerError): LegacyBridge | ViewerError => ('error' in x ? x : live(x) ?? changed())

  /** The page of a sheet, by name or 0-based index: one page per sheet. */
  const sheetPage = (b: LegacyBridge, sheet: string | number): number | ViewerError => {
    if (kindOf(b.document) !== 'sheets') return notSheets()
    const names = (b.document as XlsxDocument).sheets.map((s) => s.name)
    const n = typeof sheet === 'number' ? sheet : names.indexOf(sheet)
    if (!Number.isInteger(n) || n < 0 || n >= names.length || n >= b.pageCount()) return fail('no-such-sheet', `sheet ${typeof sheet === 'number' ? sheet : `"${sheet}"`} does not exist; sheets are ${names.map((x) => `"${x}"`).join(', ')} (0 to ${names.length - 1})`)
    return n
  }
  const sheetName = (b: LegacyBridge, page: number) => kindOf(b.document) === 'sheets' ? (b.document as XlsxDocument).sheets[page]?.name : undefined

  const pageOf = (b: LegacyBridge, t: ViewerTarget): number | ViewerError => {
    if ('sheet' in t) return sheetPage(b, t.sheet)
    const n = 'page' in t ? t.page : 'slide' in t && kindOf(b.document) === 'slides' ? t.slide : undefined
    if (n === undefined) return fail('not-supported', `this viewer shows ${kindOf(b.document) === 'sheets' ? 'sheet pages' : 'pages'}; use { page }`)
    const count = b.pageCount()
    if (!Number.isInteger(n) || n < 0 || n >= count) return fail('no-such-page', `page ${n} does not exist; pages are 0 to ${count - 1}`)
    return n
  }
  /** Moves the view to `page` and waits for page tracking to report it there. */
  const reach = async (b: LegacyBridge, page: number): Promise<LegacyBridge | ViewerError> => {
    const own = move(page)
    own.pendingEpoch = b.epoch
    asked = own
    try {
      b.goTo(page)
      const reached = (x: LegacyBridge) => x.epoch !== b.epoch || x.current() === page
      await until(reached, SETTLE_MS)
      // The scroll position already shows the page and tracking has not reported it yet: the viewer is busy, not stuck.
      const late = live(b)
      if (late && late.current() !== page && late.viewPage() === page) await until(reached, READY_MS - SETTLE_MS)
      const now = live(b)
      if (!now) return changed()
      return now.current() === page ? now : stuck(page)
    } finally {
      own.pendingEpoch = undefined
    }
  }

  /**
   * The person's query replaced the controller's mid-call: the view moves that follow are theirs. A call drops only
   * its own move; a later call's stays.
   */
  const lost = (b: LegacyBridge, own: Asked | undefined) => {
    if (own && asked === own) asked = undefined
    return fail('search-changed', `the find query was changed to "${b.query()}" during the call; search again`)
  }

  const where = (): ViewerPosition => {
    const b = ref.current
    if (!b) return { kind: 'document', page: 0, count: 0, presenting: false }
    // A local show counts deck slides, as the viewer's pages do.
    const show = b.show()
    const at: ViewerPosition = { kind: kindOf(b.document), page: show ? show.slideIndex : b.current(), count: b.pageCount(), presenting: !!show }
    const sheet = sheetName(b, at.page)
    if (sheet !== undefined) at.sheet = sheet
    return at
  }

  const baseline = (b: LegacyBridge) => ({ presenting: !!b.show(), epoch: b.epoch, page: b.current(), matches: b.matches(), search: `${b.matches().length}:${b.query()}` })
  const emit = (e: ViewerEvent) => { for (const fn of [...listeners]) fn(e) }
  /**
   * The viewer went away (unmounted, or the host switched to another viewer path): its document is over for this
   * controller. Checked after the commit, so a StrictMode remount that republishes at once is not a departure.
   */
  const departed = () => {
    if (ref.current || !seen) return
    seen = undefined
    asked = searched = undefined
    cleared = undefined
    emit({ type: 'document', source: 'user' })
  }
  const observe = () => {
    const b = ref.current
    if (!b) { if (seen) queueMicrotask(departed); return }
    attached = true
    // The first bridge seen is the baseline: nothing before it is news.
    if (!seen) { seen = baseline(b); return }
    if (!!b.show() !== seen.presenting) {
      seen.presenting = !!b.show()
      emit({ type: 'slideshow', state: seen.presenting ? 'started' : 'ended' })
    }
    if (b.epoch !== seen.epoch) {
      seen.epoch = b.epoch
      emit({ type: 'document', source: 'user' })
    }
    const page = b.current()
    if (b.tracking() && page !== seen.page) {
      seen.page = page
      // Tracking can report a successful move after the usual attribution window.
      // Keep only its exact target while reach is still waiting on this document.
      const mine = asked && (
        (asked.pendingEpoch === b.epoch && asked.page === page) ||
        (Date.now() - asked.at < SOURCE_MS && (asked.first || asked.page === page))
      )
      if (asked) asked.first = false
      emit({ type: 'navigate', page, source: mine ? 'controller' : 'user' })
    }
    // The viewer publishes matches only for its current query, so a new list is a settled search.
    const matches = b.matches()
    if (matches === seen.matches) return
    seen.matches = matches
    const query = b.query(), key = `${matches.length}:${query}`
    if (key === seen.search) return
    seen.search = key
    const mine = query ? searched && searched.epoch === b.epoch && searched.query === query : cleared === b.epoch
    cleared = undefined
    emit({ type: 'search', query, total: matches.length, source: mine ? 'controller' : 'user' })
  }

  // One ViewerShow per session, so a caller holding it and one asking again see the same show.
  const sessions = new WeakMap<object, ViewerShow>()
  const slideshow = (): ViewerShow | null => {
    const b = ref.current, session = b?.show()
    if (!b || !session) return null
    let show = sessions.get(session)
    if (!show) {
      const epoch = b.epoch
      // The session counts deck slides; its play order leaves out hidden slides and slides outside the show's range.
      show = viewerShow({
        session,
        page: (i) => i,
        index: (page) => (session.state.order.includes(page) ? page : -1),
        state: () => {
          const now = ref.current
          return now?.epoch !== epoch ? 'changed' : now.show() !== session ? 'ended' : 'live'
        },
      })
      sessions.set(session, show)
    }
    return show
  }

  const presentFrom = (page: number): number | ViewerError => {
    const b = ref.current
    if (!b) return attached ? changed() : notReady()
    if (kindOf(b.document) !== 'slides') return fail('not-supported', 'only a presentation can be shown as a slideshow')
    const count = b.pageCount()
    if (count === 0) return notReady()
    if (!Number.isInteger(page) || page < 0 || page >= count) return fail('no-such-page', `page ${page} does not exist; pages are 0 to ${count - 1}`)
    return page
  }

  return {
    async outline() {
      const first = fresh(await ready(ref.current?.epoch, false))
      if ('error' in first) return first
      const hidden = kindOf(first.document) === 'slides' ? await hiddenSlides(first.document as PptxDocument) : undefined
      // Everything below is read from the bridge as it is after the last await, the copy permission included.
      const b = fresh(first)
      if ('error' in b) return b
      const doc = b.document, kind = kindOf(doc), copy = b.copyAllowed()
      const out: ViewerOutline = { kind, count: b.pageCount(), copyAllowed: copy }
      if (hidden) out.hidden = hidden
      if (kind === 'sheets') out.sheets = (doc as XlsxDocument).sheets.map((s) => s.name)
      if (copy && kind === 'slides') out.titles = titles(doc as PptxDocument)
      if (copy && kind === 'document') out.headings = headings(doc as DocxDocument)
      return out
    },

    async text(target, opts = {}) {
      const b = fresh(await ready(ref.current?.epoch, !!opts.reveal))
      if ('error' in b) return b
      if (!b.copyAllowed()) return unavailable()
      const page = pageOf(b, target)
      if (typeof page !== 'number') return page
      const index = await b.ensureIndex()
      const now = live(b)
      if (!now) return changed()
      if (!now.copyAllowed()) return unavailable()
      const lines = index.pages[page]?.lines ?? []
      const last = lines[lines.length - 1]
      const text = last
        ? textForRange(index, { start: { pageIndex: page, lineIndex: 0, charIndex: 0 }, end: { pageIndex: page, lineIndex: lines.length - 1, charIndex: last.text.length } })
        : ''
      if (opts.reveal) {
        const moved = fresh(await reach(now, page))
        if ('error' in moved) return moved
        if (!moved.copyAllowed()) return unavailable()
      }
      return { text }
    },

    async cells(sheet, range, opts = {}) {
      const b = fresh(await ready(ref.current?.epoch, !!opts.reveal))
      if ('error' in b) return b
      if (kindOf(b.document) !== 'sheets') return notSheets()
      if (!b.copyAllowed()) return unavailable()
      const page = sheetPage(b, sheet)
      if (typeof page !== 'number') return page
      const rect = rangeOf(range)
      if (!rect) return fail('bad-range', `"${range}" is not an A1 cell or range such as B2 or A1:C10`)
      const read = readCells((b.document as XlsxDocument).sheets[page], rect)
      if (opts.reveal) {
        const moved = fresh(await reach(b, page))
        if ('error' in moved) return moved
        if (!moved.copyAllowed()) return unavailable()
      }
      return read
    },

    async search(query, opts = {}) {
      if (!query.trim()) return fail('empty-query', 'the query is empty')
      // The find state when the call starts: a query the person commits before the call writes is theirs.
      const start = ref.current
      const before = start?.query(), beforeCase = start?.caseSensitive()
      const b = fresh(await ready(start?.epoch, false))
      if ('error' in b) return b
      const index = await b.ensureIndex()
      let now = live(b)
      if (!now) return changed()
      // A query the person typed while the viewer readied or the index was built is theirs: never overwrite it.
      if (now.query() !== before || now.caseSensitive() !== beforeCase) return fail('search-changed', `the find query was changed to "${now.query()}" during the search; search again`)
      const caseSensitive = !!opts.caseSensitive
      const found = findMatches(index, query, { caseSensitive })
      searched = { epoch: b.epoch, query, caseSensitive, found }
      if (now.query() !== query || now.caseSensitive() !== caseSensitive) {
        const prior = now.query()
        // The viewer reveals the first match: a page change that follows is the controller's.
        const own = found.length ? (asked = move(found[0].pageIndex)) : undefined
        now.setQuery(query, caseSensitive)
        // The viewer resets its active match when its matches for the query arrive: wait for them (a new list
        // after the first commit that shows the query), so a following showMatch is not undone. A query that is
        // neither ours nor the one before it, or any other query once ours was shown, is the person's.
        let shown: SearchMatch[] | undefined
        await until((x) => {
          if (x.epoch !== b.epoch) return true
          if (x.query() !== query || x.caseSensitive() !== caseSensitive) return shown !== undefined || x.query() !== prior
          shown ??= x.matches()
          return x.matches() !== shown
        }, READY_MS)
        now = live(b)
        if (!now) return changed()
        if (now.query() !== query || now.caseSensitive() !== caseSensitive) return lost(now, own)
      }
      const copy = now.copyAllowed()
      const matches = found.slice(0, Math.max(0, opts.limit ?? DEFAULT_LIMIT)).map((m, i): ViewerMatch => {
        const match: ViewerMatch = { index: i, page: m.pageIndex }
        const sheet = sheetName(now, m.pageIndex)
        if (sheet !== undefined) match.sheet = sheet
        if (copy) match.snippet = snippet(index, m)
        return match
      })
      return { query, total: found.length, matches }
    },

    async showMatch(n) {
      const b = fresh(await ready(ref.current?.epoch, false))
      if ('error' in b) return b
      if (!searched) return fail('no-such-match', 'there is no search to show a match from; call search first')
      if (searched.epoch !== b.epoch) return changed()
      if (b.query() !== searched.query || b.caseSensitive() !== searched.caseSensitive) return fail('search-changed', `the find query is now "${b.query()}", not the one searched; search again`)
      const m = Number.isInteger(n) ? searched.found[n] : undefined
      if (!m) return fail('no-such-match', `match ${n} does not exist; matches are 0 to ${searched.found.length - 1}`)
      // Find the same match in the viewer's own list (a page re-layout may have rebuilt it).
      const at = (v: SearchMatch) => v.pageIndex === m.pageIndex && v.lineIndex === m.lineIndex && v.start === m.start
      const i = b.matches().findIndex(at)
      if (i < 0) return fail('search-changed', 'the viewer no longer lists that match; search again')
      const own = asked = move(m.pageIndex)
      b.setActive(i)
      const { query, caseSensitive } = searched
      const same = (x: LegacyBridge) => x.query() === query && x.caseSensitive() === caseSensitive
      // The requested match by identity, never by index: the list may be another search's by now.
      const shown = (x: LegacyBridge) => { const v = x.matches().find(at); return !!v && x.matchInView(v) }
      const settled = (x: LegacyBridge) => x.epoch !== b.epoch || !same(x) || shown(x)
      // Making a match active always commits. No commit yet means the viewer has not acted on it: busy, not stuck.
      const { heard } = await until(settled, SETTLE_MS)
      if (!heard) await until(settled, READY_MS - SETTLE_MS)
      const now = live(b)
      if (!now) return changed()
      if (!same(now)) return lost(now, own)
      return shown(now) ? { page: m.pageIndex } : stuck(m.pageIndex)
    },

    clearSearch() {
      searched = undefined
      const b = ref.current
      if (!b) return
      cleared = b.query() ? b.epoch : undefined
      b.setQuery('')
    },

    async goTo(target) {
      const b = fresh(await ready(ref.current?.epoch, true))
      if ('error' in b) return b
      const page = pageOf(b, target)
      if (typeof page !== 'number') return page
      const now = fresh(await reach(b, page))
      return 'error' in now ? now : where()
    },

    where,
    slideshow,
    presentFrom,

    on(listener) {
      listeners.add(listener)
      if (!unsubscribe) {
        const b = ref.current
        seen = b ? baseline(b) : undefined
        unsubscribe = subscribe(observe)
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

const hiddenOf = new WeakMap<PptxDocument, Promise<number[] | undefined>>()
/** Diagnostics that mean a slide's hidden flag could not be read. */
const UNREAD = new Set(['no-package', 'slide-root'])

/**
 * The 0-based slides a deck hides (`<p:sld show="0">`), read from the slide roots as the show reads them. A complete
 * read is kept for the deck; a read that failed, or could not read every slide root, answers [] for this call only.
 */
async function hiddenSlides(doc: PptxDocument): Promise<number[]> {
  let read = hiddenOf.get(doc)
  if (!read) {
    read = Promise.all([import('../../slideshow/read/deck'), import('../../slideshow/diagnostics')])
      .then(([deck, diagnostics]) => deck.readShowIndex(doc, pptxPackageHandle(doc), diagnostics.createDiagnosticSink()))
      .then((index) => (index.diagnostics.some((d) => UNREAD.has(d.code)) ? undefined : index.slides.flatMap((slide, i) => (slide.hidden ? [i] : []))))
      .catch(() => undefined)
    hiddenOf.set(doc, read)
  }
  const hidden = await read
  if (!hidden && hiddenOf.get(doc) === read) hiddenOf.delete(doc)
  return hidden ?? []
}
