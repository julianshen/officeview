/**
 * The controller for InteractiveSheetDoc (in-memory and worker-backed sheets), loaded lazily by the viewer
 * handle's controller(). It acts only through the viewer's published SheetBridge, so what it does is what a
 * person would see. Every call belongs to the document it started on: a swap mid-call resolves document-changed.
 * The bridge is rebuilt every commit and its methods close over that commit's state, so after each wait the
 * controller works on the current bridge of the same epoch, never on one it held across the wait.
 */
import type { RefObject } from 'react'
import { formatA1 } from '../../xlsx/view/coordinates'
import type { SheetBridge } from './bridge'
import { CELLS_MAX, rangeOf, rangeText } from './cells'
import { hubOf } from './sheetHub'
import type { ViewerCells, ViewerController, ViewerError, ViewerEvent, ViewerPosition, ViewerTarget } from './types'

/** How long a call waits for the viewer chunk to load and publish its bridge. */
const READY_MS = 2000
/** How long a move waits for the sheet to show or the cell to come into view. */
const SETTLE_MS = 2000

const fail = (error: ViewerError['error'], message: string): ViewerError => ({ error, message })
const changed = () => fail('document-changed', 'the viewer opened another document during the call')
const notReady = () => fail('not-ready', 'the viewer is still loading; try again')
const unavailable = () => fail('text-unavailable', 'copying is not allowed for this document, so its text cannot be read')
const later = () => fail('not-supported', 'the interactive sheet viewer does not offer this call yet')

export function createSheetController(ref: RefObject<SheetBridge | null>): ViewerController {
  const hub = hubOf(ref)
  const listeners = new Set<(e: ViewerEvent) => void>()
  // Whether this controller ever saw its viewer: a missing bridge afterwards means the viewer unmounted.
  let attached = !!ref.current
  // The sheet the controller last asked to show: the next tab change onto it is the controller's.
  let asked: { epoch: number; id: string } | undefined
  let seen: { epoch: number; active: string } | undefined
  let unsubscribe: (() => void) | undefined

  /** Resolves at the first viewer notification where `ok` holds for the current bridge (or null), or after `ms`. */
  const until = (ok: (b: SheetBridge | null) => boolean, ms: number): Promise<void> => new Promise((resolve) => {
    if (ok(ref.current)) return resolve()
    let off = () => {}
    const done = () => { clearTimeout(timer); off(); resolve() }
    const timer = setTimeout(done, ms)
    off = hub.subscribe(() => { if (ok(ref.current)) done() })
  })

  /** The current bridge, waiting up to READY_MS for the first one while the viewer chunk loads. */
  const ready = async (): Promise<SheetBridge | ViewerError> => {
    if (!ref.current && !attached) await until((b) => !!b, READY_MS)
    const b = ref.current
    if (b) { attached = true; return b }
    return attached ? changed() : notReady()
  }
  /** The current bridge if it still shows the document of `epoch`. */
  const live = (epoch: number) => (ref.current?.epoch === epoch ? ref.current : null)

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
    const mine = asked = { epoch, id }
    b.activate(id)
    await until((x) => x?.epoch !== epoch || x.activeSheet() === id, SETTLE_MS)
    // A listener heard the change inside the notify that ended the wait; any later change is not this move's.
    if (asked === mine) asked = undefined
    const now = live(epoch)
    if (!now) return changed()
    return now.activeSheet() === id ? now : fail('not-moved', 'the sheet could not be shown')
  }

  /** Shows sheet `id` and brings the cell into view; a hidden cell, or a sheet the person left meanwhile, is not-moved. */
  const reveal = async (epoch: number, id: string, row: number, col: number): Promise<SheetBridge | ViewerError> => {
    const b = await show(epoch, id)
    if ('error' in b) return b
    if (!b.cellInView(id, row, col)) {
      b.reveal(id, row, col)
      await until((x) => x?.epoch !== epoch || x.cellInView(id, row, col), SETTLE_MS)
    }
    const now = live(epoch)
    if (!now) return changed()
    return now.cellInView(id, row, col) ? now : fail('not-moved', `the view could not bring ${formatA1({ row, col })} into view (it may be hidden)`)
  }

  /** Reads through the bridge; resolves document-changed (and aborts the read) as soon as the document goes. */
  const read = async (b: SheetBridge, id: string, rect: { top: number; left: number; bottom: number; right: number }): Promise<Awaited<ReturnType<SheetBridge['readCells']>> | ViewerError> => {
    if (!live(b.epoch)) return changed()
    const abort = new AbortController()
    let off = () => {}
    const gone = new Promise<ViewerError>((resolve) => {
      off = hub.subscribe(() => { if (!live(b.epoch)) { abort.abort(); resolve(changed()) } })
    })
    const reading = b.readCells(id, rect, CELLS_MAX, abort.signal).catch((e: unknown): ViewerError => {
      if (abort.signal.aborted || !live(b.epoch)) return changed()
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

  const emit = (e: ViewerEvent) => { for (const fn of [...listeners]) fn(e) }
  const observe = () => {
    const b = ref.current
    if (!b) return
    if (!seen) { seen = { epoch: b.epoch, active: b.activeSheet() }; return }
    if (b.epoch !== seen.epoch) {
      seen = { epoch: b.epoch, active: b.activeSheet() }
      asked = undefined
      emit({ type: 'document', source: 'user' })
      return
    }
    const active = b.activeSheet()
    if (active === seen.active) return
    seen.active = active
    const index = b.sheets().findIndex((s) => s.id === active)
    if (index < 0) return
    const mine = asked?.epoch === b.epoch && asked.id === active
    asked = undefined
    emit({ type: 'navigate', page: index, source: mine ? 'controller' : 'user' })
  }

  const targetSheet = (t: ViewerTarget): string | number | ViewerError => {
    if ('sheet' in t) return t.sheet
    if ('page' in t) return t.page
    return fail('not-supported', 'this viewer shows sheets; use { sheet } or { page }')
  }

  return {
    async outline() {
      const b = await ready()
      if ('error' in b) return b
      const sheets = b.sheets().map((s) => s.name)
      return { kind: 'sheets', count: sheets.length, sheets, copyAllowed: b.copyAllowed() }
    },

    async text() {
      const b = await ready()
      if ('error' in b) return b
      if (!b.copyAllowed()) return unavailable()
      return fail('not-supported', 'an interactive sheet has no page text; read it with cells(sheet, range)')
    },

    async cells(sheet, range, opts = {}) {
      const b = await ready()
      if ('error' in b) return b
      if (!b.copyAllowed()) return unavailable()
      const target = sheetOf(b, sheet)
      if ('error' in target) return target
      const r = rangeOf(range)
      if (!r) return fail('bad-range', `"${range}" is not an A1 cell or range such as B2 or A1:C10`)
      const got = await read(b, target.id, { top: r.r0, left: r.c0, bottom: r.r1, right: r.c1 })
      if ('error' in got) return got
      const now = live(b.epoch)
      if (!now) return changed()
      if (!now.copyAllowed()) return unavailable()
      const out: ViewerCells = { sheet: target.name, range: rangeText(r), cells: got.cells.map((c) => ({ ref: formatA1(c), text: c.text })), truncated: got.truncated }
      if (got.unavailable?.length) out.unavailable = got.unavailable.map((c) => formatA1(c))
      if (opts.reveal) {
        const moved = await reveal(b.epoch, target.id, r.r0, r.c0)
        if ('error' in moved) return moved
        if (!moved.copyAllowed()) return unavailable()
      }
      return out
    },

    async search() { return later() },
    async showMatch() { return later() },
    clearSearch() { ref.current?.setQuery('') },

    async goTo(t) {
      const b = await ready()
      if ('error' in b) return b
      const sheet = targetSheet(t)
      if (typeof sheet === 'object') return sheet
      const target = sheetOf(b, sheet)
      if ('error' in target) return target
      const now = await show(b.epoch, target.id)
      return 'error' in now ? now : where()
    },

    where,

    on(listener) {
      listeners.add(listener)
      if (!unsubscribe) {
        const b = ref.current
        seen = b ? { epoch: b.epoch, active: b.activeSheet() } : undefined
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
}
