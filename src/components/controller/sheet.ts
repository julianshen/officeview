/**
 * The controller for InteractiveSheetDoc (in-memory and worker-backed sheets), loaded lazily by the viewer
 * handle's controller(). It acts only through the viewer's published SheetBridge, so what it does is what a
 * person would see. Every call belongs to the document it started on: a swap mid-call resolves document-changed.
 */
import type { RefObject } from 'react'
import { formatA1 } from '../../xlsx/view/coordinates'
import type { SheetBridge } from './bridge'
import { hubOf } from './sheetHub'
import type { ViewerController, ViewerError, ViewerEvent, ViewerPosition } from './types'

/** How long a call waits for the viewer chunk to load and publish its bridge. */
const READY_MS = 2000

const fail = (error: ViewerError['error'], message: string): ViewerError => ({ error, message })
const changed = () => fail('document-changed', 'the viewer opened another document during the call')
const notReady = () => fail('not-ready', 'the viewer is still loading; try again')
const later = () => fail('not-supported', 'the interactive sheet viewer does not offer this call yet')

export function createSheetController(ref: RefObject<SheetBridge | null>): ViewerController {
  const hub = hubOf(ref)
  const listeners = new Set<(e: ViewerEvent) => void>()
  // Whether this controller ever saw its viewer: a missing bridge afterwards means the viewer unmounted.
  let attached = !!ref.current

  /** The current bridge, waiting up to READY_MS for the first one while the viewer chunk loads. */
  const ready = async (): Promise<SheetBridge | ViewerError> => {
    const b = ref.current ?? (attached ? null : await new Promise<SheetBridge | null>((resolve) => {
      let off = () => {}
      const done = () => { clearTimeout(timer); off(); resolve(ref.current) }
      const timer = setTimeout(done, READY_MS)
      off = hub.subscribe(() => { if (ref.current) done() })
    }))
    if (b) { attached = true; return b }
    return attached ? changed() : notReady()
  }

  const where = (): ViewerPosition => {
    const b = ref.current
    if (!b) return { kind: 'sheets', page: 0, count: 0, presenting: false }
    const sheets = b.sheets(), active = b.activeSheet()
    const page = Math.max(0, sheets.findIndex((s) => s.id === active))
    const at: ViewerPosition = { kind: 'sheets', page, count: sheets.length, presenting: false }
    const sheet = sheets[page]?.name
    if (sheet !== undefined) at.sheet = sheet
    const cell = b.activeCell()
    if (cell) at.cell = formatA1(cell)
    return at
  }

  return {
    async outline() {
      const b = await ready()
      if ('error' in b) return b
      const sheets = b.sheets().map((s) => s.name)
      return { kind: 'sheets', count: sheets.length, sheets, copyAllowed: b.copyAllowed() }
    },
    async text() { return later() },
    async cells() { return later() },
    async search() { return later() },
    async showMatch() { return later() },
    clearSearch() { ref.current?.setQuery('') },
    async goTo() { return later() },
    where,
    on(listener) {
      listeners.add(listener)
      return () => { listeners.delete(listener) }
    },
  }
}
