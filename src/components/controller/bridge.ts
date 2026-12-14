/**
 * What LegacyOfficeDoc hands its lazy controller: a plain object of closures,
 * replaced every commit. Types only, so the eager viewer pays nothing for it.
 */
import type { SearchMatch, TextIndex } from '../../core/search'
import type { LocalDocSource } from '../OfficeDoc'

export interface LegacyBridge {
  /** Bumps when the document (its render owner) changes. */
  epoch: number
  /** The controller derives the kind (document, slides, sheets) from it. */
  document: LocalDocSource
  copyAllowed(): boolean
  pageCount(): number
  current(): number
  /** False until the lazy chrome has published page tracking. */
  tracking(): boolean
  goTo(page: number): void
  ensureIndex(): Promise<TextIndex>
  query(): string
  /** Whether the find state matches case; true only after a case-sensitive controller search. */
  caseSensitive(): boolean
  /** Sets the find query; the find bar resets case-sensitivity to off. */
  setQuery(q: string, caseSensitive?: boolean): void
  matches(): SearchMatch[]
  /** Makes match i active and brings it into view, even when it already was active. */
  setActive(i: number): void
  /** Whether the match is inside the viewport now; false until page tracking is published. */
  matchInView(m: SearchMatch): boolean
  presenting(): boolean
  /** Called after each commit and each page tracking change. */
  subscribe(fn: () => void): () => void
}

/**
 * The host's committed sheet viewer generation (OfficeDoc): `n` moves when the document changes or the sheet viewer
 * leaves (unmount, or the paged viewer instead), before any new bridge publishes; `up` says whether the sheet path is
 * committed; `on` is the controller's wake-up. A call that waits for the first bridge is bound to it.
 */
export interface SheetHost { n: number; up?: boolean; on?: () => void }

/**
 * What InteractiveSheetDoc hands its lazy controller, replaced every commit. Sheet ids are the viewer's
 * (`sheetIdOf`); rows and columns are 0-based source coordinates.
 */
export interface SheetBridge {
  /** Bumps when the document or its source changes. */
  epoch: number
  sheets(): Array<{ id: string; name: string }>
  activeSheet(): string
  /** Same path as a tab click. */
  activate(id: string): void
  activeCell(): { row: number; col: number } | undefined
  copyAllowed(): boolean
  /**
   * Displayed text of non-empty visible cells in rect, row-major; `unavailable` lists visible formula cells whose value
   * is unavailable (present only when there are some). Both count toward `max`. In-memory and worker-backed alike.
   * The text is read whatever copy permission is: the caller checks it.
   */
  readCells(id: string, rect: { top: number; left: number; bottom: number; right: number }, max: number, signal: AbortSignal): Promise<{ cells: Array<{ row: number; col: number; text: string }>; unavailable?: Array<{ row: number; col: number }>; truncated: boolean }>
  /**
   * Whether readCells of sheet `id` formats as the painter does now: a worker-backed sheet's table and pivot styles have
   * loaded (asking starts their load). Always true in memory.
   */
  stylesReady(id: string): boolean
  /** Brings a cell into view on the active sheet (the Go To path, without selecting hidden targets). */
  reveal(id: string, row: number, col: number): void
  cellInView(id: string, row: number, col: number): boolean
  query(): string
  /**
   * Counts the find query edits, the find bar's and setQuery's, read live (it moves before the edit commits): a call
   * compares it to tell an edit made during its wait, even one back to the same text.
   */
  queryRev(): number
  /**
   * Sets the find query as the find bar does (the viewer finds case-insensitively). The query last asked for, committed
   * or not, asked for again is no edit.
   */
  setQuery(q: string): void
  /** Whether hits() answer query(): its search has published a page (or failed). True for an empty query. */
  searchSettled(): boolean
  /** Why the current query's search stopped, if it did. */
  searchError(): string | undefined
  /** The loaded find page only (at most one page of hits); `start`/`end` are the match's offsets in the cell's `text`. */
  hits(): ReadonlyArray<{ sheetId: string; row: number; col: number; text: string; start: number; end: number }>
  totalKnown(): number | undefined
  complete(): boolean
  /** Index into hits(), or -1. */
  activeHit(): number
  /** Makes hit i active and brings it into view, even when it already was active. */
  setActiveHit(i: number): void
  /** Called after each commit, and when the viewer unmounts. */
  subscribe(fn: () => void): () => void
}
