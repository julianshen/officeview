/**
 * What LegacyOfficeDoc hands its lazy controller: a plain object of closures,
 * replaced every commit. Types only, so the eager viewer pays nothing for it.
 */
import type { SearchMatch, TextIndex } from '../../core/search'
import type { LocalDocSource } from '../OfficeDoc'
import type { RunningShow } from '../present'

export interface LegacyBridge {
  /** Bumps when the document (its render owner) changes. */
  epoch: number
  /** The controller derives the kind (document, slides, sheets) from it. */
  document: LocalDocSource
  copyAllowed(): boolean
  pageCount(): number
  current(): number
  /** The page the view shows most of at this instant; `current` follows it a frame and a render later. */
  viewPage(): number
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
  /** The running show of this viewer (its onStart came, its onEnd not yet), or null. */
  show(): RunningShow | null
  /** Called after each commit and each page tracking change. */
  subscribe(fn: () => void): () => void
}

export type { SheetBridge, SheetHost } from './sheetBridge'
