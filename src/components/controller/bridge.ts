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
  setQuery(q: string): void
  matches(): SearchMatch[]
  setActive(i: number): void
  presenting(): boolean
  /** Called after each commit and each page tracking change. */
  subscribe(fn: () => void): () => void
}
