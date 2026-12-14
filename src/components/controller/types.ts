export type ViewerKind = 'document' | 'slides' | 'sheets'
export type ViewerTarget = { page: number } | { slide: number } | { sheet: string }
export interface ViewerOutline {
  kind: ViewerKind
  count: number
  titles?: Array<{ slide: number; text: string }>
  headings?: Array<{ level: number; text: string }>
  sheets?: string[]
  copyAllowed: boolean
}
export interface ViewerMatch { index: number; page: number; snippet?: string }
export interface ViewerSearchResult { query: string; total: number; matches: ViewerMatch[] }
export interface ViewerPosition { kind: ViewerKind; page: number; count: number; presenting: boolean }
export type ViewerError = { error: 'no-such-page' | 'no-such-match' | 'search-changed' | 'text-unavailable' | 'not-supported' | 'document-changed' | 'empty-query' | 'not-moved'; message: string }
export type ViewerEvent =
  | { type: 'navigate'; page: number; source: 'user' | 'controller' }
  | { type: 'search'; query: string; total: number; source: 'user' | 'controller' }
  | { type: 'slideshow'; state: 'started' | 'ended' }
  | { type: 'document'; source: 'user' }
export interface ViewerController {
  outline(): Promise<ViewerOutline | ViewerError>
  /** Not capped: a caller feeding the text to a model should cap it. */
  text(target: ViewerTarget, opts?: { reveal?: boolean }): Promise<{ text: string } | ViewerError>
  search(query: string, opts?: { caseSensitive?: boolean; limit?: number }): Promise<ViewerSearchResult | ViewerError>
  showMatch(index: number): Promise<{ page: number } | ViewerError>
  clearSearch(): void
  goTo(target: ViewerTarget): Promise<ViewerPosition | ViewerError>
  where(): ViewerPosition
  on(listener: (e: ViewerEvent) => void): () => void
}
