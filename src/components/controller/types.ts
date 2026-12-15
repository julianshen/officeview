export type ViewerKind = 'document' | 'slides' | 'sheets'
export type ViewerTarget = { page: number } | { slide: number } | { sheet: string | number }
export interface ViewerOutline {
  kind: ViewerKind
  count: number
  titles?: Array<{ slide: number; text: string }>
  headings?: Array<{ level: number; text: string }>
  sheets?: string[]
  copyAllowed: boolean
}
export interface ViewerMatch { index: number; page: number; sheet?: string; cell?: string; snippet?: string }
export interface ViewerSearchResult { query: string; total: number; matches: ViewerMatch[] }
export interface ViewerPosition { kind: ViewerKind; page: number; count: number; presenting: boolean; sheet?: string; cell?: string }
/** Non-empty visible cells in row-major order: `ref` in A1, `text` as displayed; `unavailable` lists formula cells (A1) whose value cannot be shown. On a streamed sheet the bound is by area: a range above 5000 visible cells is clipped to whole rows, with `truncated` set. */
export interface ViewerCells { sheet: string; range: string; cells: Array<{ ref: string; text: string }>; unavailable?: string[]; truncated: boolean }
export type ViewerError = { error: 'no-such-page' | 'no-such-match' | 'search-changed' | 'text-unavailable' | 'not-supported' | 'document-changed' | 'empty-query' | 'not-moved' | 'not-ready' | 'not-a-spreadsheet' | 'no-such-sheet' | 'bad-range' | 'too-large' | 'quota-exhausted' | 'rate-limited' | 'bad-query' | 'sorted-view'; message: string }
export type ViewerEvent =
  | { type: 'navigate'; page: number; source: 'user' | 'controller' }
  | { type: 'search'; query: string; total: number; source: 'user' | 'controller' }
  | { type: 'slideshow'; state: 'started' | 'ended' }
  | { type: 'document'; source: 'user' }
export interface ViewerController {
  outline(): Promise<ViewerOutline | ViewerError>
  /** Not capped: a caller feeding the text to a model should cap it. */
  text(target: ViewerTarget, opts?: { reveal?: boolean }): Promise<{ text: string } | ViewerError>
  /** `sheet` is a name or a 0-based index; `range` an A1 cell or range. */
  cells(sheet: string | number, range: string, opts?: { reveal?: boolean }): Promise<ViewerCells | ViewerError>
  search(query: string, opts?: { caseSensitive?: boolean; limit?: number }): Promise<ViewerSearchResult | ViewerError>
  showMatch(index: number): Promise<{ page: number } | ViewerError>
  clearSearch(): void
  goTo(target: ViewerTarget): Promise<ViewerPosition | ViewerError>
  where(): ViewerPosition
  on(listener: (e: ViewerEvent) => void): () => void
}
