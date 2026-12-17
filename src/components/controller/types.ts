export type ViewerKind = 'document' | 'slides' | 'sheets'
export type ViewerTarget = { page: number } | { slide: number } | { sheet: string | number }
export interface ViewerOutline {
  kind: ViewerKind
  count: number
  titles?: Array<{ slide: number; text: string }>
  headings?: Array<{ level: number; text: string }>
  sheets?: string[]
  /** A deck's hidden slides, as 0-based pages; present (possibly empty) on every deck, whatever the copy setting. */
  hidden?: number[]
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
/** The running slideshow of this viewer, in the controller's page numbers (0-based, hidden slides counted). */
export interface ViewerShow {
  /** After the show ended, or the viewer opened another document, the last page seen. */
  readonly page: number
  next(): void
  previous(): void
  /**
   * A hidden page, one outside the show's range, or one out of range answers `no-such-page` and does not move the
   * show. After the show ended it answers `not-ready`; after the viewer opened another document, `document-changed`.
   */
  goTo(page: number): ViewerError | undefined
  exit(): void
  readonly ended: Promise<void>
  /**
   * A container inside the show's host element, above the slide, so full screen shows what a host draws in it; made
   * on the first call, the same element after, removed when the show ends (then null). It never reaches the presenter
   * preview, a captured slide or print. It takes no pointer events itself (its content sets `pointer-events: auto`).
   * Keys whose target is inside it are not show input, except Esc: an Esc its content handles must stop propagating
   * there, or the show exits. In full screen the browser's own Esc leaves full screen and ends the show whatever the
   * layer does.
   */
  layer?(): HTMLElement | null
  /**
   * While at least one listener is registered, `A` (no Ctrl, Alt or Meta, not in a text control) and the corner
   * menu's "Assistant" item call the listeners, also on a black, white or paused screen (which `A` does not resume);
   * a held `A` calls them once. After the show ended, or across a document change, a no-op.
   */
  onSummon?(listener: () => void): () => void
}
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
  /** While a show runs, `page` is the show's page; the view itself moves to it when the show exits. */
  where(): ViewerPosition
  /** The running show of this viewer, or null; next, previous, goTo and exit are not gated by a user gesture. */
  slideshow(): ViewerShow | null
  /**
   * The `from` that the viewer's `present()` takes to open the show on the deck's 0-based `page`: the page itself on a local deck, its index among the shown slides on a streamed one. A hidden or out-of-range page on a streamed deck, or an out-of-range page on a local one, answers `no-such-page`; a viewer that is not a deck, `not-supported`; a viewer that is gone or whose stream session ended, `document-changed`; otherwise it answers for the viewer's current document (re-acquire after a `document` event). Optional, so a host's mock of the controller still fits.
   */
  presentFrom?(page: number): number | ViewerError
  on(listener: (e: ViewerEvent) => void): () => void
}
