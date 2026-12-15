/**
 * What the streamed units view (RemoteUnitsView) hands its lazy controller, replaced every commit. Types and one
 * constant only, with no imports: the remote views must not reach the local text index or selection. Unit indices are
 * the view's (hidden slides included); positions are in page px at scale 1, relative to the unit.
 */

/** R6: the server answers find queries of at most this many UTF-16 units. */
export const MAX_QUERY_UNITS = 256

/** A point on a unit, and a range between two of them (the server copy op's range). */
export interface RemotePoint { unit: number; x: number; y: number }
export interface RemoteSpan { anchor: RemotePoint; focus: RemotePoint }
/** A server search hit: positions only, never text. */
export interface RemoteHit { unit: number; rects: ReadonlyArray<{ x: number; y: number; w: number; h: number }> }

/** A running show of the view, in its own indices: the shown slides only (hidden units left out). */
export interface RemoteShow {
  readonly slideIndex: number
  next(): void
  previous(): void
  goTo(index: number): void
  exit(): void
  readonly ended: Promise<void>
}

export interface RemoteBridge {
  /** Tells a streamed units view from a tiles-mode sheet's SheetBridge in the same ref. */
  type: 'units'
  /** Bumps when the document changes, and when its session ends. */
  epoch: number
  kind(): 'docx' | 'pptx' | 'xlsx'
  /** The manifest's units, read live (a resume replaces the manifest). */
  units(): ReadonlyArray<{ w: number; h: number; hidden?: true }>
  /** Whether the session has ended (`doc.ended` settled), read live. */
  ended(): boolean
  /** The manifest's `can.copy`, read live. */
  copyAllowed(): boolean
  /** The server copy op (doc.copy); rejects with the session's error object. */
  copy(range: RemoteSpan): Promise<string>
  /** The unit with the most pixels in the view, ties to the first (the paged viewer's page tracking). */
  currentUnit(): number
  /** Scrolls the view's own scroller (never its ancestors) so the unit's top meets the top of the view. */
  scrollToUnit(unit: number): void
  /** Whether any part of the unit is inside the view. */
  unitInView(unit: number): boolean
  /** Whether a show of this document is running. */
  presenting(): boolean
  /** The running show while presenting(), else null. */
  show(): RemoteShow | null
  /** The manifest's `can.search`, read live. */
  searchAllowed(): boolean
  /** The find query, read live (it moves before the edit commits). */
  query(): string
  /**
   * Counts the find query and case edits, the person's and setQuery's, read live: a call compares it to tell an edit
   * made during its wait, even one back to the same text.
   */
  queryRev(): number
  caseSensitive(): boolean
  /**
   * Sets the find query and case as typed: opens the bar without taking focus, clears the hits at once; '' closes the
   * bar. The query and case last asked for, unless its search failed, asked for again is no edit.
   */
  setQuery(q: string, caseSensitive: boolean): void
  /** True once the search for the current queryRev has its final answer (or failed); false from the moment the query or case changes. */
  searchSettled(): boolean
  /** Sorted by unit, as the bar's "n of m". */
  hits(): ReadonlyArray<RemoteHit>
  searchDone(): { total: number; truncated: boolean } | undefined
  /** The session's error code when the current query's search failed. */
  searchError(): string | undefined
  /** Index into hits(), or -1. */
  activeHit(): number
  /**
   * Makes hit i active, as the bar's next/prev, and centres it in the view's own scroller (never its ancestors):
   * vertically, and sideways when it is off screen sideways.
   */
  setActiveHit(i: number): void
  /** Whether hit i's first box is inside the view, vertically and sideways. */
  hitInView(i: number): boolean
  /** Called after each commit, each scroll of the view, and when the viewer unmounts. */
  subscribe(fn: () => void): () => void
}
