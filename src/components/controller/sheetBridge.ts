/**
 * The sheet viewer's controller link types (InteractiveSheetDoc, OfficeDoc, controller/sheet.ts). Types only, with no
 * imports: the remote sheet view reaches InteractiveSheetDoc, and it must not reach the local text index or selection.
 */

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
  /** Tells a sheet viewer from a streamed units view (RemoteBridge) in the same ref. */
  type: 'sheet'
  /** Bumps when the document or its source changes, and when a tiles-mode stream's session ends. */
  epoch: number
  sheets(): Array<{ id: string; name: string }>
  activeSheet(): string
  /** Same path as a tab click. */
  activate(id: string): void
  activeCell(): { row: number; col: number } | undefined
  copyAllowed(): boolean
  /**
   * A tiles-mode stream only: whether its session serves sheet text (find and copy, `manifest.sheetView === 1`).
   * Absent on in-memory and worker-backed viewers, which always do.
   */
  sheetText?(): boolean
  /** A tiles-mode stream only: whether its session has ended (its source closed), read live. */
  ended?(): boolean
  /**
   * Displayed text of non-empty visible cells in rect, row-major; `unavailable` lists visible formula cells whose value
   * is unavailable (present only when there are some). Both count toward `max`. In-memory and worker-backed alike.
   * The text is read whatever copy permission is: the caller checks it. In memory, a sheet never shown has its table
   * and pivot styles built first; one whose styles cannot load rejects.
   *
   * A tiles-mode stream reads through one server copy op: `max` bounds the area asked (visible rows × visible columns,
   * whole rows, within the used extent), not the non-empty cells; there is no `unavailable`. It rejects with the
   * controller's error itself (`{ error, message }`): `sorted-view` under a sort, the copy op's refusals mapped.
   */
  readCells(id: string, rect: { top: number; left: number; bottom: number; right: number }, max: number, signal: AbortSignal): Promise<{ cells: Array<{ row: number; col: number; text: string }>; unavailable?: Array<{ row: number; col: number }>; truncated: boolean }>
  /**
   * Whether readCells of sheet `id` formats as the painter does now: a worker-backed sheet's table and pivot styles have
   * loaded (asking starts their load). Always true in memory, where readCells builds them. A tiles-mode stream has no
   * local styles (the server formats its text): true once the sheet's layout has loaded (asking starts its load).
   */
  stylesReady(id: string): boolean
  /**
   * A tiles-mode stream only: asks again for sheet `id`'s layout when its last load failed (stylesReady is false until
   * that request answers). The controller calls it once per read, so a retry recovers a transient failure.
   */
  reload?(id: string): void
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
