/**
 * What the streamed units view (RemoteUnitsView) hands its lazy controller, replaced every commit. Types only, with
 * no imports: the remote views must not reach the local text index or selection. Unit indices are the view's (hidden
 * slides included); positions are in page px at scale 1, relative to the unit.
 */

/** A point on a unit, and a range between two of them (the server copy op's range). */
export interface RemotePoint { unit: number; x: number; y: number }
export interface RemoteSpan { anchor: RemotePoint; focus: RemotePoint }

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
  /** The unit under the middle of the view (the show's "current slide"). */
  currentUnit(): number
  /** Scrolls the view's own scroller (never its ancestors) so the unit's top meets the top of the view. */
  scrollToUnit(unit: number): void
  /** Whether any part of the unit is inside the view. */
  unitInView(unit: number): boolean
  /** Whether a show of this document is running. */
  presenting(): boolean
  /** Called after each commit, each scroll of the view, and when the viewer unmounts. */
  subscribe(fn: () => void): () => void
}
