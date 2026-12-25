/**
 * Paged chrome geometry (spec §6.10). The only eager module under paged/:
 * <OfficeDoc>'s placeholders and the lazy toolbar and status line both size
 * themselves from these, so the swap cannot shift layout.
 */
/** The identity bar at the top: mark, file name, extension tag and Find. */
export const PAGED_TOOLBAR_HEIGHT = { regular: 56, compact: 48 } as const
/**
 * The desk band under the pages, which the command dock floats over. `pill`:
 * a status pill on the left, the dock in the middle and the zoom pill on the
 * right. `line`: too narrow for the pills, so the status is one line above the
 * dock.
 */
export const PAGED_BAND_HEIGHT = { pill: 64, line: 76 } as const
export const COMPACT_PANE_PX = 600
/** From this pane width the band has room for the status and zoom pills beside the dock. */
export const WIDE_PANE_PX = 820

export function isCompact(containerWidth: number, coarse: boolean): boolean {
  return coarse || containerWidth < COMPACT_PANE_PX
}

export function isWide(containerWidth: number, coarse: boolean): boolean {
  return !coarse && containerWidth >= WIDE_PANE_PX
}

export type PagedBand = keyof typeof PAGED_BAND_HEIGHT

/** The scroll container's padding around the page stack (PAGE_PADDING_PX). */
export const PAGE_PADDING_PX = 16
