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

/** The spine's own column beside the pages, and the pane width from which it gets one. */
export const SPINE_WIDTH = 220
export const SPINE_PANE_PX = 1280

/**
 * The spine's state for a pane width (the pages container plus a docked
 * spine). `choice` is the reader's toggle; null follows the width. Docked: its
 * own column. Overlay: opened by hand in a pane too narrow for the column.
 */
export function spineState(paneWidth: number, compact: boolean, choice: boolean | null): { shown: boolean; docked: boolean } {
  const room = !compact && paneWidth >= SPINE_PANE_PX
  const shown = !compact && (choice ?? room)
  return { shown, docked: shown && room }
}

/** The scroll container's padding around the page stack (PAGE_PADDING_PX). */
export const PAGE_PADDING_PX = 16
