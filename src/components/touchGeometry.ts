/**
 * Touch geometry shared by the paged viewer's selection (paged/touchSelect.ts) and the streamed view's
 * (remote/RemoteTouchSelection.tsx): the hold, the handle, the loupe, edge scrolling and the menu's place. It knows
 * nothing of text: the streamed view must not reach the local text index or selection modules.
 */
/** A finger held this long without moving starts a selection. Under the platforms' own long press (about 500 ms). */
export const LONG_PRESS_MS = 400
/** A finger that moves further than this before the hold is a scroll or a pan, never a selection. */
export const PRESS_SLOP_PX = 10
/** The handle's touch target (spec §9.3: 44px on a coarse pointer). */
export const HANDLE_TARGET_PX = 44
/** The loupe's box, in CSS px. */
export const LOUPE = { width: 152, height: 60, gap: 14 } as const

/**
 * The loupe's magnification over the page as displayed. A phone shows a page well under its natural size, so the
 * loupe shows text a little over natural size, within 1.5x to 4x of what is on screen.
 */
export function loupeZoom(displayScale: number): number {
  const wanted = displayScale > 0 ? 1.25 / displayScale : 1.5
  return Math.min(4, Math.max(1.5, wanted))
}

/**
 * The loupe's top left corner in its layer: centred on the caret and above its line, kept inside the layer; below
 * the line (past the finger) when there is no room above.
 */
export function loupePlace(caret: { x: number; top: number; bottom: number }, layer: { width: number; height: number }): { left: number; top: number } {
  const left = Math.min(Math.max(4, layer.width - LOUPE.width - 4), Math.max(4, caret.x - LOUPE.width / 2))
  const above = caret.top - LOUPE.height - LOUPE.gap
  return { left, top: above >= 4 ? above : caret.bottom + HANDLE_TARGET_PX + LOUPE.gap }
}

/** Pixels to scroll this frame for a finger at `y` between the pane's `top` and `bottom`: faster nearer (or past) an edge. */
export function edgeScroll(y: number, top: number, bottom: number, zone = 48, max = 18): number {
  if (bottom - top < zone * 3) return 0
  const over = y < top + zone ? y - (top + zone) : y > bottom - zone ? y - (bottom - zone) : 0
  return Math.sign(over) * Math.min(max, Math.ceil(Math.abs(over) / zone * max))
}

/** The selection menu's box, in CSS px. */
export const MENU_HEIGHT = 44

/**
 * The selection menu's top left corner in the scrolled content. Above the selection's start when that is in view,
 * else under its end; and when the selection runs past both edges of the view (after Select all), at the top of
 * the view, so the menu is never out of reach. Always inside the pane's width.
 */
export function menuPlace(
  selection: { start: { left: number; top: number }; end: { left: number; bottom: number } },
  view: { top: number; height: number; width: number },
  menuWidth: number,
): { left: number; top: number } {
  const bottom = view.top + view.height
  const above = selection.start.top - MENU_HEIGHT - 10
  const below = selection.end.bottom + HANDLE_TARGET_PX / 2 + 13
  const oneLine = Math.abs(selection.end.bottom - selection.start.top) < MENU_HEIGHT && selection.end.left >= selection.start.left
  const middle = (selection.start.left + selection.end.left) / 2
  let top = above, centre = oneLine ? middle : selection.start.left
  if (above >= view.top + 4 && above + MENU_HEIGHT <= bottom) { /* above the start */ }
  else if (below >= view.top && below + MENU_HEIGHT <= bottom - 4) { top = below; centre = oneLine ? middle : selection.end.left }
  else if (selection.start.top < bottom && selection.end.bottom > view.top) { top = view.top + 8; centre = view.width / 2 }
  const half = menuWidth / 2
  const left = Math.max(4, Math.min(view.width - menuWidth - 4, centre - half))
  return { left, top }
}
