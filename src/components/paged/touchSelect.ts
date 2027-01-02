/**
 * Touch selection geometry for the paged viewer: where a caret stands, how a press-and-drag or a dragged handle
 * changes the range, and what the loupe shows. Pure: no DOM, so the lazy chrome's TouchSelection only measures and draws.
 */
import type { IndexLine, TextIndex } from '../../core/search'
import { rectsForRange } from '../../core/search'
import type { CaretPos, SelectionRange } from '../../core/selection'
import { normalizeRange, wordRangeAt } from '../../core/selection'

/** A finger held this long without moving starts a selection. Under the platforms' own long press (about 500 ms). */
export const LONG_PRESS_MS = 400
/** A finger that moves further than this before the hold is a scroll or a pan, never a selection. */
export const PRESS_SLOP_PX = 10
/** The handle's touch target (spec §9.3: 44px on a coarse pointer). */
export const HANDLE_TARGET_PX = 44
/** The loupe's box, in CSS px. */
export const LOUPE = { width: 152, height: 60, gap: 14 } as const

/** A caret's place on its page, in page coordinates: its x and its line's vertical band. */
export interface CaretBox { pageIndex: number; x: number; top: number; bottom: number }

const lineOf = (index: TextIndex, caret: CaretPos): IndexLine | undefined =>
  index.pages.find(page => page.index === caret.pageIndex)?.lines[caret.lineIndex]

/**
 * Whether the character at `at` reads right to left. Shaped text records each character's leading and trailing
 * edge, and a right-to-left one leads on its right: that holds inside one span and in a mixed-direction line.
 * Without recorded edges, the line's spans tell: they are in reading order, so their x runs right to left.
 */
function rightToLeft(line: IndexLine, at: number): boolean {
  let offset = 0
  for (const span of line.spans) {
    const local = at - offset
    offset += span.text.length
    if (local < 0 || local >= span.text.length) continue
    const edges = span.placement?.edges
    if (edges && edges.length === span.text.length * 2 && edges[2 * local] !== edges[2 * local + 1]) return edges[2 * local] > edges[2 * local + 1]
    break
  }
  const drawn = line.spans.filter(span => span.text.length > 0)
  return drawn.length > 1 && drawn[0].x > drawn[drawn.length - 1].x
}

/**
 * Where the caret at one end of a selection stands. The start takes the leading edge of the character after it, the
 * end the trailing edge of the character before it, so each handle touches the highlight it belongs to.
 */
export function caretBox(index: TextIndex, caret: CaretPos, side: 'start' | 'end'): CaretBox | undefined {
  const line = lineOf(index, caret)
  if (!line) return undefined
  const length = line.text.length, at = Math.min(Math.max(0, caret.charIndex), length)
  const box = (x: number): CaretBox => ({ pageIndex: caret.pageIndex, x, top: line.top, bottom: line.bottom })
  // The character the caret leans on: the next one at a start, the previous one at an end (the other one at a line edge).
  const leading = side === 'start' ? at < length : at === 0
  const unit = leading ? at : at - 1
  const rects = length ? rectsForRange(line, unit, unit + 1) : []
  if (!rects.length) {
    const first = line.spans[0]
    return box(first ? first.x : 0)
  }
  const left = Math.min(...rects.map(r => r.x)), right = Math.max(...rects.map(r => r.x + r.width))
  return box(leading !== rightToLeft(line, unit) ? left : right)
}

const before = (a: CaretPos, b: CaretPos): boolean =>
  a.pageIndex !== b.pageIndex ? a.pageIndex < b.pageIndex : a.lineIndex !== b.lineIndex ? a.lineIndex < b.lineIndex : a.charIndex < b.charIndex

/** The word under a caret, as a range; undefined where the line has no text. */
export function wordAt(index: TextIndex, caret: CaretPos): SelectionRange | undefined {
  const line = lineOf(index, caret)
  if (!line) return undefined
  const { start, end } = wordRangeAt(line, caret.charIndex)
  if (end <= start) return undefined
  return { start: { ...caret, charIndex: start }, end: { ...caret, charIndex: end } }
}

/**
 * A press-and-drag: the pressed word stays selected and the range grows to the finger on either side of it.
 * `side` is the end the finger now moves.
 */
export function extendFromWord(word: SelectionRange, caret: CaretPos): { range: SelectionRange; side: 'start' | 'end' } {
  if (before(caret, word.start)) return { range: { start: caret, end: word.end }, side: 'start' }
  if (before(word.end, caret)) return { range: { start: word.start, end: caret }, side: 'end' }
  return { range: word, side: 'end' }
}

/**
 * A dragged handle: the other end stays put. A handle dragged past the other end carries on as that end, and one
 * dragged onto it leaves the selection as it was (undefined), so a selection never collapses under the finger.
 */
export function moveEnd(fixed: CaretPos, caret: CaretPos): { range: SelectionRange; side: 'start' | 'end' } | undefined {
  if (!before(caret, fixed) && !before(fixed, caret)) return undefined
  return { range: normalizeRange(fixed, caret), side: before(caret, fixed) ? 'start' : 'end' }
}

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

/** Every character of the document, first page to last; undefined when it has no text. */
export function allRange(index: TextIndex): SelectionRange | undefined {
  const pages = index.pages.filter(page => page.lines.some(line => line.text.length > 0)).sort((a, b) => a.index - b.index)
  const first = pages[0], last = pages[pages.length - 1]
  if (!first || !last) return undefined
  const from = first.lines.findIndex(line => line.text.length > 0)
  let to = last.lines.length - 1
  while (to > 0 && last.lines[to].text.length === 0) to--
  return { start: { pageIndex: first.index, lineIndex: from, charIndex: 0 }, end: { pageIndex: last.index, lineIndex: to, charIndex: last.lines[to].text.length } }
}

/** A selection's text as one Find query: on one line, and no longer than a person would search for. */
export function findQuery(text: string): string {
  return text.replace(/\s+/g, ' ').trim().slice(0, 200).trim()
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
