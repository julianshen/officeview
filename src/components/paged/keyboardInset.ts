/**
 * The on-screen keyboard, as the paged viewer sees it. A phone's keyboard shrinks the visual viewport and leaves the
 * layout alone, so the viewer keeps its size and its lower part lies under the keys. Nothing here runs without
 * `visualViewport`, or while no text field of the viewer has focus: a pinch-zoomed page is not a keyboard.
 */
type Visual = { offsetTop: number; height: number }

const field = (root: Element | null): HTMLElement | null => {
  const active = root?.ownerDocument.activeElement
  return (active instanceof HTMLInputElement || active instanceof HTMLTextAreaElement) && root!.contains(active) ? active : null
}
const viewerOf = (el: HTMLElement | null): Element | null => el?.closest('[data-ov-theme-root]') ?? el?.parentElement ?? null
const visual = (): Visual | null => (typeof window === 'undefined' ? null : window.visualViewport)

/** How many CSS px of the bottom of `el` (the scrolling pages) the keyboard covers now. */
export function keyboardInset(el: HTMLElement | null, viewport: Visual | null = visual()): number {
  if (!el || !viewport || !field(viewerOf(el))) return 0
  const r = el.getBoundingClientRect()
  return Math.max(0, Math.min(r.height, Math.round(r.bottom - (viewport.offsetTop + viewport.height))))
}

/**
 * Brings the viewer's focused text field (Find) back above the keyboard when the keyboard, or a scroll of the page
 * the viewer sits in, has put it out of sight. Returns whether it had to.
 */
export function keepFieldInView(el: HTMLElement | null, viewport: Visual | null = visual()): boolean {
  const input = field(viewerOf(el))
  if (!input || !viewport) return false
  const r = input.getBoundingClientRect()
  if (r.top >= viewport.offsetTop && r.bottom <= viewport.offsetTop + viewport.height) return false
  input.scrollIntoView({ block: 'nearest', inline: 'nearest' })
  return true
}
