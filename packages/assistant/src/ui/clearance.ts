/** The sides of a box, in the page's px. A DOMRect is one. */
export interface Box {
  readonly left: number
  readonly top: number
  readonly right: number
  readonly bottom: number
}

/** The room kept between the button and the controls it rises above. */
const GAP_PX = 8

/**
 * The viewer's own controls that can reach the corner the button rests in: the page viewer's dock, the zoom pill
 * (beside the dock, or over a sheet's grid) and the worksheet tabs. The tabs' row is as wide as the viewer, so its
 * buttons count and its empty part does not. Viewers that keep their controls elsewhere have none of these there.
 */
export const CONTROLS = '[data-officeview-ui="dock"], [data-testid="officeview-zoom-controls"], [data-officeview-ui="sheet-tabs"] button'

function meets(a: Box, b: Box): boolean {
  return a.left < b.right && a.right > b.left && a.top < b.bottom && a.bottom > b.top
}

/**
 * How far the button, at `rest` in its corner, has to rise to cover none of `controls`: 0 when it covers none there,
 * else the first place above them that is free. Also 0 when that place would be above `ceiling`, the top of its box.
 */
export function liftOver(rest: Box, controls: readonly Box[], ceiling: number): number {
  const drawn = controls.filter((c) => c.right > c.left && c.bottom > c.top)
  for (let lift = 0; ; ) {
    const at = { left: rest.left, right: rest.right, top: rest.top - lift, bottom: rest.bottom - lift }
    if (at.top < ceiling) return 0
    const under = drawn.filter((c) => meets(at, c))
    if (under.length === 0) return lift
    lift = rest.bottom - Math.min(...under.map((c) => c.top)) + GAP_PX
  }
}

/**
 * The elements whose size decides where `controls` are: each control, what it shares a parent with, and the same for
 * every element around it, out to the one that also holds `root`. A control moves without changing size when one of
 * these grows, shrinks, comes or goes (a status line under the worksheet tabs wraps, a host adds a banner).
 */
function around(root: Element, controls: readonly Element[]): Element[] {
  const parents = new Set<Element>()
  for (const control of controls) {
    for (let parent = control.parentElement; parent && !parents.has(parent); parent = parent.parentElement) {
      parents.add(parent)
      if (parent.contains(root)) break
    }
  }
  return [...parents].flatMap((parent) => [...parent.children])
}

/**
 * Keeps `button` off the controls of the viewer that `find` returns, by setting `--ov-assistant-lift` on `root` (the
 * box the button is placed in). It measures when that box, a control or anything `around` them changes size, and when
 * these are other elements than before: the viewer's chrome loads after its pages, and another document or width brings
 * other controls. Other changes to the page (a sheet redraws its cells as it scrolls) only compare the elements.
 * Returns the clean-up.
 */
export function keepClear(root: HTMLElement, button: HTMLElement, find: () => HTMLElement | null): () => void {
  const view = root.ownerDocument.defaultView
  if (!view) return () => undefined
  let viewer: HTMLElement | null = null
  let controls: Element[] = []
  let watched: Element[] = []
  let frame = 0

  const place = () => {
    // The button's own rest is measured, not assumed, so a host's CSS for it counts.
    root.style.setProperty('--ov-assistant-lift', '0px')
    const lift = liftOver(button.getBoundingClientRect(), controls.map((c) => c.getBoundingClientRect()), root.getBoundingClientRect().top)
    if (lift > 0) root.style.setProperty('--ov-assistant-lift', `${lift}px`)
    else root.style.removeProperty('--ov-assistant-lift')
  }
  const sizes = typeof ResizeObserver === 'function' ? new ResizeObserver(place) : null
  const look = () => {
    if (!viewer?.isConnected) viewer = find()
    controls = viewer ? [...viewer.querySelectorAll(CONTROLS)] : []
    const found = [root, ...around(root, controls)]
    if (found.length === watched.length && found.every((el, i) => el === watched[i])) return
    watched = found
    sizes?.disconnect()
    for (const el of watched) sizes?.observe(el)
    place()
  }
  look()
  const tree = typeof MutationObserver === 'function'
    ? new MutationObserver(() => {
        if (frame === 0) frame = view.requestAnimationFrame(() => { frame = 0; look() })
      })
    : null
  tree?.observe(root.ownerDocument.body, { childList: true, subtree: true })
  return () => {
    tree?.disconnect()
    sizes?.disconnect()
    view.cancelAnimationFrame(frame)
    root.style.removeProperty('--ov-assistant-lift')
  }
}
