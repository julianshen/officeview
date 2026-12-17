/**
 * The in-show layer and the summon signal (LLM assistant spec E2), shared by the local and the streamed show.
 *
 * - The layer is a child of the show host, a sibling of the audience surface, so full screen includes it while
 *   the presenter preview (a copy of the surface's canvas), captured frames (canvas reads) and the surface's
 *   click-to-advance never see it. It ignores the pointer itself (`pointer-events: none`); what a host draws in it
 *   sets its own. Content that handles a key stops its propagation, so the show (and Esc's exit) never hear it.
 * - `A` (no Ctrl, Alt or Meta, not typed into a text control) calls the summon listeners.
 * - The corner menu exists only while a listener does: a button bottom-left that shows on pointer movement, hides
 *   after `MENU_HIDE_MS` idle or when the pointer leaves, stays while focused, and opens one "Assistant" item.
 */
import type { CursorTimer } from './cursor'

export const MENU_HIDE_MS = 3000

export interface ShowSummon {
  /** Created on first call; null once disposed. */
  layer(): HTMLElement | null
  onSummon(listener: () => void): () => void
  /** The `A` key: true when it summoned (its default is then prevented). */
  key(e: KeyboardEvent): boolean
  /** Whether `target` is in the layer or the menu: wheel and touch there are not show input. */
  owns(target: EventTarget | null): boolean
  /** While Presenter View covers the audience (the single-screen swap), the layer and the menu hide and `A` does not summon. */
  covered(on: boolean): void
  dispose(): void
}

const TEXT_CONTROL = 'input, textarea, select, [contenteditable]:not([contenteditable="false"])'
const noop = () => {}

export function createShowSummon(host: HTMLElement, timer: CursorTimer, ms = MENU_HIDE_MS): ShowSummon {
  const doc = host.ownerDocument
  const listeners = new Set<() => void>()
  let layer: HTMLElement | undefined
  let menu: ReturnType<typeof buildMenu> | undefined
  let hidden = false
  let disposed = false

  const summon = () => { for (const l of [...listeners]) l() }

  const sync = () => {
    if (disposed) return
    if (listeners.size && !menu) {
      menu = buildMenu(doc, timer, ms, summon)
      menu.root.hidden = hidden
      host.append(menu.root)
    } else if (!listeners.size && menu) {
      menu.dispose()
      menu = undefined
    }
  }
  const moved = () => menu?.reveal()
  const left = () => menu?.conceal()
  host.addEventListener('pointermove', moved)
  host.addEventListener('mousemove', moved)
  host.addEventListener('pointerleave', left)

  return {
    layer() {
      if (disposed) return null
      if (!layer) {
        layer = doc.createElement('div')
        layer.setAttribute('data-officeview-show-layer', '')
        layer.hidden = hidden
        host.append(layer)
      }
      return layer
    },
    onSummon(listener) {
      if (disposed) return noop
      const entry = () => listener()
      listeners.add(entry)
      sync()
      return () => {
        if (!listeners.delete(entry)) return
        sync()
      }
    },
    key(e) {
      if (disposed || hidden || !listeners.size || (e.key !== 'a' && e.key !== 'A') || e.ctrlKey || e.altKey || e.metaKey) return false
      if ((e.target as Element | null)?.closest?.(TEXT_CONTROL)) return false
      e.preventDefault()
      summon()
      return true
    },
    owns(target) {
      const el = target as Node | null
      return !!el && (!!layer?.contains(el) || !!menu?.root.contains(el))
    },
    covered(on) {
      hidden = on
      if (layer) layer.hidden = on
      if (menu) menu.root.hidden = on
    },
    dispose() {
      if (disposed) return
      disposed = true
      listeners.clear()
      host.removeEventListener('pointermove', moved)
      host.removeEventListener('mousemove', moved)
      host.removeEventListener('pointerleave', left)
      menu?.dispose()
      menu = undefined
      layer?.remove()
      layer = undefined
    },
  }
}

function buildMenu(doc: Document, timer: CursorTimer, ms: number, summon: () => void) {
  const root = doc.createElement('div')
  root.setAttribute('data-officeview-show-menu', '')
  const button = doc.createElement('button')
  button.type = 'button'
  button.setAttribute('aria-haspopup', 'menu')
  button.setAttribute('aria-expanded', 'false')
  button.setAttribute('aria-label', 'Slide show menu')
  button.textContent = '⋯'
  const list = doc.createElement('div')
  list.setAttribute('role', 'menu')
  list.setAttribute('aria-label', 'Slide show')
  list.hidden = true
  const item = doc.createElement('button')
  item.type = 'button'
  item.setAttribute('role', 'menuitem')
  item.textContent = 'Assistant'
  list.append(item)
  root.append(list, button)

  let id: unknown
  const clear = () => { if (id !== undefined) timer.clear(id); id = undefined }
  const conceal = () => {
    clear()
    if (!list.hidden || root.contains(doc.activeElement)) return
    root.removeAttribute('data-shown')
  }
  const reveal = () => {
    root.setAttribute('data-shown', '')
    clear()
    id = timer.set(() => { id = undefined; conceal() }, ms)
  }
  const close = (refocus: boolean) => {
    list.hidden = true
    button.setAttribute('aria-expanded', 'false')
    if (refocus) button.focus()
  }

  const onButton = (e: MouseEvent) => {
    e.stopPropagation()
    if (list.hidden) {
      list.hidden = false
      button.setAttribute('aria-expanded', 'true')
      reveal()
      item.focus()
    } else close(false)
  }
  const onItem = (e: MouseEvent) => {
    e.stopPropagation()
    close(true)
    summon()
  }
  const onKey = (e: KeyboardEvent) => {
    if (e.key !== 'Escape' || list.hidden) return
    e.preventDefault()
    e.stopPropagation()
    close(true)
  }
  const onFocus = () => { clear(); root.setAttribute('data-shown', '') }
  const onBlur = (e: FocusEvent) => {
    if (root.contains(e.relatedTarget as Node | null)) return
    close(false)
    reveal()
  }
  button.addEventListener('click', onButton)
  item.addEventListener('click', onItem)
  root.addEventListener('keydown', onKey)
  root.addEventListener('focusin', onFocus)
  root.addEventListener('focusout', onBlur)

  return {
    root,
    reveal,
    conceal,
    dispose() {
      clear()
      button.removeEventListener('click', onButton)
      item.removeEventListener('click', onItem)
      root.removeEventListener('keydown', onKey)
      root.removeEventListener('focusin', onFocus)
      root.removeEventListener('focusout', onBlur)
      root.remove()
    },
  }
}
