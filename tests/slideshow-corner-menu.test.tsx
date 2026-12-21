/**
 * The in-show layer and summon (LLM assistant Stage 5, Task 2): the layer a host draws into above the slide, the
 * `A` key, and the corner menu's "Assistant" item, over a bare show host and a manual timer.
 */
import { readFileSync } from 'node:fs'
import { afterEach, describe, expect, it, vi } from 'vitest'
import { createShowSummon, MENU_HIDE_MS } from '../src/slideshow/player/corner-menu'
import type { CursorTimer } from '../src/slideshow/player/cursor'

function manualTimer() {
  let next = 1
  const pending = new Map<number, { at: number; cb: () => void }>()
  let t = 0
  const timer: CursorTimer = {
    set: (cb, ms) => { const id = next++; pending.set(id, { at: t + ms, cb }); return id },
    clear: (id) => { pending.delete(id as number) },
  }
  return {
    timer,
    advance(ms: number) {
      t += ms
      for (const [id, p] of [...pending].sort((a, b) => a[1].at - b[1].at)) {
        if (p.at > t) continue
        pending.delete(id)
        p.cb()
      }
    },
  }
}

function setup() {
  const host = document.createElement('div')
  host.setAttribute('data-officeview-show', '')
  host.tabIndex = -1
  const surface = document.createElement('div')
  surface.setAttribute('data-officeview-show-surface', '')
  host.append(surface)
  document.body.append(host)
  const clock = manualTimer()
  const summon = createShowSummon(host, clock.timer)
  return { host, surface, clock, summon }
}

const menu = (host: HTMLElement) => host.querySelector<HTMLElement>('[data-officeview-show-menu]')
const toggle = (host: HTMLElement) => menu(host)?.querySelector<HTMLButtonElement>('button[aria-haspopup="menu"]') ?? null
const item = (host: HTMLElement) => menu(host)?.querySelector<HTMLElement>('[role="menuitem"]') ?? null
const key = (target: EventTarget, k: string, o: KeyboardEventInit = {}) => {
  const e = new KeyboardEvent('keydown', { key: k, bubbles: true, cancelable: true, ...o })
  target.dispatchEvent(e)
  return e
}
const move = (host: HTMLElement) => host.dispatchEvent(new Event('pointermove', { bubbles: true }))

afterEach(() => { document.body.replaceChildren() })

describe('the show layer', () => {
  it('is a child of the host, outside the audience surface, the same element on later calls; dispose removes it and layer() is null', () => {
    const { host, surface, summon } = setup()
    const layer = summon.layer()!
    expect(layer.parentElement).toBe(host)
    expect(surface.contains(layer)).toBe(false)
    expect(layer.hasAttribute('data-officeview-show-layer')).toBe(true)
    expect(summon.layer()).toBe(layer)
    summon.dispose()
    expect(layer.isConnected).toBe(false)
    expect(summon.layer()).toBeNull()
  })

  it('covered (the presenter swap) hides the layer and the menu and A does not summon; uncovered shows them and A works again', () => {
    const { host, summon } = setup()
    const layer = summon.layer()!
    const l = vi.fn()
    summon.onSummon(l)
    summon.covered(true)
    expect(layer.hidden).toBe(true)
    expect(menu(host)!.hidden).toBe(true)
    const e1 = key(host, 'a')
    expect(summon.key(e1)).toBe(false)
    expect(l).not.toHaveBeenCalled()
    summon.covered(false)
    expect(layer.hidden).toBe(false)
    expect(menu(host)!.hidden).toBe(false)
    const e2 = key(host, 'a')
    expect(summon.key(e2)).toBe(true)
    expect(l).toHaveBeenCalledTimes(1)
  })

  it('owns its layer and menu (gestures there are not show input), not the surface', () => {
    const { host, surface, summon } = setup()
    summon.onSummon(() => {})
    const inner = document.createElement('span')
    summon.layer()!.append(inner)
    expect(summon.owns(inner)).toBe(true)
    expect(summon.owns(toggle(host))).toBe(true)
    expect(summon.owns(surface)).toBe(false)
    expect(summon.owns(null)).toBe(false)
  })
})

describe('the A key', () => {
  it('with a listener: A or a calls it and takes the key; with Ctrl, Alt or Meta it does not', () => {
    const { host, summon } = setup()
    const l = vi.fn()
    summon.onSummon(l)
    for (const k of ['a', 'A']) {
      const e = new KeyboardEvent('keydown', { key: k, bubbles: true, cancelable: true })
      host.dispatchEvent(e)
      expect(summon.key(e)).toBe(true)
      expect(e.defaultPrevented).toBe(true)
    }
    expect(l).toHaveBeenCalledTimes(2)
    for (const mod of ['ctrlKey', 'altKey', 'metaKey'] as const) {
      const e = new KeyboardEvent('keydown', { key: 'a', [mod]: true, bubbles: true, cancelable: true })
      host.dispatchEvent(e)
      expect(summon.key(e)).toBe(false)
    }
    expect(l).toHaveBeenCalledTimes(2)
  })

  it('during an IME composition it does not summon and leaves the key alone', () => {
    const { host, summon } = setup()
    const l = vi.fn()
    summon.onSummon(l)
    for (const init of [{ isComposing: true }, { keyCode: 229 }] as KeyboardEventInit[]) {
      const e = new KeyboardEvent('keydown', { key: 'a', bubbles: true, cancelable: true, ...init })
      host.dispatchEvent(e)
      expect(summon.key(e)).toBe(false)
      expect(e.defaultPrevented).toBe(false)
    }
    expect(l).not.toHaveBeenCalled()
  })

  it('from a text control (input, textarea, select, contenteditable) it does nothing; from a button outside the layer it summons', () => {
    const { host, summon } = setup()
    const l = vi.fn()
    summon.onSummon(l)
    const layer = summon.layer()!
    const input = document.createElement('input')
    const area = document.createElement('textarea')
    const select = document.createElement('select')
    const editable = document.createElement('div')
    editable.contentEditable = 'true'
    editable.setAttribute('contenteditable', 'true')
    const button = document.createElement('button')
    layer.append(input, area, select, editable)
    host.append(button)
    for (const t of [input, area, select, editable]) {
      const e = new KeyboardEvent('keydown', { key: 'a', bubbles: true, cancelable: true })
      t.dispatchEvent(e)
      expect(summon.key(e)).toBe(false)
      expect(e.defaultPrevented).toBe(false)
    }
    expect(l).not.toHaveBeenCalled()
    const e = new KeyboardEvent('keydown', { key: 'a', bubbles: true, cancelable: true })
    button.dispatchEvent(e)
    expect(summon.key(e)).toBe(true)
    expect(l).toHaveBeenCalledTimes(1)
  })

  it('without listeners it does nothing; after the last unsubscribe it does nothing', () => {
    const { host, summon } = setup()
    const e1 = new KeyboardEvent('keydown', { key: 'a', bubbles: true, cancelable: true })
    host.dispatchEvent(e1)
    expect(summon.key(e1)).toBe(false)
    expect(e1.defaultPrevented).toBe(false)
    const l = vi.fn()
    const off = summon.onSummon(l)
    off()
    off()
    const e2 = new KeyboardEvent('keydown', { key: 'a', bubbles: true, cancelable: true })
    host.dispatchEvent(e2)
    expect(summon.key(e2)).toBe(false)
    expect(l).not.toHaveBeenCalled()
  })

  it('after dispose, onSummon returns a no-op unsubscribe and A does nothing', () => {
    const { host, summon } = setup()
    summon.dispose()
    const l = vi.fn()
    const off = summon.onSummon(l)
    expect(() => off()).not.toThrow()
    const e = new KeyboardEvent('keydown', { key: 'a', bubbles: true, cancelable: true })
    host.dispatchEvent(e)
    expect(summon.key(e)).toBe(false)
    expect(menu(host)).toBeNull()
  })
})

describe('the corner menu', () => {
  it('is not rendered without a listener, even when the pointer moves', () => {
    const { host } = setup()
    move(host)
    expect(menu(host)).toBeNull()
  })

  it('with a listener it is rendered in the host (outside the surface), shown on pointer move, hidden after 3 s idle', () => {
    const { host, surface, clock, summon } = setup()
    summon.onSummon(() => {})
    const m = menu(host)!
    expect(m.parentElement).toBe(host)
    expect(surface.contains(m)).toBe(false)
    expect(m.hasAttribute('data-shown')).toBe(false)
    move(host)
    expect(m.hasAttribute('data-shown')).toBe(true)
    clock.advance(MENU_HIDE_MS - 1)
    expect(m.hasAttribute('data-shown')).toBe(true)
    move(host)
    clock.advance(MENU_HIDE_MS - 1)
    expect(m.hasAttribute('data-shown')).toBe(true)
    clock.advance(1)
    expect(m.hasAttribute('data-shown')).toBe(false)
    expect(MENU_HIDE_MS).toBe(3000)
  })

  it('hides when the pointer leaves the host', () => {
    const { host, summon } = setup()
    summon.onSummon(() => {})
    move(host)
    host.dispatchEvent(new Event('pointerleave'))
    expect(menu(host)!.hasAttribute('data-shown')).toBe(false)
  })

  it('opens a menu with one "Assistant" item that calls the listeners and closes the menu', () => {
    const { host, summon } = setup()
    const l = vi.fn()
    summon.onSummon(l)
    move(host)
    const b = toggle(host)!
    expect(b.getAttribute('aria-expanded')).toBe('false')
    expect(item(host)!.closest('[role="menu"]')!.hasAttribute('hidden')).toBe(true)
    b.click()
    expect(b.getAttribute('aria-expanded')).toBe('true')
    const entry = item(host)!
    expect(entry.closest('[role="menu"]')!.hasAttribute('hidden')).toBe(false)
    expect(entry.textContent).toBe('Assistant')
    expect(menu(host)!.querySelectorAll('[role="menuitem"]')).toHaveLength(1)
    expect(document.activeElement).toBe(entry)
    entry.click()
    expect(l).toHaveBeenCalledTimes(1)
    expect(b.getAttribute('aria-expanded')).toBe('false')
  })

  it('a click on the button or the item never reaches the host (no click-to-advance)', () => {
    const { host, summon } = setup()
    summon.onSummon(() => {})
    const onHost = vi.fn()
    host.addEventListener('click', onHost)
    toggle(host)!.click()
    item(host)!.click()
    expect(onHost).not.toHaveBeenCalled()
  })

  it('keyboard: the button is a focusable button; focus shows the menu; Esc in the open menu closes it and stops there', () => {
    const { host, summon } = setup()
    summon.onSummon(() => {})
    const b = toggle(host)!
    expect(b.tabIndex).toBe(0)
    expect(b.hidden).toBe(false)
    b.focus()
    expect(document.activeElement).toBe(b)
    expect(menu(host)!.hasAttribute('data-shown')).toBe(true)
    b.click()
    const onHost = vi.fn()
    host.addEventListener('keydown', onHost)
    const e = key(item(host)!, 'Escape')
    expect(e.defaultPrevented).toBe(true)
    expect(onHost).not.toHaveBeenCalled()
    expect(b.getAttribute('aria-expanded')).toBe('false')
    expect(document.activeElement).toBe(b)
    // A closed menu leaves Esc to the show.
    key(b, 'Escape')
    expect(onHost).toHaveBeenCalledTimes(1)
  })

  it('unsubscribing the last listener removes the menu; a new listener brings it back', () => {
    const { host, summon } = setup()
    const off1 = summon.onSummon(() => {})
    const off2 = summon.onSummon(() => {})
    off1()
    expect(menu(host)).not.toBeNull()
    off2()
    expect(menu(host)).toBeNull()
    summon.onSummon(() => {})
    expect(menu(host)).not.toBeNull()
  })

  it('dispose removes the menu and stops its timer and listeners', () => {
    const { host, clock, summon } = setup()
    summon.onSummon(() => {})
    move(host)
    summon.dispose()
    expect(menu(host)).toBeNull()
    expect(() => { clock.advance(MENU_HIDE_MS); move(host) }).not.toThrow()
  })
})

describe('fix round 1', () => {
  it('the Assistant item returns focus to the host when the listener leaves it; a listener that moves focus keeps it', () => {
    const { host, summon } = setup()
    const off = summon.onSummon(() => {})
    toggle(host)!.click()
    item(host)!.click()
    expect(document.activeElement).toBe(host)
    off()
    const input = document.createElement('input')
    summon.layer()!.append(input)
    summon.onSummon(() => input.focus())
    toggle(host)!.click()
    item(host)!.click()
    expect(document.activeElement).toBe(input)
  })

  it('claims: a key in the layer is the layer\'s (Esc excepted); the menu keeps only Enter and Space (and Esc while its list is open); elsewhere no claim', () => {
    const { host, surface, summon } = setup()
    summon.onSummon(() => {})
    const editable = document.createElement('div')
    editable.setAttribute('contenteditable', 'true')
    summon.layer()!.append(editable)
    const ev = (target: EventTarget, k: string) => {
      const e = new KeyboardEvent('keydown', { key: k, bubbles: true, cancelable: true })
      target.dispatchEvent(e)
      return e
    }
    for (const k of [' ', 'n', 'N', 'p', 'PageDown', 'ArrowRight', '3', 'b']) expect(summon.claims(ev(editable, k))).toBe(true)
    expect(summon.claims(ev(editable, 'Escape'))).toBe(false)
    const b = toggle(host)!
    for (const k of ['Enter', ' ']) expect(summon.claims(ev(b, k))).toBe(true)
    for (const k of ['PageDown', 'PageUp', 'n', 'p', 'ArrowRight', 'Escape']) expect(summon.claims(ev(b, k))).toBe(false)
    expect(summon.claims(ev(surface, ' '))).toBeUndefined()
    expect(summon.claims(ev(host, 'n'))).toBeUndefined()
  })

  it('the menu button has aria-controls naming its list', () => {
    const { host, summon } = setup()
    summon.onSummon(() => {})
    const list = menu(host)!.querySelector('[role="menu"]')!
    expect(list.id).not.toBe('')
    expect(toggle(host)!.getAttribute('aria-controls')).toBe(list.id)
  })

  it('a pointer resting on the menu keeps it shown past the idle time; leaving it lets it hide', () => {
    const { host, clock, summon } = setup()
    summon.onSummon(() => {})
    move(host)
    menu(host)!.dispatchEvent(new Event('pointerenter'))
    clock.advance(MENU_HIDE_MS * 2)
    expect(menu(host)!.hasAttribute('data-shown')).toBe(true)
    menu(host)!.dispatchEvent(new Event('pointerleave'))
    move(host)
    clock.advance(MENU_HIDE_MS)
    expect(menu(host)!.hasAttribute('data-shown')).toBe(false)
  })

  it('removing the menu while it holds focus moves focus to the host first', () => {
    const { host, summon } = setup()
    const off = summon.onSummon(() => {})
    toggle(host)!.focus()
    off()
    expect(menu(host)).toBeNull()
    expect(document.activeElement).toBe(host)
  })

  it('a repeated A is consumed without calling the listeners', () => {
    const { host, summon } = setup()
    const l = vi.fn()
    summon.onSummon(l)
    const e = new KeyboardEvent('keydown', { key: 'a', repeat: true, bubbles: true, cancelable: true })
    host.dispatchEvent(e)
    expect(summon.key(e)).toBe(true)
    expect(e.defaultPrevented).toBe(true)
    expect(l).not.toHaveBeenCalled()
  })

  it('a click on the slide that dismisses the open list closes it and does not reach the slide; the next click does', () => {
    const { host, surface, summon } = setup()
    summon.onSummon(() => {})
    const onSlide = vi.fn()
    surface.addEventListener('click', onSlide)
    toggle(host)!.click()
    surface.dispatchEvent(new Event('pointerdown', { bubbles: true }))
    surface.dispatchEvent(new MouseEvent('click', { bubbles: true, cancelable: true, detail: 1 }))
    expect(onSlide).not.toHaveBeenCalled()
    expect(toggle(host)!.getAttribute('aria-expanded')).toBe('false')
    surface.dispatchEvent(new Event('pointerdown', { bubbles: true }))
    surface.dispatchEvent(new MouseEvent('click', { bubbles: true, cancelable: true, detail: 1 }))
    expect(onSlide).toHaveBeenCalledTimes(1)
  })
})

describe('minors (re-review)', () => {
  const ev = (target: EventTarget, k: string) => {
    const e = new KeyboardEvent('keydown', { key: k, bubbles: true, cancelable: true })
    target.dispatchEvent(e)
    return e
  }

  it('A on a non-text element inside the layer (a button, a role=textbox div) never summons; the layer claims it', () => {
    const { summon } = setup()
    const l = vi.fn()
    summon.onSummon(l)
    const button = document.createElement('button')
    const box = document.createElement('div')
    box.setAttribute('role', 'textbox')
    summon.layer()!.append(button, box)
    for (const t of [button, box]) {
      const e = ev(t, 'a')
      expect(summon.key(e)).toBe(false)
      expect(e.defaultPrevented).toBe(false)
      expect(summon.claims(e)).toBe(true)
    }
    expect(l).not.toHaveBeenCalled()
  })

  it('the legacy Esc key name is Esc too: the layer does not claim it', () => {
    const { summon } = setup()
    const box = document.createElement('div')
    summon.layer()!.append(box)
    expect(summon.claims(ev(box, 'Esc'))).toBe(false)
    expect(summon.claims(ev(box, 'Escape'))).toBe(false)
  })

  const openList = (host: HTMLElement) => host.querySelector<HTMLButtonElement>('[data-officeview-show-menu] button[aria-haspopup="menu"]')!.click()
  const click = (t: EventTarget, detail = 1) => t.dispatchEvent(new MouseEvent('click', { bubbles: true, cancelable: true, detail }))

  it('the dismiss flag does not outlive its gesture: cleared by pointercancel, contextmenu, and a pointerup with no click after it', () => {
    const { host, surface, clock, summon } = setup()
    summon.onSummon(() => {})
    const onSlide = vi.fn()
    surface.addEventListener('click', onSlide)
    for (const end of ['pointercancel', 'contextmenu', 'pointerup']) {
      openList(host)
      surface.dispatchEvent(new Event('pointerdown', { bubbles: true }))
      surface.dispatchEvent(new Event(end, { bubbles: true }))
      clock.advance(0)
      const before = onSlide.mock.calls.length
      click(surface)
      expect([end, onSlide.mock.calls.length]).toEqual([end, before + 1])
    }
  })

  it('a pointerup followed at once by its click still swallows that click', () => {
    const { host, surface, summon } = setup()
    summon.onSummon(() => {})
    const onSlide = vi.fn()
    surface.addEventListener('click', onSlide)
    openList(host)
    surface.dispatchEvent(new Event('pointerdown', { bubbles: true }))
    surface.dispatchEvent(new Event('pointerup', { bubbles: true }))
    click(surface)
    expect(onSlide).not.toHaveBeenCalled()
  })

  it('a keyboard click (detail 0) is never swallowed', () => {
    const { host, surface, summon } = setup()
    summon.onSummon(() => {})
    const onSlide = vi.fn()
    surface.addEventListener('click', onSlide)
    openList(host)
    surface.dispatchEvent(new Event('pointerdown', { bubbles: true }))
    click(surface, 0)
    expect(onSlide).toHaveBeenCalledTimes(1)
  })

  it('a pointerdown in the layer\'s own content while the list is open closes the list but does not eat the click on a layer button', () => {
    const { host, summon } = setup()
    summon.onSummon(() => {})
    const button = document.createElement('button')
    const onButton = vi.fn()
    button.addEventListener('click', onButton)
    summon.layer()!.append(button)
    openList(host)
    button.dispatchEvent(new Event('pointerdown', { bubbles: true }))
    click(button)
    expect(onButton).toHaveBeenCalledTimes(1)
    expect(host.querySelector('[data-officeview-show-menu] button[aria-haspopup="menu"]')!.getAttribute('aria-expanded')).toBe('false')
  })
})

describe('follow-ups', () => {
  it('while the list is open every key in the menu is the menu\'s, so arrows and a clicker do not move the show; arrows keep focus on the items', () => {
    const { host, summon } = setup()
    summon.onSummon(() => {})
    toggle(host)!.click()
    const it0 = item(host)!
    expect(document.activeElement).toBe(it0)
    for (const k of ['ArrowRight', 'ArrowLeft', 'ArrowDown', 'ArrowUp', 'PageDown', 'PageUp', 'Home', 'End', 'n', 'p', 'b', '3']) {
      expect(summon.claims(key(it0, k))).toBe(true)
      expect(document.activeElement).toBe(it0)
    }
    for (const k of ['ArrowDown', 'ArrowUp', 'Home', 'End']) expect(key(it0, k).defaultPrevented).toBe(true)
    // Closed again, the button keeps only Enter and Space: a clicker's PageDown is the show's.
    key(it0, 'Escape')
    expect(document.activeElement).toBe(toggle(host))
    expect(summon.claims(key(toggle(host)!, 'PageDown'))).toBe(false)
  })

  it('focus returned to a host that had no tabindex leaves no tabindex once focus moves on, or when disposed', () => {
    const { host, summon } = setup()
    host.removeAttribute('tabindex')
    summon.onSummon(() => {})
    toggle(host)!.click()
    item(host)!.click()
    expect(document.activeElement).toBe(host)
    const elsewhere = document.createElement('button')
    document.body.append(elsewhere)
    elsewhere.focus()
    expect(host.hasAttribute('tabindex')).toBe(false)

    toggle(host)!.click()
    item(host)!.click()
    expect(document.activeElement).toBe(host)
    summon.dispose()
    expect(host.hasAttribute('tabindex')).toBe(false)
  })

  it('the window losing focus (Alt-Tab) keeps the tabindex while the host is still the focused element; moving on later removes it', () => {
    const { host, summon } = setup()
    host.removeAttribute('tabindex')
    summon.onSummon(() => {})
    toggle(host)!.click()
    item(host)!.click()
    expect(document.activeElement).toBe(host)
    // A window blur: the element gets blur but stays the document's active element.
    host.dispatchEvent(new FocusEvent('blur'))
    expect(document.activeElement).toBe(host)
    expect(host.getAttribute('tabindex')).toBe('-1')
    const elsewhere = document.createElement('button')
    document.body.append(elsewhere)
    elsewhere.focus()
    expect(host.hasAttribute('tabindex')).toBe(false)
  })

  it('a host that already had a tabindex keeps it', () => {
    const { host, summon } = setup()
    summon.onSummon(() => {})
    toggle(host)!.click()
    item(host)!.click()
    document.body.append(document.createElement('button'))
    ;(document.body.lastElementChild as HTMLElement).focus()
    summon.dispose()
    expect(host.getAttribute('tabindex')).toBe('-1')
  })

  it('the menu stays shown under hover only on devices that hover, so a tap does not leave it stuck on a touch screen', () => {
    const style = document.createElement('style')
    style.textContent = readFileSync('src/styles/officeview.css', 'utf8')
    document.head.append(style)
    const all = (rules: CSSRuleList): CSSRule[] => Array.from(rules).flatMap((r) => [r, ...('cssRules' in r ? all((r as CSSGroupingRule).cssRules) : [])])
    const rules = all(style.sheet!.cssRules)
    const hovering = rules.filter((r): r is CSSStyleRule =>
      r instanceof CSSStyleRule && r.selectorText.includes('[data-officeview-show-menu]') && r.selectorText.includes(':hover'))
    style.remove()
    expect(hovering.length).toBeGreaterThan(0)
    for (const r of hovering) {
      const media = r.parentRule as CSSMediaRule | null
      expect(media?.media?.mediaText, r.selectorText).toContain('hover: hover')
    }
    // And on touch screens the menu still hides once nothing shows it.
    const touchHide = rules.filter((r): r is CSSStyleRule => r instanceof CSSStyleRule && r.selectorText.includes('[data-officeview-show-menu]:not([data-shown])')
      && (r.parentRule as CSSMediaRule | null)?.media?.mediaText.includes('hover: none') === true)
    expect(touchHide.map((r) => r.style.opacity)).toEqual(['0'])
  })
})
