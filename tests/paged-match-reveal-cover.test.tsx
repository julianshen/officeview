/**
 * Issue #238 (3): the Find card lies over the pages' top right corner, so a
 * match under it is not in view, and bringing it into view puts it below the
 * card.
 */
import { describe, expect, it, vi } from 'vitest'
import { renderHook } from '@testing-library/react'
import type { PageSpec } from '../src/render/paint'
import type { SearchMatch } from '../src/core/search'
import { matchInView, useMatchReveal, type Cover } from '../src/components/paged/useMatchReveal'
import { PAGE_PADDING_PX as PAD } from '../src/components/paged/metrics'

const layout = { specs: [{ widthPx: 800, heightPx: 1000 }, { widthPx: 800, heightPx: 1000 }] as PageSpec[], displayWidth: 800, gap: 16 }
const fit = { zoom: 1, panX: 0, panY: 0 }
/** A 868 x 600 viewport scrolled to `scrollTop`. */
const pane = (scrollTop: number) => ({ scrollTop, scrollLeft: 0, clientWidth: 868, clientHeight: 600 }) as HTMLElement
const match = (pageIndex: number, x: number, y: number): SearchMatch => ({ pageIndex, lineIndex: 0, start: 0, end: 3, rects: [{ x, y, width: 60, height: 20 }] })
/** The card: from 512 px across to the right edge, down to 400 px. */
const card: Cover = { left: 512, bottom: 400 }

describe('matchInView with the Find card', () => {
  it('a match under the card is not in view; the same match is, without the card or left of it', () => {
    const under = match(0, 600, 200)
    expect(matchInView(pane(0), layout, fit, under)).toBe(true)
    expect(matchInView(pane(0), layout, fit, under, card)).toBe(false)
    expect(matchInView(pane(0), layout, fit, under, null)).toBe(true)
    // left of the card's columns (content x = client x - padding)
    expect(matchInView(pane(0), layout, fit, match(0, 512 - PAD - 60, 200), card)).toBe(true)
    expect(matchInView(pane(0), layout, fit, match(0, 512 - PAD - 59, 200), card)).toBe(false)
    // below the card
    expect(matchInView(pane(0), layout, fit, match(0, 600, 400 - PAD), card)).toBe(true)
    expect(matchInView(pane(0), layout, fit, match(0, 600, 400 - PAD - 1), card)).toBe(false)
  })

  it('a card that leaves no room below it is ignored', () => {
    expect(matchInView(pane(0), layout, fit, match(0, 600, 200), { left: 512, bottom: 590 })).toBe(true)
  })
})

describe('useMatchReveal with the Find card', () => {
  const run = (el: HTMLElement, m: SearchMatch, cover?: () => Cover | null) => {
    const reveal = vi.fn()
    renderHook(() => useMatchReveal({ current: el }, layout, fit, m, reveal, 0, cover))
    return reveal
  }

  it('a match on screen but under the card is brought below it, even if that shows the page before', () => {
    // page 2 starts at content y 1016; the match is 100 px into it and the view is at its top
    const el = pane(1016 + PAD)
    const m = match(1, 600, 100)
    expect(run(el, m)).not.toHaveBeenCalled()
    const reveal = run(el, m, () => card)
    expect(reveal).toHaveBeenCalledTimes(1)
    const [y, x] = reveal.mock.calls[0]
    expect(x).toBeUndefined()
    // content y at the viewport top: the match ends up at or below the card's bottom edge
    expect(1116 - y).toBeGreaterThanOrEqual(card.bottom)
    expect(1116 + 20 - y).toBeLessThanOrEqual(600)
    expect(y).toBeLessThan(1016)
    // and from there it is in view
    expect(matchInView(pane(y + PAD), layout, fit, m, card)).toBe(true)
  })

  it('a match left of the card, or with no card, keeps the reveal a third of the way down and never above its page', () => {
    const off = match(1, 100, 700)
    for (const cover of [undefined, () => card, () => null]) {
      const reveal = run(pane(0), off, cover)
      expect(reveal).toHaveBeenCalledWith(1716 - 200, undefined)
    }
    expect(run(pane(0), match(1, 100, 50))).toHaveBeenCalledWith(1016, undefined)
  })

  it('the card changing its box re-checks the active match', () => {
    const el = pane(0), m = match(0, 600, 200), reveal = vi.fn()
    let cover: Cover | null = null
    const hook = renderHook(({ rev }) => useMatchReveal({ current: el }, layout, fit, m, reveal, 0, () => cover, rev), { initialProps: { rev: 0 } })
    expect(reveal).not.toHaveBeenCalled()
    cover = card
    hook.rerender({ rev: 1 })
    expect(reveal).toHaveBeenCalledTimes(1)
  })
})
