/**
 * A phone's on-screen keyboard covers the lower part of the viewer while Find is typed in: a match under the keys
 * is not in view, and the Find field itself stays in sight.
 */
import { afterEach, describe, expect, it, vi } from 'vitest'
import { renderHook } from '@testing-library/react'
import type { PageSpec } from '../src/render/paint'
import type { SearchMatch } from '../src/core/search'
import { keepFieldInView, keyboardInset } from '../src/components/paged/keyboardInset'
import { matchInView, useMatchReveal } from '../src/components/paged/useMatchReveal'
import { PAGE_PADDING_PX as PAD } from '../src/components/paged/metrics'

const box = (top: number, bottom: number) => ({ left: 0, right: 390, top, bottom, width: 390, height: bottom - top, x: 0, y: top, toJSON: () => ({}) }) as DOMRect

/** A viewer 64..764 px down the page: a Find field in its bar, and the scrolling pages from 112 px. */
function viewer() {
  const root = document.createElement('div')
  root.setAttribute('data-ov-theme-root', '')
  const input = document.createElement('input')
  const pages = document.createElement('div')
  root.append(input, pages)
  document.body.append(root)
  pages.getBoundingClientRect = () => box(112, 764)
  input.getBoundingClientRect = () => box(72, 104)
  return { root, input, pages }
}
afterEach(() => { document.body.innerHTML = '' })

describe('keyboardInset', () => {
  it('is what the visual viewport leaves uncovered at the bottom of the pages, while a field of the viewer has focus', () => {
    const { input, pages } = viewer()
    // No keyboard: the visual viewport is the whole 844 px screen.
    input.focus()
    expect(keyboardInset(pages, { offsetTop: 0, height: 844 })).toBe(0)
    // The keyboard leaves the top 500 px: 264 px of the pages are under it.
    expect(keyboardInset(pages, { offsetTop: 0, height: 500 })).toBe(264)
    // The page scrolled under the visual viewport by 100 px: 164 px.
    expect(keyboardInset(pages, { offsetTop: 100, height: 500 })).toBe(164)
    // Never more than the pages' own height.
    expect(keyboardInset(pages, { offsetTop: 0, height: 50 })).toBe(652)
  })
  it('is nothing without a focused field of this viewer (a pinch-zoomed page), or without a visual viewport', () => {
    const { input, pages } = viewer()
    expect(keyboardInset(pages, { offsetTop: 0, height: 500 })).toBe(0)
    const elsewhere = document.createElement('input')
    document.body.append(elsewhere)
    elsewhere.focus()
    expect(keyboardInset(pages, { offsetTop: 0, height: 500 })).toBe(0)
    input.focus()
    expect(keyboardInset(pages, null)).toBe(0)
    expect(keyboardInset(null, { offsetTop: 0, height: 500 })).toBe(0)
  })
})

describe('keepFieldInView', () => {
  it('scrolls the focused field back into the visual viewport only when it is outside it', () => {
    const { input, pages } = viewer()
    const scroll = vi.fn()
    input.scrollIntoView = scroll
    expect(keepFieldInView(pages, { offsetTop: 0, height: 500 })).toBe(false)
    input.focus()
    expect(keepFieldInView(pages, { offsetTop: 0, height: 500 })).toBe(false)
    expect(scroll).not.toHaveBeenCalled()
    // The visual viewport now shows 200..700 of the page: the field (72..104) is above it.
    expect(keepFieldInView(pages, { offsetTop: 200, height: 500 })).toBe(true)
    expect(scroll).toHaveBeenCalledWith({ block: 'nearest', inline: 'nearest' })
    // Under the keyboard: a visual viewport that ends at 90.
    expect(keepFieldInView(pages, { offsetTop: 0, height: 90 })).toBe(true)
    expect(scroll).toHaveBeenCalledTimes(2)
  })
})

describe('a match under the keyboard', () => {
  const layout = { specs: [{ widthPx: 800, heightPx: 1000 }, { widthPx: 800, heightPx: 1000 }] as PageSpec[], displayWidth: 800, gap: 16 }
  const fit = { zoom: 1, panX: 0, panY: 0 }
  const pane = (scrollTop: number) => ({ scrollTop, scrollLeft: 0, clientWidth: 868, clientHeight: 600 }) as HTMLElement
  const match = (y: number): SearchMatch => ({ pageIndex: 0, lineIndex: 0, start: 0, end: 3, rects: [{ x: 100, y, width: 60, height: 20 }] })

  it('is not in view, and is revealed a third of the way down what the keyboard leaves', () => {
    // 450 px into the page: in the 600 px pane, but under a keyboard that covers its lower 300 px.
    const m = match(450 - PAD)
    expect(matchInView(pane(0), layout, fit, m)).toBe(true)
    expect(matchInView(pane(0), layout, fit, m, null, 300)).toBe(false)
    const reveal = vi.fn()
    renderHook(() => useMatchReveal({ current: pane(0) }, layout, fit, m, reveal, 0, undefined, 0, () => 300))
    expect(reveal).toHaveBeenCalledTimes(1)
    const [y] = reveal.mock.calls[0]
    // A third of the 300 px left: the match stands 100 px below the top of the view.
    expect(450 - PAD - y).toBe(100)
    expect(matchInView(pane(y + PAD), layout, fit, m, null, 300)).toBe(true)
  })
  it('a match above the keyboard stays where it is; a keyboard that leaves no room is ignored', () => {
    const reveal = vi.fn()
    renderHook(() => useMatchReveal({ current: pane(0) }, layout, fit, match(100), reveal, 0, undefined, 0, () => 300))
    expect(reveal).not.toHaveBeenCalled()
    expect(matchInView(pane(0), layout, fit, match(450 - PAD), null, 580)).toBe(true)
  })
})
