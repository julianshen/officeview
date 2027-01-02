import { describe, expect, test } from 'vitest'
import type { IndexLine, TextIndex } from '../src/core/search'
import { LOUPE, MENU_HEIGHT, allRange, caretBox, edgeScroll, extendFromWord, findQuery, loupePlace, loupeZoom, menuPlace, moveEnd, wordAt } from '../src/components/paged/touchSelect'

/** A line of 10px-wide characters starting at x=100. */
function line(text: string, top: number, rtl = false): IndexLine {
  const words = text.split(/(?<= )/)
  let x = rtl ? 100 + text.length * 10 : 100
  const spans = words.map(word => {
    const width = word.length * 10
    if (rtl) x -= width
    const span = { text: word, x, y: top + 12, width, fontSize: 12 }
    if (!rtl) x += width
    return span
  })
  return { spans, text, y: top + 12, top, bottom: top + 16 }
}
const index: TextIndex = { pages: [
  { index: 0, lines: [line('alpha beta gamma', 100), line('second line here', 120)] },
  { index: 1, lines: [line('next page text', 100)] },
] }
const at = (pageIndex: number, lineIndex: number, charIndex: number) => ({ pageIndex, lineIndex, charIndex })

describe('caretBox', () => {
  test('a start stands at the leading edge of its character, an end at the trailing edge of the one before', () => {
    expect(caretBox(index, at(0, 0, 6), 'start')).toEqual({ pageIndex: 0, x: 160, top: 100, bottom: 116 })
    expect(caretBox(index, at(0, 0, 10), 'end')).toEqual({ pageIndex: 0, x: 200, top: 100, bottom: 116 })
  })
  test('line edges: an end at the line start and a start at the line end still have a place', () => {
    expect(caretBox(index, at(0, 0, 0), 'end')?.x).toBe(100)
    expect(caretBox(index, at(0, 0, 16), 'start')?.x).toBe(260)
  })
  test('a right-to-left line mirrors the edges, against the rectangle the highlight paints', () => {
    const rtl: TextIndex = { pages: [{ index: 0, lines: [line('alpha beta gamma', 100, true)] }] }
    // "alpha " is the rightmost span (x 200..260). Without recorded unit edges its first character paints at 200..210:
    // a start takes that rectangle's right edge, and an end takes the left edge of the last character's (140..150).
    expect(caretBox(rtl, at(0, 0, 0), 'start')?.x).toBe(210)
    expect(caretBox(rtl, at(0, 0, 16), 'end')?.x).toBe(140)
  })
  test('shaped right-to-left text in one span: each end takes its character\'s recorded edge', () => {
    // Two right-to-left characters in one span at x 100..120: the first stands at 110..120 and leads on its right.
    const placement = { x: 100, y: 112, width: 20, top: 100, bottom: 116, transform: { a: 1, b: 0, c: 0, d: 1, e: 0, f: 0 }, edges: [20, 10, 10, 0] }
    const shaped: TextIndex = { pages: [{ index: 0, lines: [{
      spans: [{ text: '\u05d0\u05d1', x: 100, y: 112, width: 20, fontSize: 12, placement }], text: '\u05d0\u05d1', y: 112, top: 100, bottom: 116,
    }] }] }
    expect(caretBox(shaped, at(0, 0, 0), 'start')?.x).toBe(120)
    expect(caretBox(shaped, at(0, 0, 2), 'end')?.x).toBe(100)
    // The boundary between the two: the end of the first and the start of the second are the same place.
    expect(caretBox(shaped, at(0, 0, 1), 'end')?.x).toBe(110)
    expect(caretBox(shaped, at(0, 0, 1), 'start')?.x).toBe(110)
  })
  test('no line, no place', () => {
    expect(caretBox(index, at(0, 9, 0), 'start')).toBeUndefined()
    expect(caretBox(index, at(7, 0, 0), 'start')).toBeUndefined()
  })
})

describe('press and drag', () => {
  const word = wordAt(index, at(0, 0, 7))!
  test('the held word is selected', () => {
    expect(word).toEqual({ start: at(0, 0, 6), end: at(0, 0, 10) })
    expect(wordAt(index, at(0, 5, 0))).toBeUndefined()
  })
  test('the range grows to the finger on either side and never loses the word', () => {
    expect(extendFromWord(word, at(0, 1, 4))).toEqual({ range: { start: at(0, 0, 6), end: at(0, 1, 4) }, side: 'end' })
    expect(extendFromWord(word, at(0, 0, 2))).toEqual({ range: { start: at(0, 0, 2), end: at(0, 0, 10) }, side: 'start' })
    expect(extendFromWord(word, at(0, 0, 8))).toEqual({ range: word, side: 'end' })
    expect(extendFromWord(word, at(1, 0, 3)).range.end).toEqual(at(1, 0, 3))
  })
})

describe('a dragged handle', () => {
  test('moves its end, swaps sides when it passes the other end, and never collapses the selection', () => {
    expect(moveEnd(at(0, 0, 6), at(0, 1, 2))).toEqual({ range: { start: at(0, 0, 6), end: at(0, 1, 2) }, side: 'end' })
    expect(moveEnd(at(0, 0, 6), at(0, 0, 1))).toEqual({ range: { start: at(0, 0, 1), end: at(0, 0, 6) }, side: 'start' })
    expect(moveEnd(at(0, 0, 6), at(0, 0, 6))).toBeUndefined()
  })
})

describe('the loupe', () => {
  test('magnifies more when the page is shown smaller, within 1.5x to 4x', () => {
    expect(loupeZoom(1)).toBe(1.5)
    expect(loupeZoom(0.5)).toBe(2.5)
    expect(loupeZoom(0.1)).toBe(4)
    expect(loupeZoom(0)).toBe(1.5)
  })
  test('sits above the line, centred on the caret, inside its layer; below when there is no room above', () => {
    const layer = { width: 390, height: 800 }
    expect(loupePlace({ x: 200, top: 300, bottom: 316 }, layer)).toEqual({ left: 200 - LOUPE.width / 2, top: 300 - LOUPE.height - LOUPE.gap })
    expect(loupePlace({ x: 5, top: 300, bottom: 316 }, layer).left).toBe(4)
    expect(loupePlace({ x: 389, top: 300, bottom: 316 }, layer).left).toBe(390 - LOUPE.width - 4)
    expect(loupePlace({ x: 200, top: 20, bottom: 36 }, layer).top).toBeGreaterThan(36)
  })
})

describe('edgeScroll', () => {
  test('nothing in the middle, faster toward and past an edge, capped', () => {
    expect(edgeScroll(400, 0, 800)).toBe(0)
    expect(edgeScroll(790, 0, 800)).toBeGreaterThan(0)
    expect(edgeScroll(10, 0, 800)).toBeLessThan(0)
    expect(edgeScroll(799, 0, 800)).toBeGreaterThan(edgeScroll(770, 0, 800))
    expect(edgeScroll(5000, 0, 800)).toBe(18)
    expect(edgeScroll(-5000, 0, 800)).toBe(-18)
  })
  test('a pane too short to have a middle never scrolls by itself', () => {
    expect(edgeScroll(5, 0, 100)).toBe(0)
  })
})

describe('allRange', () => {
  test('runs from the first character of the first page to the last of the last', () => {
    expect(allRange(index)).toEqual({ start: at(0, 0, 0), end: at(1, 0, 14) })
  })
  test('skips pages and lines without text at either end; nothing for a document without text', () => {
    const blank = (top: number) => line('', top)
    const padded: TextIndex = { pages: [{ index: 0, lines: [] }, { index: 1, lines: [blank(80), line('only words', 100), blank(120)] }, { index: 2, lines: [blank(100)] }] }
    expect(allRange(padded)).toEqual({ start: at(1, 1, 0), end: at(1, 1, 10) })
    expect(allRange({ pages: [{ index: 0, lines: [blank(100)] }] })).toBeUndefined()
  })
})

describe('findQuery', () => {
  test('is the text on one line, trimmed, and no longer than 200 characters', () => {
    expect(findQuery('  alpha\n beta\t gamma ')).toBe('alpha beta gamma')
    expect(findQuery(' \n ')).toBe('')
    expect(findQuery('word '.repeat(80))).toHaveLength(199)
  })
})

describe('menuPlace', () => {
  const view = { top: 1000, height: 600, width: 390 }
  const word = { start: { left: 100, top: 1300 }, end: { left: 160, bottom: 1316 } }
  test('stands above a selection in view, centred on a one-line selection', () => {
    expect(menuPlace(word, view, 200)).toEqual({ left: 30, top: 1300 - MENU_HEIGHT - 10 })
  })
  test('goes under the end when there is no room above the start', () => {
    const top = { start: { left: 100, top: 1010 }, end: { left: 160, bottom: 1026 } }
    expect(menuPlace(top, view, 200).top).toBe(1026 + 35)
  })
  test('a selection past both edges of the view (Select all) keeps the menu at the top of the view, centred', () => {
    const all = { start: { left: 40, top: 20 }, end: { left: 300, bottom: 5000 } }
    expect(menuPlace(all, view, 200)).toEqual({ left: 95, top: 1008 })
  })
  test('stays inside the pane at either side, whatever the selection\'s place', () => {
    expect(menuPlace({ start: { left: 5, top: 1300 }, end: { left: 15, bottom: 1316 } }, view, 200).left).toBe(4)
    expect(menuPlace({ start: { left: 370, top: 1300 }, end: { left: 385, bottom: 1316 } }, view, 200).left).toBe(186)
  })
  test('a selection scrolled out of view keeps its menu with it', () => {
    const gone = { start: { left: 100, top: 100 }, end: { left: 160, bottom: 116 } }
    expect(menuPlace(gone, view, 200).top).toBe(100 - MENU_HEIGHT - 10)
  })
})
