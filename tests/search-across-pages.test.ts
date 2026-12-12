import { describe, test, expect } from 'vitest'
import { findMatches, type IndexLine, type TextIndex, type TextSpan } from '../src/core/search'
import type { LogicalTextSource } from '../src/core/text-recording'

function span(text: string, x: number, y: number, logical?: TextSpan['logical']): TextSpan {
  return { text, x, y, width: text.length * 8, fontSize: 16, ...(logical ? { logical } : {}) }
}

function line(spans: TextSpan[]): IndexLine {
  const y = spans[0].y
  return { spans, text: spans.map(s => s.text).join(''), y, top: y - 14, bottom: y + 4 }
}

describe('search across pages', () => {
  const source: LogicalTextSource = { text: 'alpha beta gamma' }
  const index: TextIndex = {
    pages: [
      { index: 0, lines: [line([span('alpha beta', 10, 100, { source, start: 0, end: 10, line: 0 })])] },
      { index: 1, lines: [line([span('gamma', 10, 60, { source, start: 11, end: 16, line: 1 })])] },
    ],
  }

  test('finds a phrase whose source continues on the next page', () => {
    const matches = findMatches(index, 'beta gamma')
    expect(matches).toHaveLength(1)
    const m = matches[0]
    expect(m.pageIndex).toBe(0)
    expect(m.pages!.map(p => p.pageIndex)).toEqual([0, 1])
    for (const p of m.pages!) expect(p.rects.length).toBeGreaterThanOrEqual(1)
    expect(m.rects).toEqual(m.pages![0].rects)
    // 'beta' is characters 6..10 of the 80px-wide 'alpha beta' span starting at x=10
    expect(m.pages![0].rects).toHaveLength(1)
    expect(m.pages![0].rects[0].x).toBeCloseTo(10 + 6 * 8)
    expect(m.pages![0].rects[0].width).toBeCloseTo(4 * 8)
    // 'gamma' fills the whole 40px span on page 1
    expect(m.pages![1].rects).toHaveLength(1)
    expect(m.pages![1].rects[0].x).toBeCloseTo(10)
    expect(m.pages![1].rects[0].width).toBeCloseTo(5 * 8)
    expect(m.pages![1].rects[0].y).toBeCloseTo(60 - 14)
  })

  test('a match on one page has no pages field', () => {
    expect(findMatches(index, 'alpha')[0].pages).toBeUndefined()
  })

  test('matches on a page come in reading order', () => {
    const footSource: LogicalTextSource = { text: 'foot note' }
    const ordered: TextIndex = {
      pages: [{
        index: 0,
        lines: [
          line([span('foot note', 10, 500, { source: footSource, start: 0, end: 9, line: 0 })]),
          line([span('note', 10, 100)]),
        ],
      }],
    }
    const found = findMatches(ordered, 'note')
    expect(found.map(m => Math.round(m.rects[0].y))).toEqual([86, 486])
    expect(found.map(m => m.lineIndex)).toEqual([1, 0])
  })

  test('two matches of one source on different pages come in page order', () => {
    const twice: LogicalTextSource = { text: 'beta beta' }
    const pageOf = (i: number, spans: TextSpan[]) => ({ index: i, lines: [line(spans)] })
    const idx: TextIndex = {
      // listed with page 1 first, so only the final sort can order them
      pages: [
        pageOf(1, [span('beta', 10, 60, { source: twice, start: 5, end: 9, line: 1 })]),
        pageOf(0, [span('beta ', 10, 100, { source: twice, start: 0, end: 5, line: 0 })]),
      ],
    }
    const found = findMatches(idx, 'beta')
    expect(found.map(m => m.pageIndex)).toEqual([0, 1])
    expect(found.map(m => m.logical!.start)).toEqual([0, 5])
    expect(found.every(m => m.pages === undefined)).toBe(true)
    expect(found[0].rects[0].x).toBeCloseTo(10)
    expect(found[0].rects[0].width).toBeCloseTo(4 * 8)
    expect(found[1].rects[0].y).toBeCloseTo(60 - 14)
  })

  test('several matches of one source on a page come in reading order of their rects', () => {
    const twice: LogicalTextSource = { text: 'beta beta' }
    const idx: TextIndex = {
      pages: [{ index: 0, lines: [
        line([span('beta', 10, 200, { source: twice, start: 5, end: 9, line: 1 })]),
        line([span('beta ', 10, 100, { source: twice, start: 0, end: 5, line: 0 })]),
      ] }],
    }
    expect(findMatches(idx, 'beta').map(m => m.logical!.start)).toEqual([0, 5])
  })

  test('matches at the same height come in left-to-right order', () => {
    const idx: TextIndex = {
      pages: [{ index: 0, lines: [
        line([span('note', 200, 100)]),
        line([span('note', 10, 100)]),
      ] }],
    }
    expect(findMatches(idx, 'note').map(m => Math.round(m.rects[0].x))).toEqual([10, 200])
  })

  test('matches that tie on page, y and x keep the order they were found in', () => {
    const a: LogicalTextSource = { text: 'tie' }, b: LogicalTextSource = { text: 'tie' }
    const idx: TextIndex = {
      pages: [{ index: 0, lines: [
        line([span('tie', 10, 100, { source: a, start: 0, end: 3, line: 0 })]),
        line([span('tie', 10, 100, { source: b, start: 0, end: 3, line: 0 })]),
      ] }],
    }
    const sources = findMatches(idx, 'tie').map(m => m.logical!.source)
    expect(sources).toHaveLength(2)
    expect(sources[0]).toBe(a)
    expect(sources[1]).toBe(b)
  })
})
