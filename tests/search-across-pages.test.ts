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
    const ys = findMatches(ordered, 'note').map(m => Math.round(m.rects[0].y))
    expect(ys).toHaveLength(2)
    expect(ys).toEqual([...ys].sort((a, b) => a - b))
  })
})
