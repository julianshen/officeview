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

describe('findMatches over one long paragraph', () => {
  test('reads each piece of a long source a bounded number of times per match', () => {
    // One paragraph of 2000 one-line pieces; every piece holds the query several times.
    const n = 2000, piece = 'tree feet bee '
    const source: LogicalTextSource = { text: piece.repeat(n) }
    let reads = 0
    const lines = Array.from({ length: n }, (_, i) => {
      const logical = { source, start: i * piece.length, end: (i + 1) * piece.length, line: i }
      const s: TextSpan = { text: piece, x: 10, y: 20 + 20 * i, width: piece.length * 8, fontSize: 16, get logical() { reads++; return logical } }
      return line([s])
    })
    const matches = findMatches({ pages: [{ index: 0, lines }] }, 'e')
    expect(matches).toHaveLength(6 * n)
    expect(reads).toBeLessThanOrEqual(40 * matches.length)
  })

  test('answers what the per-match filter over every piece answered, on a mixed index', async () => {
    const { rectsForRange } = await import('../src/core/search')
    // The covered filter findMatches used before the moving pointer, verbatim in effect.
    const reference = (index: TextIndex, query: string) => {
      const needle = query.toLowerCase()
      const matches: Array<Record<string, unknown>> = []
      type Piece = { span: TextSpan; page: TextIndex['pages'][number]; lineIndex: number; offset: number }
      const sources = new Map<LogicalTextSource, Piece[]>()
      for (const page of index.pages) page.lines.forEach((l, lineIndex) => {
        let offset = 0
        for (const s of l.spans) {
          if (s.logical) { const pieces = sources.get(s.logical.source) ?? []; pieces.push({ span: s, page, lineIndex, offset }); sources.set(s.logical.source, pieces) }
          offset += s.text.length
        }
      })
      for (const [src, ranges] of sources) {
        ranges.sort((a, b) => a.span.logical!.start - b.span.logical!.start)
        const haystack = src.text.toLowerCase()
        let from = 0
        for (;;) {
          const at = haystack.indexOf(needle, from)
          if (at < 0) break
          const end = at + needle.length
          const covered = ranges.filter(r => r.span.logical!.end > at && r.span.logical!.start < end)
          if (covered.length) {
            const first = covered[0]
            const byPage = new Map<number, unknown[]>()
            for (const r of covered) {
              const lg = r.span.logical!
              const rects = byPage.get(r.page.index) ?? []
              rects.push(...rectsForRange(r.page.lines[r.lineIndex], r.offset + Math.max(0, at - lg.start), r.offset + Math.min(r.span.text.length, end - lg.start)))
              byPage.set(r.page.index, rects)
            }
            const pages = [...byPage].map(([pageIndex, rects]) => ({ pageIndex, rects }))
            const start = first.offset + Math.max(0, at - first.span.logical!.start)
            matches.push({ pageIndex: first.page.index, lineIndex: first.lineIndex, start,
              end: Math.min(first.page.lines[first.lineIndex].text.length, start + needle.length), rects: pages[0].rects,
              ...(pages.length > 1 ? { pages } : {}), logical: { source: src, start: at, end } })
          }
          from = end
        }
      }
      for (const page of index.pages) page.lines.forEach((l, li) => {
        if (l.spans.some(s => s.logical)) return
        const haystack = l.text.toLowerCase()
        let from = 0
        for (;;) {
          const at = haystack.indexOf(needle, from)
          if (at < 0) break
          matches.push({ pageIndex: page.index, lineIndex: li, start: at, end: at + needle.length, rects: rectsForRange(l, at, at + needle.length) })
          from = at + needle.length
        }
      })
      const y = (m: Record<string, unknown>) => (m.rects as Array<{ x: number; y: number }>)[0]?.y ?? 0
      const x = (m: Record<string, unknown>) => (m.rects as Array<{ x: number; y: number }>)[0]?.x ?? 0
      return matches.sort((a, b) => (a.pageIndex as number) - (b.pageIndex as number) || y(a) - y(b) || x(a) - x(b))
    }
    const a: LogicalTextSource = { text: 'one two three two one' }
    const b: LogicalTextSource = { text: 'two￼two  two' }
    const index: TextIndex = { pages: [
      { index: 0, lines: [
        line([span('one two ', 10, 20, { source: a, start: 0, end: 8 }), span('', 74, 20, { source: a, start: 8, end: 8 })]),
        // a piece recorded twice over the same range, and one overlapping it
        line([span('three ', 10, 40, { source: a, start: 8, end: 14 }), span('three ', 10, 40, { source: a, start: 8, end: 14 })]),
        line([span('ee two', 10, 60, { source: a, start: 10, end: 16 })]),
        line([span('a two legacy', 10, 80)]),
        line([span('two', 10, 100, { source: b, start: 0, end: 3 }), span('two', 40, 100, { source: b, start: 4, end: 7 })]),
      ] },
      { index: 1, lines: [
        line([span('two one', 10, 20, { source: a, start: 14, end: 21 })]),
        line([span('two', 10, 40, { source: b, start: 9, end: 12 })]),
      ] },
    ] }
    for (const query of ['two', 'o', 'e two', 'three two', 'two one', 'ee', 'two  two', 'legacy', 'a']) {
      expect(findMatches(index, query)).toEqual(reference(index, query))
    }
  })
})

describe('a match must be drawn in full', () => {
  // 'gamma delta' never reached the page (a footnote's dropped continuation, say); the space before it is a wrap
  const source: LogicalTextSource = { text: 'alpha beta gamma delta' }
  const index: TextIndex = {
    pages: [{ index: 0, lines: [
      line([span('alpha', 10, 100, { source, start: 0, end: 5, line: 0 })]),
      line([span('beta', 10, 120, { source, start: 6, end: 10, line: 1 })]),
    ] }],
  }

  test('a phrase running into undrawn text is not found', () => {
    expect(findMatches(index, 'beta gamma')).toHaveLength(0)
    expect(findMatches(index, 'a gam')).toHaveLength(0)
    expect(findMatches(index, 'gamma')).toHaveLength(0)
  })

  test('the space a wrap swallowed may stay undrawn', () => {
    expect(findMatches(index, 'alpha beta')).toHaveLength(1)
    expect(findMatches(index, 'beta')).toHaveLength(1)
  })
})
