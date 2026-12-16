import { describe, expect, it } from 'vitest'
import type { ViewerPosition } from 'officeview'
import { createDocumentTools } from '../src/index'
import type { DocumentToolsLimits } from '../src/types'
import { fakeViewer } from './fake'

function tools(viewer: ReturnType<typeof fakeViewer>, limits?: Partial<DocumentToolsLimits>) {
  return createDocumentTools(viewer.asRef(), { limits })
}

const at = (overrides: Partial<ViewerPosition>): ViewerPosition => ({ kind: 'document', page: 0, count: 10, presenting: false, ...overrides })

describe('search', () => {
  it('passes the query, case sensitivity and the match cap to the controller', async () => {
    const v = fakeViewer()
    await tools(v).run('search', { query: 'x', case_sensitive: true })
    expect(v.calls.search).toEqual([['x', { caseSensitive: true, limit: 20 }]])
  })

  it('defaults case sensitivity to false and honours limits.searchMatches', async () => {
    const v = fakeViewer()
    await tools(v, { searchMatches: 5 }).run('search', { query: 'x' })
    expect(v.calls.search).toEqual([['x', { caseSensitive: false, limit: 5 }]])
  })

  it('numbers matches and pages from 1', async () => {
    const v = fakeViewer({
      search: async (query) => ({
        query,
        total: 2,
        matches: [
          { index: 0, page: 0, snippet: 'a cat' },
          { index: 1, page: 4, snippet: 'the cat' },
        ],
      }),
    })
    expect(await tools(v).run('search', { query: 'cat' })).toEqual({
      query: 'cat',
      total: 2,
      truncated: false,
      matches: [
        { match: 1, page: 1, snippet: 'a cat' },
        { match: 2, page: 5, snippet: 'the cat' },
      ],
    })
  })

  it('names the member slide on a deck', async () => {
    const v = fakeViewer({
      where: () => at({ kind: 'slides' }),
      search: async (query) => ({ query, total: 1, matches: [{ index: 0, page: 2, snippet: 's' }] }),
    })
    const result = (await tools(v).run('search', { query: 's' })) as { matches: Array<Record<string, unknown>> }
    expect(result.matches).toEqual([{ match: 1, slide: 3, snippet: 's' }])
  })

  it('gives a sheet match its sheet name, sheet number and cell', async () => {
    const v = fakeViewer({
      where: () => at({ kind: 'sheets' }),
      search: async (query) => ({ query, total: 1, matches: [{ index: 0, page: 1, sheet: 'Notes', cell: 'C4', snippet: 'hit' }] }),
    })
    const result = (await tools(v).run('search', { query: 'hit' })) as { matches: Array<Record<string, unknown>> }
    expect(result.matches).toEqual([{ match: 1, sheet: 'Notes', sheet_number: 2, cell: 'C4', snippet: 'hit' }])
  })

  it('treats a match with a sheet as a sheet match whatever the document kind says', async () => {
    const v = fakeViewer({
      where: () => at({ kind: 'document' }),
      search: async (query) => ({ query, total: 1, matches: [{ index: 0, page: 0, sheet: 'Data', cell: 'A1' }] }),
    })
    const result = (await tools(v).run('search', { query: 'q' })) as { matches: Array<Record<string, unknown>> }
    expect(result.matches).toEqual([{ match: 1, sheet: 'Data', sheet_number: 1, cell: 'A1' }])
  })

  it('gives sheet_number only for a match without a sheet name on a workbook whose outline names sheets', async () => {
    const v = fakeViewer({
      where: () => at({ kind: 'sheets' }),
      outline: async () => ({ kind: 'sheets', count: 3, sheets: ['A', 'B', 'C'], copyAllowed: true }),
      search: async (query) => ({ query, total: 1, matches: [{ index: 0, page: 2, cell: 'A1' }] }),
    })
    const result = (await tools(v).run('search', { query: 'q' })) as { matches: Array<Record<string, unknown>> }
    expect(result.matches).toEqual([{ match: 1, sheet_number: 3, cell: 'A1' }])
    expect(v.calls.outline).toHaveLength(1)
  })

  it('labels matches by page on a workbook without sheet names (a units-mode stream), asking outline once', async () => {
    const v = fakeViewer({
      where: () => at({ kind: 'sheets' }),
      outline: async () => ({ kind: 'sheets', count: 4, copyAllowed: true }),
      search: async (query) => ({ query, total: 2, matches: [{ index: 0, page: 2 }, { index: 1, page: 3 }] }),
    })
    const result = (await tools(v).run('search', { query: 'q' })) as { matches: Array<Record<string, unknown>> }
    expect(result.matches).toEqual([{ match: 1, page: 3 }, { match: 2, page: 4 }])
    expect(v.calls.outline).toHaveLength(1)
  })

  it('does not call outline', async () => {
    const v = fakeViewer({ search: async (query) => ({ query, total: 1, matches: [{ index: 0, page: 0 }] }) })
    await tools(v).run('search', { query: 'q' })
    expect(v.calls.outline).toEqual([])
  })

  it('leaves out snippet when the controller gave none', async () => {
    const v = fakeViewer({ search: async (query) => ({ query, total: 1, matches: [{ index: 0, page: 0 }] }) })
    const result = (await tools(v).run('search', { query: 'q' })) as { matches: Array<Record<string, unknown>> }
    expect(Object.keys(result.matches[0])).toEqual(['match', 'page'])
  })

  it('cuts 45 matches to 20, keeps the real total and says so', async () => {
    const matches = Array.from({ length: 45 }, (_, i) => ({ index: i, page: i }))
    const v = fakeViewer({ search: async (query) => ({ query, total: 45, matches }) })
    const result = (await tools(v).run('search', { query: 'q' })) as { total: number; truncated: boolean; matches: Array<{ match: number }> }
    expect(result.matches).toHaveLength(20)
    expect(result.matches[19].match).toBe(20)
    expect(result.total).toBe(45)
    expect(result.truncated).toBe(true)
  })

  it('reports truncated when the controller already cut to the limit and the total is larger', async () => {
    const matches = Array.from({ length: 20 }, (_, i) => ({ index: i, page: i }))
    const v = fakeViewer({ search: async (query) => ({ query, total: 31, matches }) })
    const result = (await tools(v).run('search', { query: 'q' })) as { total: number; truncated: boolean; matches: unknown[] }
    expect(result.matches).toHaveLength(20)
    expect(result).toMatchObject({ total: 31, truncated: true })
  })

  it('cuts a 400-character snippet to 160 characters ending in an ellipsis', async () => {
    const v = fakeViewer({ search: async (query) => ({ query, total: 1, matches: [{ index: 0, page: 0, snippet: 'x'.repeat(400) }] }) })
    const result = (await tools(v).run('search', { query: 'q' })) as { matches: Array<{ snippet: string }> }
    expect(result.matches[0].snippet).toBe(`${'x'.repeat(159)}…`)
    expect(result.matches[0].snippet).toHaveLength(160)
  })

  it('keeps a snippet of exactly 160 characters whole', async () => {
    const v = fakeViewer({ search: async (query) => ({ query, total: 1, matches: [{ index: 0, page: 0, snippet: 'y'.repeat(160) }] }) })
    const result = (await tools(v).run('search', { query: 'q' })) as { matches: Array<{ snippet: string }> }
    expect(result.matches[0].snippet).toBe('y'.repeat(160))
  })

  it('never splits a surrogate pair when cutting a snippet', async () => {
    const snippet = `${'a'.repeat(158)}😀${'b'.repeat(50)}`
    const v = fakeViewer({ search: async (query) => ({ query, total: 1, matches: [{ index: 0, page: 0, snippet }] }) })
    const result = (await tools(v, { snippetChars: 160 }).run('search', { query: 'q' })) as { matches: Array<{ snippet: string }> }
    const cut = result.matches[0].snippet
    expect(cut).toBe(`${'a'.repeat(158)}…`)
    expect(cut.length).toBeLessThanOrEqual(160)
    expect(() => encodeURIComponent(cut)).not.toThrow()
  })

  it('honours limits.snippetChars', async () => {
    const v = fakeViewer({ search: async (query) => ({ query, total: 1, matches: [{ index: 0, page: 0, snippet: 'abcdefghij' }] }) })
    const result = (await tools(v, { snippetChars: 5 }).run('search', { query: 'q' })) as { matches: Array<{ snippet: string }> }
    expect(result.matches[0].snippet).toBe('abcd…')
  })

  it('passes controller errors through', async () => {
    const v = fakeViewer({ search: async () => ({ error: 'empty-query', message: 'the query is empty' }) })
    expect(await tools(v).run('search', { query: '' })).toEqual({ error: 'empty-query', message: 'the query is empty' })
  })

  it('answers not-ready with retry when the controller rejects with the OfficeFile shape', async () => {
    const v = fakeViewer({
      search: async () => {
        throw new Error('not-ready: still loading')
      },
    })
    expect(await tools(v).run('search', { query: 'q' })).toEqual({ error: 'not-ready', message: 'still loading', retry: true })
  })

  it('is JSON-clean', async () => {
    const v = fakeViewer({
      where: () => at({ kind: 'sheets' }),
      search: async (query) => ({ query, total: 1, matches: [{ index: 0, page: 0, sheet: 'S', cell: 'A1' }] }),
    })
    const result = await tools(v).run('search', { query: 'q' })
    expect(JSON.parse(JSON.stringify(result))).toEqual(result)
  })
})

describe('show_match', () => {
  it('maps match 3 to showMatch(2) and returns the 1-based page', async () => {
    const v = fakeViewer({ showMatch: async () => ({ page: 6 }), where: () => at({ page: 6 }) })
    expect(await tools(v).run('show_match', { match: 3 })).toEqual({ match: 3, page: 7 })
    expect(v.calls.showMatch).toEqual([[2]])
  })

  it('names the member slide on a deck', async () => {
    const v = fakeViewer({ showMatch: async () => ({ page: 1 }), where: () => at({ kind: 'slides', page: 1 }) })
    expect(await tools(v).run('show_match', { match: 1 })).toEqual({ match: 1, slide: 2 })
  })

  it('names the sheet and its 1-based number on a workbook', async () => {
    const v = fakeViewer({ showMatch: async () => ({ page: 2 }), where: () => at({ kind: 'sheets', page: 2, sheet: 'Totals', cell: 'B2' }) })
    expect(await tools(v).run('show_match', { match: 4 })).toEqual({ match: 4, sheet: 'Totals', sheet_number: 3 })
  })

  it('gives the sheet number only when where() reports another page than the match', async () => {
    const v = fakeViewer({ showMatch: async () => ({ page: 2 }), where: () => at({ kind: 'sheets', page: 1, sheet: 'Sheet2', cell: 'B2' }) })
    const result = await tools(v).run('show_match', { match: 4 })
    expect(result).toEqual({ match: 4, sheet_number: 3 })
  })

  it('passes no-such-match through, and answers search-changed with its own message', async () => {
    const missing = fakeViewer({ showMatch: async () => ({ error: 'no-such-match', message: 'm no-such-match' }) })
    expect(await tools(missing).run('show_match', { match: 9 })).toEqual({ error: 'no-such-match', message: 'm no-such-match' })
    const changed = fakeViewer({ showMatch: async () => ({ error: 'search-changed', message: 'm search-changed' }) })
    expect(await tools(changed).run('show_match', { match: 9 })).toMatchObject({ error: 'search-changed', message: expect.stringMatching(/person changed the search/) })
  })
})

describe('go_to', () => {
  it('maps page 5 to page index 4', async () => {
    const v = fakeViewer({ goTo: async () => at({ page: 4 }) })
    expect(await tools(v).run('go_to', { page: 5 })).toEqual({ kind: 'document', page: 5, count: 10, presenting: false })
    expect(v.calls.goTo).toEqual([[{ page: 4 }]])
  })

  it('maps slide 2 to slide index 1 and names the member slide', async () => {
    const v = fakeViewer({ goTo: async () => at({ kind: 'slides', page: 1, count: 8, presenting: true }) })
    expect(await tools(v).run('go_to', { slide: 2 })).toEqual({ kind: 'slides', slide: 2, count: 8, presenting: true })
    expect(v.calls.goTo).toEqual([[{ slide: 1 }]])
  })

  it('passes a sheet name through', async () => {
    const v = fakeViewer({ goTo: async () => at({ kind: 'sheets', page: 1, count: 3, sheet: 'Notes' }) })
    expect(await tools(v).run('go_to', { sheet: 'Notes' })).toEqual({ kind: 'sheets', sheet: 'Notes', sheet_number: 2, count: 3, presenting: false })
    expect(v.calls.goTo).toEqual([[{ sheet: 'Notes' }]])
  })

  it('maps sheet_number 2 to sheet index 1 and reports the cell', async () => {
    const v = fakeViewer({ goTo: async () => at({ kind: 'sheets', page: 1, count: 3, sheet: 'Notes', cell: 'A1' }) })
    expect(await tools(v).run('go_to', { sheet_number: 2 })).toEqual({
      kind: 'sheets',
      sheet: 'Notes',
      sheet_number: 2,
      count: 3,
      presenting: false,
      cell: 'A1',
    })
    expect(v.calls.goTo).toEqual([[{ sheet: 1 }]])
  })

  it('omits the sheet name when the controller gave none on a workbook whose outline names sheets', async () => {
    const v = fakeViewer({
      goTo: async () => at({ kind: 'sheets', page: 0, count: 1 }),
      outline: async () => ({ kind: 'sheets', count: 1, sheets: ['Only'], copyAllowed: true }),
    })
    const result = (await tools(v).run('go_to', { sheet_number: 1 })) as Record<string, unknown>
    expect(result).toEqual({ kind: 'sheets', sheet_number: 1, count: 1, presenting: false })
  })

  it('answers page on a workbook without sheet names (a units-mode stream)', async () => {
    const v = fakeViewer({
      goTo: async () => at({ kind: 'sheets', page: 1, count: 4 }),
      where: () => at({ kind: 'sheets', page: 1, count: 4 }),
      outline: async () => ({ kind: 'sheets', count: 4, copyAllowed: true }),
    })
    expect(await tools(v).run('go_to', { page: 2 })).toEqual({ kind: 'sheets', page: 2, count: 4, presenting: false })
    expect(v.calls.goTo).toEqual([[{ page: 1 }]])
  })

  it('does not ask outline when the position names its sheet', async () => {
    const v = fakeViewer({ goTo: async () => at({ kind: 'sheets', page: 1, count: 3, sheet: 'Notes' }) })
    await tools(v).run('go_to', { sheet: 'Notes' })
    expect(v.calls.outline).toEqual([])
  })

  it('answers a controller no-such-page in 1-based numbers', async () => {
    const v = fakeViewer({
      goTo: async () => ({ error: 'no-such-page', message: 'page 40 does not exist; pages are 0 to 4' }),
      where: () => ({ kind: 'document', page: 0, count: 5, presenting: false }),
    })
    expect(await tools(v).run('go_to', { page: 41 })).toEqual({ error: 'no-such-page', message: 'page 41 does not exist; there are 5 pages, numbered from 1.' })
  })

  it('is JSON-clean', async () => {
    const v = fakeViewer({ goTo: async () => at({ page: 0 }) })
    const result = await tools(v).run('go_to', { page: 1 })
    expect(JSON.parse(JSON.stringify(result))).toEqual(result)
  })
})

describe('show_match on a workbook without sheet names', () => {
  it('answers the page (a units-mode stream)', async () => {
    const v = fakeViewer({
      showMatch: async () => ({ page: 2 }),
      where: () => at({ kind: 'sheets', page: 2, count: 4 }),
      outline: async () => ({ kind: 'sheets', count: 4, copyAllowed: true }),
    })
    expect(await tools(v).run('show_match', { match: 1 })).toEqual({ match: 1, page: 3 })
  })
})
