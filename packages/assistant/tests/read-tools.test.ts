import { describe, expect, it } from 'vitest'
import { createDocumentTools } from '../src/index'
import type { DocumentToolsLimits } from '../src/types'
import { fakeViewer } from './fake'

function tools(viewer: ReturnType<typeof fakeViewer>, limits?: Partial<DocumentToolsLimits>) {
  return createDocumentTools(viewer.asRef(), { limits })
}

describe('get_outline', () => {
  it('makes slide titles 1-based and names the result in snake_case', async () => {
    const v = fakeViewer({
      outline: async () => ({
        kind: 'slides',
        count: 3,
        titles: [
          { slide: 0, text: 'Intro' },
          { slide: 2, text: 'End' },
        ],
        copyAllowed: true,
      }),
    })
    expect(await tools(v).run('get_outline', {})).toEqual({
      kind: 'slides',
      count: 3,
      copy_allowed: true,
      titles: [
        { slide: 1, text: 'Intro' },
        { slide: 3, text: 'End' },
      ],
      truncated: false,
    })
  })

  it('passes sheet names through and leaves out members the document lacks', async () => {
    const v = fakeViewer({ outline: async () => ({ kind: 'sheets', count: 2, sheets: ['Data', 'Notes'], copyAllowed: true }) })
    const result = (await tools(v).run('get_outline', {})) as Record<string, unknown>
    expect(result).toEqual({ kind: 'sheets', count: 2, copy_allowed: true, sheets: ['Data', 'Notes'], truncated: false })
    expect(Object.keys(result)).not.toContain('titles')
    expect(Object.keys(result)).not.toContain('headings')
  })

  it('cuts 250 headings to 200 and says so', async () => {
    const headings = Array.from({ length: 250 }, (_, i) => ({ level: 1, text: `H${i}` }))
    const v = fakeViewer({ outline: async () => ({ kind: 'document', count: 9, headings, copyAllowed: true }) })
    const result = (await tools(v).run('get_outline', {})) as { headings: unknown[]; truncated: boolean }
    expect(result.headings).toHaveLength(200)
    expect(result.headings[199]).toEqual({ level: 1, text: 'H199' })
    expect(result.truncated).toBe(true)
  })

  it('caps titles, headings and sheets each', async () => {
    const titles = Array.from({ length: 205 }, (_, i) => ({ slide: i, text: `T${i}` }))
    const sheets = Array.from({ length: 300 }, (_, i) => `S${i}`)
    const v = fakeViewer({ outline: async () => ({ kind: 'slides', count: 205, titles, sheets, copyAllowed: true }) })
    const result = (await tools(v).run('get_outline', {})) as { titles: unknown[]; sheets: string[]; truncated: boolean }
    expect(result.titles).toHaveLength(200)
    expect(result.sheets).toHaveLength(200)
    expect(result.sheets[199]).toBe('S199')
    expect(result.truncated).toBe(true)
  })

  it('cuts only the sheets list and says so', async () => {
    const sheets = Array.from({ length: 5 }, (_, i) => `S${i}`)
    const v = fakeViewer({ outline: async () => ({ kind: 'sheets', count: 5, sheets, copyAllowed: true }) })
    expect(await tools(v, { outlineItems: 3 }).run('get_outline', {})).toEqual({ kind: 'sheets', count: 5, copy_allowed: true, sheets: ['S0', 'S1', 'S2'], truncated: true })
  })

  it('cuts each heading and title text to snippetChars with an ellipsis', async () => {
    const long = 'h'.repeat(300)
    const v = fakeViewer({
      outline: async () => ({ kind: 'slides', count: 1, titles: [{ slide: 0, text: long }, { slide: 1, text: 'short' }], headings: [{ level: 1, text: long }], copyAllowed: true }),
    })
    const result = (await tools(v).run('get_outline', {})) as { titles: Array<{ text: string }>; headings: Array<{ text: string }> }
    expect(result.titles[0].text).toBe(`${'h'.repeat(159)}…`)
    expect(result.titles[1].text).toBe('short')
    expect(result.headings[0].text).toBe(`${'h'.repeat(159)}…`)
    const small = (await tools(v, { snippetChars: 10 }).run('get_outline', {})) as { titles: Array<{ text: string }> }
    expect(small.titles[0].text).toBe(`${'h'.repeat(9)}…`)
  })

  it('never splits a surrogate pair when cutting an outline text', async () => {
    const text = `${'a'.repeat(158)}😀${'b'.repeat(10)}`
    const v = fakeViewer({ outline: async () => ({ kind: 'document', count: 1, headings: [{ level: 1, text }], copyAllowed: true }) })
    const result = (await tools(v).run('get_outline', {})) as { headings: Array<{ text: string }> }
    expect(result.headings[0].text).toBe(`${'a'.repeat(158)}…`)
  })

  it('honours limits.outlineItems', async () => {
    const headings = Array.from({ length: 10 }, (_, i) => ({ level: 2, text: `H${i}` }))
    const v = fakeViewer({ outline: async () => ({ kind: 'document', count: 1, headings, copyAllowed: true }) })
    const result = (await tools(v, { outlineItems: 4 }).run('get_outline', {})) as { headings: unknown[]; truncated: boolean }
    expect(result.headings).toHaveLength(4)
    expect(result.truncated).toBe(true)
  })

  it('adds no titles or headings for a copy-protected document', async () => {
    const v = fakeViewer({ outline: async () => ({ kind: 'slides', count: 4, copyAllowed: false }) })
    expect(await tools(v).run('get_outline', {})).toEqual({ kind: 'slides', count: 4, copy_allowed: false, truncated: false })
  })

  it('is JSON-clean', async () => {
    const v = fakeViewer({ outline: async () => ({ kind: 'document', count: 1, headings: [{ level: 1, text: 'A' }], copyAllowed: true }) })
    const result = await tools(v).run('get_outline', {})
    expect(JSON.parse(JSON.stringify(result))).toEqual(result)
  })
})

describe('get_text', () => {
  it('maps page 2 to page index 1 without revealing', async () => {
    const v = fakeViewer({ text: async () => ({ text: 'hello' }) })
    expect(await tools(v).run('get_text', { page: 2 })).toEqual({ page: 2, text: 'hello', truncated: false })
    expect(v.calls.text).toEqual([[{ page: 1 }, { reveal: false }]])
  })

  it('maps slide 3 to slide index 2 and passes reveal', async () => {
    const v = fakeViewer({ text: async () => ({ text: 'S' }) })
    expect(await tools(v).run('get_text', { slide: 3, reveal: true })).toEqual({ slide: 3, text: 'S', truncated: false })
    expect(v.calls.text).toEqual([[{ slide: 2 }, { reveal: true }]])
  })

  describe('long text', () => {
    const long = Array.from({ length: 20000 }, (_, i) => String.fromCharCode(97 + (i % 26))).join('')
    const viewer = () => fakeViewer({ text: async () => ({ text: long }) })

    it('returns the first 8000 characters and where to continue', async () => {
      const v = viewer()
      expect(await tools(v).run('get_text', { page: 1 })).toEqual({
        page: 1,
        text: long.slice(0, 8000),
        truncated: true,
        next_offset: 8000,
        total_chars: 20000,
      })
    })

    it('returns the tail with truncated false and no next_offset', async () => {
      const v = viewer()
      const result = (await tools(v).run('get_text', { page: 1, offset: 16000 })) as Record<string, unknown>
      expect(result).toEqual({ page: 1, text: long.slice(16000), truncated: false })
      expect(Object.keys(result)).not.toContain('next_offset')
      expect(Object.keys(result)).not.toContain('total_chars')
    })

    it('reaches the end exactly, losing and doubling nothing', async () => {
      const v = viewer()
      const t = tools(v)
      let offset = 0
      let joined = ''
      for (let i = 0; i < 10; i++) {
        const r = (await t.run('get_text', { page: 1, offset })) as { text: string; truncated: boolean; next_offset?: number }
        joined += r.text
        if (!r.truncated) break
        offset = r.next_offset as number
      }
      expect(joined).toBe(long)
    })

    it('reads the page once per call, continuations included', async () => {
      const v = viewer()
      const t = tools(v)
      await t.run('get_text', { page: 1 })
      await t.run('get_text', { page: 1, offset: 8000 })
      await t.run('get_text', { page: 1, offset: 16000 })
      expect(v.calls.text).toHaveLength(3)
    })

    it('answers bad-input for an offset past the end, naming the length', async () => {
      const v = viewer()
      const result = (await tools(v).run('get_text', { page: 1, offset: 20001 })) as { error: string; message: string }
      expect(result.error).toBe('bad-input')
      expect(result.message).toContain('20000')
    })

    it('accepts an offset at the end as an empty, finished read', async () => {
      const v = viewer()
      expect(await tools(v).run('get_text', { page: 1, offset: 20000 })).toEqual({ page: 1, text: '', truncated: false })
    })

    it('honours limits.textChars', async () => {
      const v = viewer()
      const result = (await tools(v, { textChars: 100 }).run('get_text', { page: 1 })) as { text: string; next_offset: number }
      expect(result.text).toHaveLength(100)
      expect(result.next_offset).toBe(100)
    })
  })

  describe('surrogate pairs', () => {
    const pair = '\u{1F600}'
    const text = `${'a'.repeat(99)}${pair}${'b'.repeat(50)}`

    it('does not split a pair at the cut', async () => {
      const v = fakeViewer({ text: async () => ({ text }) })
      const result = (await tools(v, { textChars: 100 }).run('get_text', { page: 1 })) as { text: string; next_offset: number }
      expect(result.text).toBe('a'.repeat(99))
      expect(result.next_offset).toBe(99)
    })

    it('rejoins losslessly through the continuations', async () => {
      const v = fakeViewer({ text: async () => ({ text }) })
      const t = tools(v, { textChars: 100 })
      let offset = 0
      let joined = ''
      for (let i = 0; i < 10; i++) {
        const r = (await t.run('get_text', { page: 1, offset })) as { text: string; truncated: boolean; next_offset?: number }
        expect(r.text).not.toMatch(/[\uD800-\uDBFF]$/)
        expect(r.text).not.toMatch(/^[\uDC00-\uDFFF]/)
        joined += r.text
        if (!r.truncated) break
        offset = r.next_offset as number
      }
      expect(joined).toBe(text)
    })

    it('starts an offset that lands inside a pair at the pair\'s first unit', async () => {
      const v = fakeViewer({ text: async () => ({ text }) })
      const result = (await tools(v, { textChars: 100 }).run('get_text', { page: 1, offset: 100 })) as { text: string }
      expect(result.text.startsWith(pair)).toBe(true)
    })

    it('still advances when the limit is smaller than a pair', async () => {
      const v = fakeViewer({ text: async () => ({ text: pair + pair }) })
      const result = (await tools(v, { textChars: 1 }).run('get_text', { page: 1 })) as { text: string; next_offset: number }
      expect(result.text).toBe(pair)
      expect(result.next_offset).toBe(2)
    })
  })

  it('answers text-unavailable for a protected document', async () => {
    const v = fakeViewer({ text: async () => ({ error: 'text-unavailable', message: 'protected' }) })
    expect(await tools(v).run('get_text', { page: 1 })).toEqual({ error: 'text-unavailable', message: 'protected' })
  })

  it('returns bad-input for neither or both of page and slide without reading', async () => {
    const v = fakeViewer()
    const t = tools(v)
    expect(((await t.run('get_text', {})) as { error: string }).error).toBe('bad-input')
    expect(((await t.run('get_text', { page: 1, slide: 1 })) as { error: string }).error).toBe('bad-input')
    expect(v.calls.text).toHaveLength(0)
  })
})

describe('get_cells', () => {
  it('maps sheet_number 2 to index 1 without revealing', async () => {
    const v = fakeViewer({
      cells: async () => ({ sheet: 'Notes', range: 'A1:B2', cells: [{ ref: 'A1', text: 'x' }], truncated: false }),
    })
    expect(await tools(v).run('get_cells', { sheet_number: 2, range: 'A1:B2' })).toEqual({
      sheet: 'Notes',
      range: 'A1:B2',
      cells: [{ ref: 'A1', text: 'x' }],
      truncated: false,
    })
    expect(v.calls.cells).toEqual([[1, 'A1:B2', { reveal: false }]])
  })

  it('passes a sheet name and reveal', async () => {
    const v = fakeViewer()
    await tools(v).run('get_cells', { sheet: 'Data', range: 'B2', reveal: true })
    expect(v.calls.cells).toEqual([['Data', 'B2', { reveal: true }]])
  })

  it('answers bad-input for both or neither of sheet and sheet_number', async () => {
    const v = fakeViewer()
    const t = tools(v)
    expect(((await t.run('get_cells', { sheet: 'A', sheet_number: 1, range: 'A1' })) as { error: string }).error).toBe('bad-input')
    expect(((await t.run('get_cells', { range: 'A1' })) as { error: string }).error).toBe('bad-input')
    expect(v.calls.cells).toHaveLength(0)
  })

  it('cuts 800 cells to 500 and says so', async () => {
    const cells = Array.from({ length: 800 }, (_, i) => ({ ref: `A${i + 1}`, text: String(i) }))
    const v = fakeViewer({ cells: async () => ({ sheet: 'S', range: 'A1:A800', cells, truncated: false }) })
    const result = (await tools(v).run('get_cells', { sheet: 'S', range: 'A1:A800' })) as { cells: unknown[]; truncated: boolean }
    expect(result.cells).toHaveLength(500)
    expect(result.truncated).toBe(true)
  })

  it('honours limits.cells', async () => {
    const cells = Array.from({ length: 10 }, (_, i) => ({ ref: `A${i + 1}`, text: 'x' }))
    const v = fakeViewer({ cells: async () => ({ sheet: 'S', range: 'A1:A10', cells, truncated: false }) })
    const result = (await tools(v, { cells: 3 }).run('get_cells', { sheet: 'S', range: 'A1:A10' })) as { cells: unknown[] }
    expect(result.cells).toHaveLength(3)
  })

  it('keeps the controller\'s own truncated flag', async () => {
    const v = fakeViewer({ cells: async () => ({ sheet: 'S', range: 'A1:A9', cells: [{ ref: 'A1', text: 'x' }], truncated: true }) })
    const result = (await tools(v).run('get_cells', { sheet: 'S', range: 'A1:A9' })) as { truncated: boolean }
    expect(result.truncated).toBe(true)
  })

  it('passes unavailable through and omits it otherwise', async () => {
    const withIt = fakeViewer({ cells: async () => ({ sheet: 'S', range: 'A1', cells: [], unavailable: ['B2'], truncated: false }) })
    expect(await tools(withIt).run('get_cells', { sheet: 'S', range: 'A1' })).toEqual({
      sheet: 'S',
      range: 'A1',
      cells: [],
      unavailable: ['B2'],
      truncated: false,
    })
    const without = fakeViewer()
    const result = (await tools(without).run('get_cells', { sheet: 'S', range: 'A1' })) as Record<string, unknown>
    expect(Object.keys(result)).not.toContain('unavailable')
  })

  it('answers text-unavailable for a protected document', async () => {
    const v = fakeViewer({ cells: async () => ({ error: 'text-unavailable', message: 'protected' }) })
    expect(await tools(v).run('get_cells', { sheet: 'S', range: 'A1' })).toEqual({ error: 'text-unavailable', message: 'protected' })
  })
})

describe('get_cells unavailable', () => {
  const column = (n: number) => Array.from({ length: n }, (_, i) => ({ ref: `A${i + 1}`, text: `v${i + 1}` }))

  it('keeps only the unavailable refs before the cut, in row-major order, and says truncated', async () => {
    const v = fakeViewer({
      cells: async () => ({ sheet: 'S', range: 'A1:C800', cells: column(600), unavailable: ['B10', 'C500', 'B501', 'B600', 'C700'], truncated: false }),
    })
    const result = (await tools(v).run('get_cells', { sheet: 'S', range: 'A1:C800' })) as { cells: unknown[]; unavailable: string[]; truncated: boolean }
    expect(result.cells).toHaveLength(500)
    expect(result.unavailable).toEqual(['B10', 'C500'])
    expect(result.truncated).toBe(true)
  })

  it('caps the unavailable list at limits.cells and says truncated even when no cell was cut', async () => {
    const unavailable = Array.from({ length: 30 }, (_, i) => `B${i + 1}`)
    const v = fakeViewer({ cells: async () => ({ sheet: 'S', range: 'A1:B30', cells: column(2), unavailable, truncated: false }) })
    const result = (await tools(v, { cells: 10 }).run('get_cells', { sheet: 'S', range: 'A1:B30' })) as { cells: unknown[]; unavailable: string[]; truncated: boolean }
    expect(result.cells).toHaveLength(2)
    expect(result.unavailable).toEqual(unavailable.slice(0, 10))
    expect(result.truncated).toBe(true)
  })

  it('leaves a short unavailable list and truncated alone when nothing was cut', async () => {
    const v = fakeViewer({ cells: async () => ({ sheet: 'S', range: 'A1:B3', cells: column(3), unavailable: ['B2'], truncated: false }) })
    expect(await tools(v).run('get_cells', { sheet: 'S', range: 'A1:B3' })).toMatchObject({ unavailable: ['B2'], truncated: false })
  })

  it('drops an empty unavailable list after the cut', async () => {
    const v = fakeViewer({ cells: async () => ({ sheet: 'S', range: 'A1:B900', cells: column(600), unavailable: ['B700'], truncated: false }) })
    const result = (await tools(v).run('get_cells', { sheet: 'S', range: 'A1:B900' })) as Record<string, unknown>
    expect(Object.keys(result)).not.toContain('unavailable')
    expect(result.truncated).toBe(true)
  })
})

describe('messages are capped', () => {
  it('cuts a bad-input message that names a very long unknown field to 400 characters', async () => {
    const result = (await tools(fakeViewer()).run('get_outline', { ['x'.repeat(2000)]: 1 })) as { error: string; message: string }
    expect(result.error).toBe('bad-input')
    expect(result.message.length).toBeLessThanOrEqual(400)
  })

  it('cuts an unknown-tool message for a very long name to 400 characters', async () => {
    const result = (await tools(fakeViewer()).run('y'.repeat(2000), {})) as { error: string; message: string }
    expect(result.error).toBe('unknown-tool')
    expect(result.message.length).toBeLessThanOrEqual(400)
  })
})

describe('get_outline hidden slides', () => {
  it('returns the hidden slides 1-based, and an empty list when the deck hides none', async () => {
    const v = fakeViewer({ outline: async () => ({ kind: 'slides', count: 4, hidden: [1, 3], copyAllowed: false }) })
    expect(await tools(v).run('get_outline', {})).toEqual({ kind: 'slides', count: 4, copy_allowed: false, hidden: [2, 4], truncated: false })
    const none = fakeViewer({ outline: async () => ({ kind: 'slides', count: 2, hidden: [], copyAllowed: true }) })
    expect(await tools(none).run('get_outline', {})).toMatchObject({ hidden: [] })
  })

  it('caps the hidden list at outlineItems and says so', async () => {
    const v = fakeViewer({ outline: async () => ({ kind: 'slides', count: 9, hidden: [0, 1, 2, 3, 4], copyAllowed: true }) })
    expect(await tools(v, { outlineItems: 3 }).run('get_outline', {})).toMatchObject({ hidden: [1, 2, 3], truncated: true })
  })

  it('leaves hidden out when the controller gives none', async () => {
    const v = fakeViewer({ outline: async () => ({ kind: 'document', count: 1, copyAllowed: true }) })
    expect(Object.keys((await tools(v).run('get_outline', {})) as object)).not.toContain('hidden')
  })
})
