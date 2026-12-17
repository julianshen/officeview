import { describe, expect, it } from 'vitest'
import { describeStep, type AssistantStep } from '../../src/ui/index'

const step = (tool: string, input: unknown, result?: unknown): AssistantStep => ({ tool, input, result })
const running = (tool: string, input: unknown) => describeStep(step(tool, input), 'running')
const done = (tool: string, input: unknown, result: unknown) => describeStep(step(tool, input, result), 'done')
const failed = (tool: string, input: unknown, error: string) => done(tool, input, { error, message: 'MARKER in a message' })

describe('describeStep templates', () => {
  it('get_outline', () => {
    expect(running('get_outline', {})).toBe("Looking at the document's outline")
    expect(done('get_outline', {}, { kind: 'slides', count: 12, copy_allowed: true, truncated: false })).toBe('Read the outline: 12 slides')
    expect(done('get_outline', {}, { kind: 'document', count: 1, copy_allowed: true, truncated: false })).toBe('Read the outline: 1 page')
    expect(done('get_outline', {}, { kind: 'sheets', count: 3, copy_allowed: true, truncated: false })).toBe('Read the outline: 3 sheets')
    expect(failed('get_outline', {}, 'no-viewer')).toBe("Couldn't read the outline: no document is open")
  })

  it('get_text', () => {
    expect(running('get_text', { page: 2 })).toBe('Reading page 2')
    expect(running('get_text', { slide: 4 })).toBe('Reading slide 4')
    expect(running('get_text', { page: 2, offset: 8000 })).toBe('Reading more of page 2')
    expect(done('get_text', { page: 2 }, { page: 2, text: 'x', truncated: false })).toBe('Read page 2')
    expect(done('get_text', { page: 2 }, { page: 2, text: 'x', truncated: true, next_offset: 1 })).toBe('Read part of page 2')
    expect(failed('get_text', { page: 2 }, 'text-unavailable')).toBe("Couldn't read page 2: copying isn't allowed for this document")
    expect(failed('get_text', { slide: 9 }, 'no-such-page')).toBe("Couldn't read slide 9: it isn't in this document")
  })

  it('get_cells', () => {
    expect(running('get_cells', { sheet_number: 2, range: 'A1:D20' })).toBe('Reading cells A1:D20 on sheet 2')
    expect(running('get_cells', { sheet: 'Budget', range: 'B2' })).toBe("Reading cells B2 on sheet 'Budget'")
    expect(done('get_cells', { sheet_number: 1, range: 'A1:B2' }, { sheet: 'S', range: 'A1:B2', cells: [{ ref: 'A1', text: 'x' }, { ref: 'B1', text: 'y' }], truncated: false })).toBe(
      'Read 2 cells from A1:B2 on sheet 1',
    )
    expect(done('get_cells', { sheet_number: 1, range: 'A1' }, { sheet: 'S', range: 'A1', cells: [{ ref: 'A1', text: 'x' }], truncated: false })).toBe('Read 1 cell from A1 on sheet 1')
    expect(failed('get_cells', { sheet_number: 1, range: 'ZZ' }, 'bad-range')).toBe("Couldn't read cells on sheet 1: that range isn't valid")
    expect(running('get_cells', { sheet_number: 1, range: 'b2:$c$9' })).toBe('Reading cells B2:$C$9 on sheet 1')
    expect(running('get_cells', { sheet_number: 1, range: 'A:C' })).toBe('Reading cells A:C on sheet 1')
    expect(running('get_cells', { sheet_number: 1, range: 'Q3 revenue was 12m' })).toBe('Reading cells on sheet 1')
    expect(done('get_cells', { sheet_number: 1, range: 'not a range' }, { sheet: 'S', range: 'x', cells: [], truncated: false })).toBe('Read 0 cells on sheet 1')
  })

  it('search', () => {
    expect(running('search', { query: 'Q3 revenue' })).toBe("Searching for 'Q3 revenue'…")
    expect(done('search', { query: 'Q3 revenue' }, { query: 'Q3 revenue', total: 3, truncated: false, matches: [] })).toBe("3 matches for 'Q3 revenue'")
    expect(done('search', { query: 'Q3' }, { query: 'Q3', total: 1, truncated: false, matches: [] })).toBe("1 match for 'Q3'")
    expect(done('search', { query: 'Q3' }, { query: 'Q3', total: 0, truncated: false, matches: [] })).toBe("No matches for 'Q3'")
    expect(failed('search', { query: 'Q3' }, 'text-unavailable')).toBe("Couldn't search for 'Q3': searching isn't allowed for this document")
  })

  it('show_match', () => {
    expect(running('show_match', { match: 3 })).toBe('Showing match 3')
    expect(done('show_match', { match: 3 }, { match: 3, page: 5 })).toBe('Showed match 3, on page 5')
    expect(done('show_match', { match: 3 }, { match: 3, slide: 2 })).toBe('Showed match 3, on slide 2')
    expect(done('show_match', { match: 3 }, { match: 3, sheet: 'Secret', sheet_number: 2 })).toBe('Showed match 3, on sheet 2')
    expect(failed('show_match', { match: 30 }, 'no-such-match')).toBe("Couldn't show match 30: there's no such match")
  })

  it('go_to', () => {
    expect(running('go_to', { slide: 4 })).toBe('Going to slide 4')
    expect(running('go_to', { page: 1 })).toBe('Going to page 1')
    expect(running('go_to', { sheet: 'Budget' })).toBe("Going to sheet 'Budget'")
    expect(running('go_to', { sheet_number: 2 })).toBe('Going to sheet 2')
    expect(done('go_to', { slide: 4 }, { kind: 'slides', slide: 4, count: 9, presenting: false })).toBe('Went to slide 4')
    expect(failed('go_to', { sheet: 'Nope' }, 'no-such-sheet')).toBe("Couldn't go to sheet 'Nope': there's no such sheet")
  })

  it('slideshow', () => {
    expect(running('slideshow', { action: 'start' })).toBe('Asking you to start the slideshow')
    expect(running('slideshow', { action: 'start', slide: 3 })).toBe('Asking you to start the slideshow at slide 3')
    expect(done('slideshow', { action: 'start' }, { slide: 1, presenting: true })).toBe('Started the slideshow at slide 1')
    expect(done('slideshow', { action: 'start' }, { slide: 5, presenting: true, already: true })).toBe('The slideshow is already running, on slide 5')
    expect(failed('slideshow', { action: 'start' }, 'needs-user')).toBe("Couldn't start the slideshow: it needs you to start it")
    expect(running('slideshow', { action: 'next' })).toBe('Next slide')
    expect(running('slideshow', { action: 'previous' })).toBe('Previous slide')
    expect(running('slideshow', { action: 'go_to', slide: 7 })).toBe('Going to slide 7 in the slideshow')
    expect(done('slideshow', { action: 'next' }, { slide: 2, presenting: true })).toBe('Slideshow on slide 2')
    expect(done('slideshow', { action: 'next' }, { presenting: false })).toBe('The slideshow ended')
    expect(failed('slideshow', { action: 'previous' }, 'not-presenting')).toBe("Couldn't move the slideshow: no slideshow is running")
    expect(running('slideshow', { action: 'exit' })).toBe('Ending the slideshow')
    expect(done('slideshow', { action: 'exit' }, { presenting: false })).toBe('The slideshow ended')
    expect(failed('slideshow', { action: 'exit' }, 'not-ready')).toBe("Couldn't end the slideshow: the document isn't ready yet")
  })

  it('an unknown tool or odd input never echoes the name or the input', () => {
    expect(running('MARKER_tool', { MARKER: 1 })).toBe('Using a tool')
    expect(done('MARKER_tool', {}, { ok: 'MARKER' })).toBe('Used a tool')
    expect(failed('MARKER_tool', {}, 'unknown-tool')).toBe("Couldn't use a tool: the request wasn't valid")
    expect(running('get_text', { page: 'MARKER' })).toBe('Reading a page')
    expect(running('go_to', null)).toBe('Going to a place in the document')
    expect(running('search', { query: 42 })).toBe('Searching…')
  })

  it('maps every error code to a fixed reason, and unknown codes to a generic one', () => {
    expect(failed('go_to', { page: 2 }, 'document-changed')).toBe("Couldn't go to page 2: a different document is open now")
    expect(failed('go_to', { page: 2 }, 'stopped')).toBe("Couldn't go to page 2: it was stopped")
    expect(failed('go_to', { page: 2 }, 'disposed')).toBe("Couldn't go to page 2: it was stopped")
    expect(failed('go_to', { page: 2 }, 'MARKER-code')).toBe("Couldn't go to page 2: something went wrong")
  })
})

describe('describeStep never shows document text', () => {
  const MARKER = 'MARKER'
  const results: Array<[string, unknown, unknown]> = [
    ['get_outline', {}, { kind: 'slides', count: 2, copy_allowed: true, titles: [{ slide: 1, text: MARKER }], headings: [{ level: 1, text: MARKER }], sheets: [MARKER], truncated: false }],
    ['get_text', { page: 1 }, { page: 1, text: MARKER, truncated: false }],
    ['get_cells', { sheet_number: 1, range: 'A1' }, { sheet: MARKER, range: 'A1', cells: [{ ref: 'A1', text: MARKER }], unavailable: [MARKER], truncated: false }],
    ['search', { query: 'q' }, { query: 'q', total: 1, truncated: false, matches: [{ match: 1, page: 1, sheet: MARKER, snippet: MARKER }] }],
    ['show_match', { match: 1 }, { match: 1, sheet: MARKER, sheet_number: 1 }],
    ['go_to', { sheet_number: 1 }, { kind: 'sheets', sheet: MARKER, sheet_number: 1, cell: MARKER, count: 1, presenting: false }],
    ['slideshow', { action: 'start' }, { slide: 1, presenting: true }],
  ]

  it.each(results)('%s results', (tool, input, result) => {
    expect(describeStep(step(tool, input, result), 'done')).not.toContain(MARKER)
    expect(describeStep(step(tool, input, { error: 'text-unavailable', message: MARKER }), 'done')).not.toContain(MARKER)
    expect(describeStep(step(tool, input, { error: 'no-such-sheet', message: `The sheets are ${MARKER}` }), 'done')).not.toContain(MARKER)
  })

  it('caps a quoted query at 60 characters and flattens line breaks', () => {
    const long = 'a'.repeat(100)
    const line = running('search', { query: long })
    const quoted = /'(.*)'/.exec(line)?.[1] ?? ''
    expect(quoted.length).toBe(60)
    expect(quoted.endsWith('…')).toBe(true)
    expect(running('search', { query: 'two\nlines' })).toBe("Searching for 'two lines'…")
  })
})

describe('slideshow start failures from present()', () => {
  it('names presenting turned off and a show that failed to load', () => {
    const start = { tool: 'slideshow', input: { action: 'start' } }
    expect(describeStep({ ...start, result: { error: 'not-presentable', message: 'x' } }, 'done')).toBe("Couldn't start the slideshow: presenting is turned off for this document")
    expect(describeStep({ ...start, result: { error: 'load-failed', message: 'x' } }, 'done')).toBe("Couldn't start the slideshow: the slideshow didn't load")
  })
})
