import { describe, expect, it } from 'vitest'
import type { ViewerError, ViewerKind, ViewerPosition } from 'officeview'
import { createDocumentTools } from '../src/index'
import { fakeViewer } from './fake'

const err = (error: ViewerError['error'], message: string): ViewerError => ({ error, message })

const position = (kind: ViewerKind, count: number): ViewerPosition => ({ kind, page: 0, count, presenting: false })

async function messageOf(result: unknown): Promise<string> {
  const answer = result as { error: string; message: string }
  return answer.message
}

describe('no-such-page names the number the model sent', () => {
  const legacy = err('no-such-page', 'page 98 does not exist; pages are 0 to 1')

  it('get_text page', async () => {
    const v = fakeViewer({ text: async () => legacy, where: () => position('document', 2) })
    const result = await createDocumentTools(v.asRef()).run('get_text', { page: 99 })
    expect(result).toMatchObject({ error: 'no-such-page' })
    const message = await messageOf(result)
    expect(message).toContain('page 99')
    expect(message).toContain('2 pages')
    expect(message).not.toContain('98')
    expect(message).not.toMatch(/0 to/)
  })

  it('get_text slide, from the deck wording of the same controller message', async () => {
    const v = fakeViewer({ text: async () => err('no-such-page', 'page 98 does not exist; pages are 0 to 2'), where: () => position('slides', 3) })
    const message = await messageOf(await createDocumentTools(v.asRef()).run('get_text', { slide: 99 }))
    expect(message).toContain('slide 99')
    expect(message).toContain('3 slides')
    expect(message).not.toContain('98')
  })

  it('go_to page and slide', async () => {
    const v = fakeViewer({ goTo: async () => legacy, where: () => position('document', 2) })
    const tools = createDocumentTools(v.asRef())
    const page = await messageOf(await tools.run('go_to', { page: 99 }))
    expect(page).toContain('page 99')
    expect(page).not.toContain('98')
    const slide = await messageOf(await tools.run('go_to', { slide: 99 }))
    expect(slide).toContain('slide 99')
    expect(slide).not.toContain('98')
  })

  it('still answers when the position cannot be read', async () => {
    const v = fakeViewer({
      goTo: async () => legacy,
      where: () => {
        throw new Error('no position')
      },
    })
    const message = await messageOf(await createDocumentTools(v.asRef()).run('go_to', { page: 99 }))
    expect(message).toContain('page 99')
    expect(message).not.toContain('98')
  })

  it('passes a message without a number unchanged', async () => {
    const v = fakeViewer({ goTo: async () => err('no-such-page', 'that page is gone') })
    expect(await createDocumentTools(v.asRef()).run('go_to', { page: 3 })).toEqual({ error: 'no-such-page', message: 'that page is gone' })
  })
})

describe('no-such-sheet names the sheet the model sent', () => {
  const byNumber = err('no-such-sheet', 'sheet 5 does not exist; sheets are "Data", "Notes" (0 to 1)')
  const byName = err('no-such-sheet', 'sheet "Q9" does not exist; sheets are "Data", "Notes" (0 to 1)')

  it('get_cells with sheet_number keeps the sheet names and drops the 0-based range', async () => {
    const v = fakeViewer({ cells: async () => byNumber })
    const message = await messageOf(await createDocumentTools(v.asRef()).run('get_cells', { sheet_number: 6, range: 'A1' }))
    expect(message).toContain('sheet_number 6')
    expect(message).toContain('"Data", "Notes"')
    expect(message).toContain('1 to 2')
    expect(message).not.toContain('5')
    expect(message).not.toMatch(/0 to/)
  })

  it('go_to with sheet_number', async () => {
    const v = fakeViewer({ goTo: async () => byNumber })
    const message = await messageOf(await createDocumentTools(v.asRef()).run('go_to', { sheet_number: 6 }))
    expect(message).toContain('sheet_number 6')
    expect(message).not.toContain('5')
    expect(message).not.toMatch(/0 to/)
  })

  it('get_cells and go_to by name', async () => {
    const v = fakeViewer({ cells: async () => byName, goTo: async () => byName })
    const tools = createDocumentTools(v.asRef())
    for (const message of [
      await messageOf(await tools.run('get_cells', { sheet: 'Q9', range: 'A1' })),
      await messageOf(await tools.run('go_to', { sheet: 'Q9' })),
    ]) {
      expect(message).toContain('"Q9"')
      expect(message).toContain('"Data", "Notes"')
      expect(message).not.toMatch(/0 to/)
    }
  })

  it('answers without the sheet list when the controller wording is not recognised', async () => {
    const v = fakeViewer({ cells: async () => err('no-such-sheet', 'sheet 5 is not here') })
    const message = await messageOf(await createDocumentTools(v.asRef()).run('get_cells', { sheet_number: 6, range: 'A1' }))
    expect(message).toContain('sheet_number 6')
    expect(message).not.toContain('5')
  })
})

describe('no-such-match names the match the model sent', () => {
  it('after a search with matches (legacy and units wording)', async () => {
    const v = fakeViewer({ showMatch: async () => err('no-such-match', 'match 6 does not exist; matches are 0 to 1') })
    const message = await messageOf(await createDocumentTools(v.asRef()).run('show_match', { match: 7 }))
    expect(message).toContain('match 7')
    expect(message).toContain('matches 1 to 2')
    expect(message).not.toContain('6')
    expect(message).not.toMatch(/0 to/)
  })

  it('on a sheet, where only the loaded matches can be shown', async () => {
    const v = fakeViewer({ showMatch: async () => err('no-such-match', 'match 8 is not loaded; 3 matches are loaded (0 to 2)') })
    const message = await messageOf(await createDocumentTools(v.asRef()).run('show_match', { match: 9 }))
    expect(message).toContain('match 9')
    expect(message).toContain('matches 1 to 3')
    expect(message).not.toContain('8')
    expect(message).not.toMatch(/0 to/)
  })

  it('after a search that found nothing', async () => {
    const v = fakeViewer({ showMatch: async () => err('no-such-match', 'match 0 does not exist; matches are 0 to -1') })
    const message = await messageOf(await createDocumentTools(v.asRef()).run('show_match', { match: 1 }))
    expect(message).toContain('match 1')
    expect(message).toMatch(/no matches/)
    expect(message).not.toContain('-1')
  })

  it('passes the messages that carry no number unchanged', async () => {
    for (const text of ['there is no search to show a match from; call search first', 'the search found no matches']) {
      const v = fakeViewer({ showMatch: async () => err('no-such-match', text) })
      expect(await createDocumentTools(v.asRef()).run('show_match', { match: 1 })).toEqual({ error: 'no-such-match', message: text })
    }
  })
})

describe('not-moved speaks 1-based numbers', () => {
  it('go_to: the page the view could not move to', async () => {
    const stuck = err('not-moved', 'the view could not move to page 4: the viewer has no room to scroll (a host may size it to its content)')
    const v = fakeViewer({ goTo: async () => stuck, where: () => position('document', 9) })
    const message = await messageOf(await createDocumentTools(v.asRef()).run('go_to', { page: 5 }))
    expect(message).toContain('page 5')
    expect(message).toContain('no room to scroll')
    expect(message).not.toContain('page 4')
  })

  it('go_to on a deck says slide', async () => {
    const stuck = err('not-moved', 'the view could not move to page 4: the viewer has no room to scroll (a host may size it to its content)')
    const v = fakeViewer({ goTo: async () => stuck, where: () => position('slides', 9) })
    const message = await messageOf(await createDocumentTools(v.asRef()).run('go_to', { slide: 5 }))
    expect(message).toContain('slide 5')
    expect(message).not.toMatch(/page 4|slide 4/)
  })

  it('show_match: the match and the page named by the remote wording', async () => {
    const noHeight = 'a viewer sized to its content does not scroll: the host must give the viewer a height'
    const v = fakeViewer({
      showMatch: async () => err('not-moved', `the view could not bring match 2 into sight; ${noHeight}`),
      where: () => position('document', 9),
    })
    const tools = createDocumentTools(v.asRef())
    const match = await messageOf(await tools.run('show_match', { match: 3 }))
    expect(match).toContain('match 3')
    expect(match).not.toContain('match 2')

    const away = fakeViewer({
      showMatch: async () => err('not-moved', 'the view moved away from page 6 during the call (a move the person made wins); call again to bring it back'),
      where: () => position('document', 9),
    })
    const moved = await messageOf(await createDocumentTools(away.asRef()).run('show_match', { match: 1 }))
    expect(moved).toContain('page 7')
    expect(moved).not.toContain('page 6')

    const atEnd = fakeViewer({
      showMatch: async () => err('not-moved', 'page 6 is in view, as close as the view can scroll; another page shows more of the view and stays the current one'),
      where: () => position('slides', 9),
    })
    expect(await messageOf(await createDocumentTools(atEnd.asRef()).run('show_match', { match: 1 }))).toContain('slide 7 is in view')
  })

  it('get_text with reveal', async () => {
    const v = fakeViewer({
      text: async () => err('not-moved', 'the view moved away from page 2 during the call (a move the person made wins); call again to bring it back'),
      where: () => position('document', 9),
    })
    const message = await messageOf(await createDocumentTools(v.asRef()).run('get_text', { page: 3, reveal: true }))
    expect(message).toContain('page 3')
    expect(message).not.toContain('page 2')
  })

  it('passes the messages that carry no index unchanged', async () => {
    const texts = [
      'another match was made active during the call',
      'the sheet could not be shown',
      'the view could not bring B2 into view (it may be hidden)',
    ]
    for (const text of texts) {
      const v = fakeViewer({ goTo: async () => err('not-moved', text) })
      expect(await createDocumentTools(v.asRef()).run('go_to', { page: 1 })).toEqual({ error: 'not-moved', message: text })
    }
  })
})

describe('codes whose messages carry counts but not indexes are untouched', () => {
  it('too-large, quota-exhausted, bad-range and bad-query', async () => {
    const cases: ViewerError[] = [
      err('too-large', "the text is over the server's copy limit (12000 paragraphs asked, at most 10000)"),
      err('quota-exhausted', "this session's copy quota is used up (at most 50)"),
      err('bad-range', '"ZZZ" is not an A1 cell or range such as B2 or A1:C10'),
      err('bad-query', 'the query is 5000 characters long; the server answers at most 2000'),
    ]
    for (const answer of cases) {
      const v = fakeViewer({ text: async () => answer, cells: async () => answer, search: async () => answer })
      const tools = createDocumentTools(v.asRef())
      expect(await tools.run('get_text', { page: 1 })).toEqual(answer)
      expect(await tools.run('get_cells', { sheet: 'S', range: 'A1' })).toEqual(answer)
      expect(await tools.run('search', { query: 'x' })).toEqual(answer)
    }
  })
})
