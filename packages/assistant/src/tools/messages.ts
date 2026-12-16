import type { ViewerController, ViewerError } from 'officeview'

export type Unit = 'page' | 'slide'

export interface Sent {
  page?: { unit: Unit; number: number }
  match?: number
  sheet?: { name?: string; number?: number }
  unit: Unit
}

const CARRIES_NUMBER = /\d/
const INDEXED = /\b(page|match) (\d+)\b/g
const MATCH_RANGE = /\b0 to (-?\d+)\)?\s*$/
const SHEET_LIST = /sheets are (.*) \(0 to (\d+)\)\s*$/s

export function countOf(controller: ViewerController): number | undefined {
  try {
    return controller.where().count
  } catch {
    return undefined
  }
}

export function unitOf(controller: ViewerController): Unit {
  try {
    return controller.where().kind === 'slides' ? 'slide' : 'page'
  } catch {
    return 'page'
  }
}

function plural(count: number, noun: string): string {
  return `${count} ${noun}${count === 1 ? '' : 's'}`
}

function noSuchPage(error: ViewerError, sent: NonNullable<Sent['page']>, count: number | undefined): ViewerError {
  const { unit, number } = sent
  const exists = count === undefined ? '' : `; there ${count === 1 ? 'is' : 'are'} ${plural(count, unit)}, numbered from 1`
  return { error: error.error, message: `${unit} ${number} does not exist${exists}.` }
}

function noSuchMatch(error: ViewerError, number: number): ViewerError {
  const end = MATCH_RANGE.exec(error.message)
  if (!end) return { error: error.error, message: `match ${number} is not available; use a number from the last search.` }
  const total = Number(end[1]) + 1
  const can = total <= 0 ? 'the last search has no matches to show' : `the last search can show ${total === 1 ? 'match 1' : `matches 1 to ${total}`}`
  return { error: error.error, message: `match ${number} is not available; ${can}.` }
}

function noSuchSheet(error: ViewerError, sent: NonNullable<Sent['sheet']>): ViewerError {
  const list = SHEET_LIST.exec(error.message)
  const names = list ? list[1] : undefined
  const count = list ? Number(list[2]) + 1 : undefined
  if (sent.name !== undefined) {
    return { error: error.error, message: `there is no sheet named ${JSON.stringify(sent.name)}${names ? `; the sheets are ${names}` : ''}.` }
  }
  const range = count === undefined ? '' : ` (sheet numbers 1 to ${count})`
  return { error: error.error, message: `sheet_number ${sent.number} does not exist${names ? `; the sheets are ${names}${range}` : ''}.` }
}

function notMoved(error: ViewerError, unit: Unit): ViewerError {
  const message = error.message.replace(INDEXED, (_all, word: string, index: string) => `${word === 'page' ? unit : word} ${Number(index) + 1}`)
  return { error: error.error, message }
}

/** The controller counts from 0 in the messages it writes; a tool's answer counts from 1, like its input. */
export function oneBased(error: ViewerError, sent: Sent, controller: ViewerController): ViewerError {
  if (!CARRIES_NUMBER.test(error.message)) return error
  switch (error.error) {
    case 'no-such-page':
      return sent.page ? noSuchPage(error, sent.page, countOf(controller)) : error
    case 'no-such-match':
      return sent.match !== undefined ? noSuchMatch(error, sent.match) : error
    case 'no-such-sheet':
      return sent.sheet ? noSuchSheet(error, sent.sheet) : error
    case 'not-moved':
      return notMoved(error, sent.unit)
    default:
      return error
  }
}

export function noSuchSlide(error: ViewerError, slide: number, count: number): ViewerError {
  if (!CARRIES_NUMBER.test(error.message)) return error
  return {
    error: error.error,
    message: `slide ${slide} is not in the slideshow: it is hidden, outside the show's range, or not a slide of this deck (the deck has ${plural(count, 'slide')}).`,
  }
}
