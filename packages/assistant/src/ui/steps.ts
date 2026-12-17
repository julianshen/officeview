import { readMember } from '../errors'
import { cutText } from '../tools/cut'
import type { AssistantStep } from './types'

/**
 * The one-line text shown for a tool step. Lines are built only from the tool's name, numbers and the model's own
 * query, range or sheet name (quoted, at most QUOTE_CHARS), never from a result's text or an error's message, which
 * can carry document text.
 */

export const QUOTE_CHARS = 60

const REASONS: Readonly<Record<string, string>> = {
  'text-unavailable': "copying isn't allowed for this document",
  'no-such-page': "it isn't in this document",
  'no-such-match': "there's no such match",
  'no-such-sheet': "there's no such sheet",
  'bad-range': "that range isn't valid",
  'too-large': "that's too much at once",
  'not-a-spreadsheet': "this isn't a spreadsheet",
  'not-a-presentation': "this isn't a presentation",
  'not-presenting': 'no slideshow is running',
  'already-presenting': 'a slideshow is already running',
  'needs-user': 'it needs you to start it',
  'document-changed': 'a different document is open now',
  disposed: 'it was stopped',
  stopped: 'it was stopped',
  'no-viewer': 'no document is open',
  busy: 'too many steps are waiting',
  'not-ready': "the document isn't ready yet",
  'rate-limited': 'the document server is busy',
  'quota-exhausted': "the document server's limit was reached",
  'search-changed': 'you changed the search',
  'empty-query': "the request wasn't valid",
  'bad-query': "the request wasn't valid",
  'bad-input': "the request wasn't valid",
  'unknown-tool': "the request wasn't valid",
  'not-supported': "this document doesn't support it",
  'sorted-view': 'the sheet is sorted',
  'not-moved': "the view didn't move",
  'not-presentable': 'presenting is turned off for this document',
  'load-failed': "the slideshow didn't load",
}
const UNKNOWN_REASON = 'something went wrong'
const SEARCH_NOT_ALLOWED = "searching isn't allowed for this document"

type Fields = Record<string, unknown>

function fields(value: unknown): Fields {
  return typeof value === 'object' && value !== null ? (value as Fields) : {}
}

function member(source: Fields, key: string): unknown {
  return readMember(source, key)
}

function whole(value: unknown): number | undefined {
  return typeof value === 'number' && Number.isInteger(value) ? value : undefined
}

function quote(value: unknown): string | undefined {
  if (typeof value !== 'string') return undefined
  const flat = value.replace(/[\u0000-\u001f\u007f\u2028\u2029]+/g, ' ').trim()
  return flat.length > 0 ? `'${cutText(flat, QUOTE_CHARS)}'` : undefined
}

function plural(count: number, noun: string): string {
  return `${count} ${noun}${count === 1 ? '' : noun.endsWith('ch') ? 'es' : 's'}`
}

const DECLINED_LINE = 'You chose not to start the slideshow'
const declinedResults = new WeakSet<object>()

/** Records that `result` is a `slideshow start` the person turned down with "Not now": a choice, not a failure. */
export function markDeclined(result: unknown): void {
  if (typeof result === 'object' && result !== null) declinedResults.add(result)
}

export function isDeclined(result: unknown): boolean {
  return typeof result === 'object' && result !== null && declinedResults.has(result)
}

/** The error code of a result that is an error, else undefined. */
export function errorCode(result: unknown): string | undefined {
  const code = member(fields(result), 'error')
  return typeof code === 'string' ? code : undefined
}

function reason(tool: string, code: string): string {
  if (tool === 'search' && code === 'text-unavailable') return SEARCH_NOT_ALLOWED
  return Object.prototype.hasOwnProperty.call(REASONS, code) ? REASONS[code] : UNKNOWN_REASON
}

/** "page 2", "slide 4", "sheet 'Budget'", "sheet 2", or undefined when the input names none of them. */
function place(input: Fields): string | undefined {
  const page = whole(member(input, 'page'))
  if (page !== undefined) return `page ${page}`
  const slide = whole(member(input, 'slide'))
  if (slide !== undefined) return `slide ${slide}`
  const sheet = quote(member(input, 'sheet'))
  if (sheet !== undefined) return `sheet ${sheet}`
  const sheetNumber = whole(member(input, 'sheet_number'))
  if (sheetNumber !== undefined) return `sheet ${sheetNumber}`
  return undefined
}

/** Where a result says it is, by number only: sheet names in results come from the document. */
function resultPlace(result: Fields): string | undefined {
  const page = whole(member(result, 'page'))
  if (page !== undefined) return `page ${page}`
  const slide = whole(member(result, 'slide'))
  if (slide !== undefined) return `slide ${slide}`
  const sheetNumber = whole(member(result, 'sheet_number'))
  if (sheetNumber !== undefined) return `sheet ${sheetNumber}`
  return undefined
}

const A1_RANGE = /^(\$?[A-Za-z]{1,3}\$?\d{1,7}(:\$?[A-Za-z]{1,3}\$?\d{1,7})?|\$?[A-Za-z]{1,3}:\$?[A-Za-z]{1,3}|\$?\d{1,7}:\$?\d{1,7})$/

/** The range when it reads as an A1 reference (anything else is not echoed), and " on sheet …". */
function cellsTarget(input: Fields): { range?: string; on: string } {
  const given = member(input, 'range')
  const range = typeof given === 'string' && A1_RANGE.test(given) ? given.toUpperCase() : undefined
  const sheet = quote(member(input, 'sheet'))
  const sheetNumber = whole(member(input, 'sheet_number'))
  const on = sheet !== undefined ? ` on sheet ${sheet}` : sheetNumber !== undefined ? ` on sheet ${sheetNumber}` : ''
  return { range, on }
}

const KIND_UNIT: Readonly<Record<string, string>> = { slides: 'slide', document: 'page', sheets: 'sheet' }

interface Lines {
  running: string
  done: (result: Fields) => string
  /** What the step tried to do, for "Couldn't …: reason". */
  attempt: string
}

function outlineLines(): Lines {
  return {
    running: "Looking at the document's outline",
    done: (result) => {
      const count = whole(member(result, 'count'))
      const kind = member(result, 'kind')
      const unit = typeof kind === 'string' && Object.prototype.hasOwnProperty.call(KIND_UNIT, kind) ? KIND_UNIT[kind] : undefined
      return count !== undefined && unit !== undefined ? `Read the outline: ${plural(count, unit)}` : 'Read the outline'
    },
    attempt: 'read the outline',
  }
}

function textLines(input: Fields): Lines {
  const where = place(input) ?? 'a page'
  const offset = whole(member(input, 'offset'))
  return {
    running: offset !== undefined && offset > 0 ? `Reading more of ${where}` : `Reading ${where}`,
    done: (result) => (member(result, 'truncated') === true ? `Read part of ${where}` : `Read ${where}`),
    attempt: `read ${where}`,
  }
}

function cellsLines(input: Fields): Lines {
  const { range, on } = cellsTarget(input)
  const target = `${range === undefined ? 'cells' : `cells ${range}`}${on}`
  return {
    running: `Reading ${target}`,
    done: (result) => {
      const cells = member(result, 'cells')
      if (!Array.isArray(cells)) return `Read ${target}`
      return `Read ${plural(cells.length, 'cell')}${range === undefined ? '' : ` from ${range}`}${on}`
    },
    attempt: `read ${target}`,
  }
}

function searchLines(input: Fields): Lines {
  const query = quote(member(input, 'query'))
  const forQuery = query === undefined ? '' : ` for ${query}`
  return {
    running: `Searching${forQuery}…`,
    done: (result) => {
      const total = whole(member(result, 'total'))
      if (total === undefined) return `Searched${forQuery}`
      return total === 0 ? `No matches${forQuery}` : `${plural(total, 'match')}${forQuery}`
    },
    attempt: query === undefined ? 'search' : `search${forQuery}`,
  }
}

function matchLines(input: Fields): Lines {
  const match = whole(member(input, 'match'))
  const which = match === undefined ? 'a match' : `match ${match}`
  return {
    running: `Showing ${which}`,
    done: (result) => {
      const where = resultPlace(result)
      return where === undefined ? `Showed ${which}` : `Showed ${which}, on ${where}`
    },
    attempt: `show ${which}`,
  }
}

function goToLines(input: Fields): Lines {
  const where = place(input) ?? 'a place in the document'
  return { running: `Going to ${where}`, done: () => `Went to ${where}`, attempt: `go to ${where}` }
}

function showOn(result: Fields): string {
  if (member(result, 'presenting') === false) return 'The slideshow ended'
  const slide = whole(member(result, 'slide'))
  return slide === undefined ? 'Slideshow moved' : `Slideshow on slide ${slide}`
}

function slideshowLines(input: Fields): Lines {
  const slide = whole(member(input, 'slide'))
  switch (member(input, 'action')) {
    case 'start':
      return {
        running: slide === undefined ? 'Asking you to start the slideshow' : `Asking you to start the slideshow at slide ${slide}`,
        done: (result) => {
          const at = whole(member(result, 'slide'))
          if (member(result, 'already') === true) return at === undefined ? 'The slideshow is already running' : `The slideshow is already running, on slide ${at}`
          return at === undefined ? 'Started the slideshow' : `Started the slideshow at slide ${at}`
        },
        attempt: 'start the slideshow',
      }
    case 'next':
      return { running: 'Next slide', done: showOn, attempt: 'move the slideshow' }
    case 'previous':
      return { running: 'Previous slide', done: showOn, attempt: 'move the slideshow' }
    case 'go_to':
      return { running: slide === undefined ? 'Moving the slideshow' : `Going to slide ${slide} in the slideshow`, done: showOn, attempt: 'move the slideshow' }
    case 'exit':
      return { running: 'Ending the slideshow', done: () => 'The slideshow ended', attempt: 'end the slideshow' }
    default:
      return { running: 'Using the slideshow', done: () => 'Used the slideshow', attempt: 'use the slideshow' }
  }
}

function linesFor(tool: string, input: Fields): Lines {
  switch (tool) {
    case 'get_outline':
      return outlineLines()
    case 'get_text':
      return textLines(input)
    case 'get_cells':
      return cellsLines(input)
    case 'search':
      return searchLines(input)
    case 'show_match':
      return matchLines(input)
    case 'go_to':
      return goToLines(input)
    case 'slideshow':
      return slideshowLines(input)
    default:
      return { running: 'Using a tool', done: () => 'Used a tool', attempt: 'use a tool' }
  }
}

/** The step line: what is happening while the call runs, what it found or why it failed once it is done. */
export function describeStep(step: AssistantStep, phase: 'running' | 'done'): string {
  const tool = typeof step.tool === 'string' ? step.tool : ''
  const lines = linesFor(tool, fields(step.input))
  if (phase === 'running') return lines.running
  if (isDeclined(step.result)) return DECLINED_LINE
  const code = errorCode(step.result)
  if (code !== undefined) return `Couldn't ${lines.attempt}: ${reason(tool, code)}`
  return lines.done(fields(step.result))
}
