import { readMember } from '../errors'
import { cutText } from '../tools/cut'
import { sayEnglish } from './i18n/load'
import type { AssistantMessages, T } from './i18n/types'
import type { AssistantStep } from './types'

/**
 * The one-line text shown for a tool step. Lines are built only from the tool's name, numbers and the model's own
 * query, range or sheet name (quoted, at most QUOTE_CHARS), never from a result's text or an error's message, which
 * can carry document text.
 */

export const QUOTE_CHARS = 60

type Key = keyof AssistantMessages
type Why = Extract<Key, `why.${string}`>

const REASONS: Readonly<Record<string, Why>> = {
  'text-unavailable': 'why.copy',
  'no-such-page': 'why.noPage',
  'no-such-match': 'why.noMatch',
  'no-such-sheet': 'why.noSheet',
  'bad-range': 'why.badRange',
  'too-large': 'why.tooLarge',
  'not-a-spreadsheet': 'why.notSheets',
  'not-a-presentation': 'why.notSlides',
  'not-presenting': 'why.noShow',
  'already-presenting': 'why.showRunning',
  'needs-user': 'why.needsYou',
  'document-changed': 'why.documentChanged',
  disposed: 'why.stopped',
  stopped: 'why.stopped',
  'no-viewer': 'why.noDocument',
  busy: 'why.busy',
  'not-ready': 'why.notReady',
  'rate-limited': 'why.serverBusy',
  'quota-exhausted': 'why.serverLimit',
  'search-changed': 'why.searchChanged',
  'empty-query': 'why.badRequest',
  'bad-query': 'why.badRequest',
  'bad-input': 'why.badRequest',
  'unknown-tool': 'why.badRequest',
  'not-supported': 'why.unsupported',
  'sorted-view': 'why.sorted',
  'not-moved': 'why.notMoved',
  'not-presentable': 'why.presentOff',
  'load-failed': 'why.showFailed',
}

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

/** The model's own words as a line shows them: on one line, cut to QUOTE_CHARS. Each language adds its quotation marks. */
function quoted(value: unknown): string | undefined {
  if (typeof value !== 'string') return undefined
  const flat = value.replace(/[\u0000-\u001f\u007f\u2028\u2029]+/g, ' ').trim()
  return flat.length > 0 ? cutText(flat, QUOTE_CHARS) : undefined
}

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

function reason(tool: string, code: string): Why {
  if (tool === 'search' && code === 'text-unavailable') return 'why.search'
  return Object.prototype.hasOwnProperty.call(REASONS, code) ? REASONS[code] : 'why.unknown'
}

/** What a step's input, or its result, points at. */
interface Place {
  readonly kind: 'Page' | 'Slide' | 'Sheet' | 'Named' | 'Any'
  /** The page, slide or sheet number; 0 for the other kinds. */
  readonly n: number
  /** The sheet's name as the model gave it, for `Named`. */
  readonly name: string
}

/** A result's place is read by number only (`byName` false): sheet names in results come from the document. */
function placeOf(source: Fields, byName: boolean): Place {
  const page = whole(member(source, 'page'))
  if (page !== undefined) return { kind: 'Page', n: page, name: '' }
  const slide = whole(member(source, 'slide'))
  if (slide !== undefined) return { kind: 'Slide', n: slide, name: '' }
  return sheetOf(source, byName)
}

function sheetOf(source: Fields, byName: boolean): Place {
  const name = byName ? quoted(member(source, 'sheet')) : undefined
  if (name !== undefined) return { kind: 'Named', n: 0, name }
  const n = whole(member(source, 'sheet_number'))
  return n === undefined ? { kind: 'Any', n: 0, name: '' } : { kind: 'Sheet', n, name: '' }
}

const A1_RANGE = /^(\$?[A-Za-z]{1,3}\$?\d{1,7}(:\$?[A-Za-z]{1,3}\$?\d{1,7})?|\$?[A-Za-z]{1,3}:\$?[A-Za-z]{1,3}|\$?\d{1,7}:\$?\d{1,7})$/

interface Lines {
  running(): string
  done(result: Fields): string
  /** `why` is the reason, a message of its own that follows a colon. */
  failed(why: string): string
}

function outlineLines(t: T): Lines {
  return {
    running: () => t('step.outline'),
    done: (result) => {
      const c = whole(member(result, 'count'))
      const kind = member(result, 'kind')
      if (c === undefined) return t('step.outlineDone')
      if (kind === 'slides') return t('step.outlineSlides', { c })
      if (kind === 'document') return t('step.outlinePages', { c })
      if (kind === 'sheets') return t('step.outlineSheets', { c })
      return t('step.outlineDone')
    },
    failed: (why) => t('step.outlineFailed', { why }),
  }
}

/** The messages that name a place, one for each kind of place. */
type Placed = 'read' | 'readMore' | 'readDone' | 'readPart' | 'readFailed' | 'go' | 'goDone' | 'goFailed'

/** `t` for a message chosen by its id: an id built from parts gives the compiler no single set of arguments. */
function pick(t: T, key: Key, args: { m?: number; n?: number; name?: string; c?: number; range?: string; why?: string }): string {
  return (t as unknown as (key: Key, args: object) => string)(key, args)
}

function placed(t: T, id: Placed, { kind, n, name }: Place, why = ''): string {
  return pick(t, `step.${id}${kind}`, { n, name, why })
}

function textLines(t: T, input: Fields): Lines {
  const where = placeOf(input, true)
  const offset = whole(member(input, 'offset'))
  return {
    running: () => placed(t, offset !== undefined && offset > 0 ? 'readMore' : 'read', where),
    done: (result) => placed(t, member(result, 'truncated') === true ? 'readPart' : 'readDone', where),
    failed: (why) => placed(t, 'readFailed', where, why),
  }
}

/** The range is named when it reads as an A1 reference; anything else is not echoed. */
function cellsLines(t: T, input: Fields): Lines {
  const given = member(input, 'range')
  const range = typeof given === 'string' && A1_RANGE.test(given) ? given.toUpperCase() : undefined
  const { kind, n, name } = sheetOf(input, true)
  const sheet = kind === 'Sheet' || kind === 'Named' ? kind : ''
  const line = (id: 'cells' | 'cellsDone' | 'cellsRead' | 'cellsFailed', more: { c?: number; why?: string } = {}) =>
    pick(t, `step.${id}${range === undefined ? '' : 'Range'}${sheet}`, { n, name, range, ...more })
  return {
    running: () => line('cells'),
    done: (result) => {
      const cells = member(result, 'cells')
      return Array.isArray(cells) ? line('cellsDone', { c: cells.length }) : line('cellsRead')
    },
    failed: (why) => line('cellsFailed', { why }),
  }
}

function searchLines(t: T, input: Fields): Lines {
  const query = quoted(member(input, 'query'))
  return {
    running: () => (query === undefined ? t('step.searchAny') : t('step.search', { query })),
    done: (result) => {
      const c = whole(member(result, 'total'))
      if (c === undefined) return query === undefined ? t('step.searchDoneAny') : t('step.searchDone', { query })
      if (c === 0) return query === undefined ? t('step.searchNoneAny') : t('step.searchNone', { query })
      return query === undefined ? t('step.searchFoundAny', { c }) : t('step.searchFound', { c, query })
    },
    failed: (why) => (query === undefined ? t('step.searchFailedAny', { why }) : t('step.searchFailed', { query, why })),
  }
}

function matchLines(t: T, input: Fields): Lines {
  const m = whole(member(input, 'match'))
  const any = m === undefined ? 'Any' : ''
  return {
    running: () => pick(t, `step.match${any}`, { m }),
    done: (result) => {
      const { kind, n } = placeOf(result, false)
      return kind === 'Any' || kind === 'Named' ? pick(t, `step.matchDone${any}`, { m }) : pick(t, `step.matchOn${kind}${any}`, { m, n })
    },
    failed: (why) => pick(t, `step.matchFailed${any}`, { m, why }),
  }
}

function goToLines(t: T, input: Fields): Lines {
  const where = placeOf(input, true)
  return {
    running: () => placed(t, 'go', where),
    done: () => placed(t, 'goDone', where),
    failed: (why) => placed(t, 'goFailed', where, why),
  }
}

function slideshowLines(t: T, input: Fields): Lines {
  const slide = whole(member(input, 'slide'))
  const action = member(input, 'action')
  if (action === 'start') {
    return {
      running: () => (slide === undefined ? t('step.showStart') : t('step.showStartAt', { n: slide })),
      done: (result) => {
        const n = whole(member(result, 'slide'))
        if (member(result, 'already') === true) return n === undefined ? t('step.showAlready') : t('step.showAlreadyAt', { n })
        return n === undefined ? t('step.showStarted') : t('step.showStartedAt', { n })
      },
      failed: (why) => t('step.showStartFailed', { why }),
    }
  }
  if (action === 'exit') return { running: () => t('step.showEnd'), done: () => t('step.showEnded'), failed: (why) => t('step.showEndFailed', { why }) }
  if (action !== 'next' && action !== 'previous' && action !== 'go_to') return { running: () => t('step.showUse'), done: () => t('step.showUsed'), failed: (why) => t('step.showUseFailed', { why }) }
  return {
    running: () => {
      if (action === 'next') return t('step.showNext')
      if (action === 'previous') return t('step.showPrevious')
      return slide === undefined ? t('step.showMove') : t('step.showMoveTo', { n: slide })
    },
    done: (result) => {
      if (member(result, 'presenting') === false) return t('step.showEnded')
      const n = whole(member(result, 'slide'))
      return n === undefined ? t('step.showMoved') : t('step.showOn', { n })
    },
    failed: (why) => t('step.showMoveFailed', { why }),
  }
}

function linesFor(t: T, tool: string, input: Fields): Lines {
  switch (tool) {
    case 'get_outline':
      return outlineLines(t)
    case 'get_text':
      return textLines(t, input)
    case 'get_cells':
      return cellsLines(t, input)
    case 'search':
      return searchLines(t, input)
    case 'show_match':
      return matchLines(t, input)
    case 'go_to':
      return goToLines(t, input)
    case 'slideshow':
      return slideshowLines(t, input)
    default:
      return { running: () => t('step.tool'), done: () => t('step.toolDone'), failed: (why) => t('step.toolFailed', { why }) }
  }
}

/** The step line in the assistant's language: what is happening while the call runs, what it found or why it failed once it is done. */
export function stepText(t: T, step: AssistantStep, phase: 'running' | 'done'): string {
  const tool = typeof step.tool === 'string' ? step.tool : ''
  const lines = linesFor(t, tool, fields(step.input))
  if (phase === 'running') return lines.running()
  if (isDeclined(step.result)) return t('step.showDeclined')
  const code = errorCode(step.result)
  if (code !== undefined) return lines.failed(t(reason(tool, code)))
  return lines.done(fields(step.result))
}

/** The step line in English. */
export function describeStep(step: AssistantStep, phase: 'running' | 'done'): string {
  return stepText(sayEnglish, step, phase)
}
