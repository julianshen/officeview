import { describe, expect, it } from 'vitest'
import { errorNotice, failureNotice, refusalNotice, type SheetNotice } from '../src/components/xlsx/sheetWords'
import { sheet } from '../src/i18n/en/sheet'
import { fmt } from '../src/i18n/fmt'
import de from '../src/i18n/locales/de'
import { EN, say } from '../src/i18n/say'
import type { OperationRefusal, RefusalReason } from '../src/xlsx/view/contracts'
import { FindError } from '../src/xlsx/view/find'
import { lowerDateCondition } from '../src/xlsx/view/datePredicates'
import { LayoutAdmissionError } from '../src/xlsx/view/textLayout'
import { compileKeyMatcher } from '../src/xlsx/view/textFilter'
import { CANCEL_MESSAGES } from '../src/worker/viewerProtocol'
import { StreamSessionError } from '../src/stream/remote/errors'

const en = say(EN, sheet)
const german = say({ tag: 'de', table: de, f: fmt('de') }, sheet)
const both = (notice: SheetNotice) => [notice.line(en), notice.line(german)] as const
const thrown = (run: () => unknown): Error => { try { run() } catch (e) { return e as Error } throw new Error('nothing was thrown') }

const range = { r0: 0, r1: 1, c0: 0, c1: 1 }
/** What English says today, and whether German still needs the English detail. */
const REASONS: Record<RefusalReason, [OperationRefusal, string, 'detail'?]> = {
  pivot: [{ reason: 'pivot', range, message: 'It would change a PivotTable.' }, 'It would change a PivotTable.', 'detail'],
  'formula-value-unavailable': [{ reason: 'formula-value-unavailable', count: 2, firstAddress: { row: 0, col: 0 } }, 'formula-value-unavailable.'],
  merge: [{ reason: 'merge', range }, 'merge.'],
  'fixed-array': [{ reason: 'fixed-array', range }, 'fixed-array.'],
  'dynamic-spill': [{ reason: 'dynamic-spill', range }, 'dynamic-spill.'],
  'outside-column-data': [{ reason: 'outside-column-data', range }, 'outside-column-data.'],
  'drawing-impact': [{ reason: 'drawing-impact', drawingId: 'd1' }, 'drawing-impact.'],
  incomplete: [{ reason: 'incomplete', missing: [] }, 'incomplete.'],
  'source-error': [{ reason: 'source-error', code: 'stale-source', retryable: true, message: 'Source generation changed' }, 'Source generation changed.'],
  'ambiguous-selection': [{ reason: 'ambiguous-selection', message: 'No active cell to seed range detection' }, 'No active cell to seed range detection.'],
  'invalid-range': [{ reason: 'invalid-range', message: 'Malformed explicit selection range' }, 'Malformed explicit selection range.', 'detail'],
  'invalid-rule': [{ reason: 'invalid-rule', message: 'Choose at most eight sort levels.' }, 'Choose at most eight sort levels.'],
  'resource-limit': [{ reason: 'resource-limit', message: 'View exceeds the session memory budget.' }, 'View exceeds the session memory budget.'],
  unsupported: [{ reason: 'unsupported', message: 'Not available yet' }, 'Not available yet.', 'detail'],
}

describe('a limit that is not the memory', () => {
  it('names what to do: narrow the search, or copy less', () => {
    const find = thrown(() => { throw new FindError('resource-limit', 'Find would buffer more than 10000 hits; narrow the search or the sheets') })
    const copy = Object.assign(new Error('Copy is too large. Select a smaller range.'), { code: 'resource-limit' })
    const text = (e: Error) => both(errorNotice(e, 'sheet.copyRetry'))
    expect(text(find)).toEqual([find.message, (de['sheet.manyHits'] as unknown as () => string)()])
    expect(text(copy)).toEqual([copy.message, (de['sheet.copyLarge'] as unknown as () => string)()])
  })
})

describe('a refused operation', () => {
  it.each(Object.entries(REASONS))('%s says what it says today, and a whole sentence in German', (reason, [refusal, detail, shown]) => {
    const [english, translated] = both(refusalNotice(refusal))
    expect(english).toBe(`Operation refused: ${detail}`)
    expect(translated).not.toContain('Operation refused')
    if (shown) expect(translated).toContain(detail.replace(/\.$/, ''))
    else { expect(translated).not.toContain(reason); expect(translated).not.toContain(detail.replace(/\.$/, '')) }
  })
  it('says what else ended one', () => {
    expect(both(failureNotice({ kind: 'stale' }))[0]).toBe('Source or view changed; reopen and retry.')
    expect(both(failureNotice({ kind: 'cancelled' }))[0]).toBe('Operation canceled.')
    expect(both(failureNotice({ kind: 'incomplete' }))[0]).toBe('Source data is incomplete; wait and retry.')
    for (const kind of ['stale', 'cancelled', 'incomplete'] as const) { const [a, b] = both(failureNotice({ kind })); expect(b).not.toBe(a) }
  })
})

describe('an error', () => {
  it.each<[string, () => Error]>([
    ['a wildcard before a letter', () => thrown(() => compileKeyMatcher('contains', 'a~b', true, 'default'))],
    ['a wildcard at the end', () => thrown(() => compileKeyMatcher('contains', 'a~', true, 'default'))],
    ['dates in the wrong order', () => thrown(() => lowerDateCondition({ kind: 'date', op: 'between', first: { year: 2026, month: 5, day: 2 }, second: { year: 2026, month: 5, day: 1 } }, { dateSystem: '1900', timeZone: 'UTC', nowMs: 0 }))],
    ['a day that does not exist', () => thrown(() => lowerDateCondition({ kind: 'date', op: 'eq', first: { year: 2026, month: 2, day: 31 } }, { dateSystem: '1900', timeZone: 'UTC', nowMs: 0 }))],
    ['a query that took too long', () => new FindError('resource-limit', CANCEL_MESSAGES['query-timeout'])],
    ['too little memory', () => new FindError('resource-limit', 'Formatting exceeds the memory budget.')],
    ['too little memory for text', () => new LayoutAdmissionError()],
    ['a sheet that changed', () => new FindError('stale', 'Search owner changed')],
    ['a busy server', () => new StreamSessionError('rate-limited')],
  ])('%s is worded without its English', (_, make) => {
    const e = make(), [english, translated] = both(errorNotice(e, 'sheet.unavailable'))
    expect(english).toBe(e.message)
    expect(translated).not.toContain(e.message)
  })
  it('a timeout is known by one id, wherever it comes from', () => {
    expect(errorNotice(new Error(CANCEL_MESSAGES['query-timeout']), 'sheet.unavailable').id).toBe('sheet.timeout')
  })
  it('that nobody listed keeps its English, after a general line in German', () => {
    const [english, translated] = both(errorNotice(new Error('Bad lane 7'), 'sheet.unavailable'))
    expect(english).toBe('Bad lane 7')
    expect(translated).toMatch(/^\P{Lu}*\p{Lu}.+Bad lane 7/u)
    expect(translated).not.toBe('Bad lane 7')
  })
  it.each([undefined, null, 'text', 7, {}, { message: 5 }])('%j, which is no error, gives the fallback', (value) => {
    expect(both(errorNotice(value, 'sheet.unavailable'))).toEqual(['Operation unavailable; retry.', german('sheet.unavailable')])
  })
  it('is cut to 256 characters, as before', () => {
    expect(both(errorNotice(new Error('x'.repeat(400)), 'sheet.unavailable'))[0]).toHaveLength(256)
  })
})
