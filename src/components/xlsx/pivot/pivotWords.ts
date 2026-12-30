/**
 * Words for the notices of pivot tables, slicers and timelines. The engine, its worker and the controllers report
 * English sentences; here each becomes a notice that words itself as it renders. No React here.
 */
import { pivot } from '../../../i18n/en/pivot'
import { sheet } from '../../../i18n/en/sheet'
import { EN, say } from '../../../i18n/say'
import { sheetErrorId } from '../../../i18n/sheetErrors'
import type { T, TextSource } from '../../../i18n/types'
import type { SheetNotice } from '../sheetWords'

type PivotKey = keyof typeof pivot
/** The messages that in English show the sentence they are given. */
type RawKey = { [K in PivotKey]: (typeof pivot)[K] extends (args: { raw: string }) => string ? K : never }[PivotKey]
type PlainPivotKey = { [K in PivotKey]: (typeof pivot)[K] extends string ? K : never }[PivotKey]

/** What went as asked. Any other notice is a refusal or a failure. */
const ROUTINE: ReadonlySet<string> = new Set<PivotKey>(['pivot.applied', 'pivot.resetDone', 'pivot.slicerApplied', 'pivot.timelineApplied', 'pivot.timelineLevelDone'])
/** The sentences without values, by their English. */
const EXACT = new Map(Object.entries(pivot).flatMap(([key, text]) => typeof text === 'string' ? [[text, key as PlainPivotKey] as const] : []))
/** The sentences a reader can cause that carry details, by their English wording. The first that fits is taken. */
const RULES: readonly (readonly [RegExp, RawKey])[] = [
  [/would overlap cell/, 'pivot.overlap'],
  [/memory (budget|grant)|could not be admitted|needs more memory|[Nn]ot enough .*memory|admitted candidate and reply bytes/, 'pivot.memory'],
  [/has too many items/, 'pivot.manyItems'],
  [/^every item of field .* would be hidden|would have no item selected/, 'pivot.allHidden'],
  [/combining them is not measured/, 'pivot.twoFilters'],
  [/changed meanwhile|was released|has no open session|is out of date$|opening was cancelled|^Pivot operation cancelled|^Sheet \d+ has no pivot table |^Open (the|every linked) pivot before/, 'pivot.changed'],
  [/^The field list is disabled for/, 'pivot.noFieldList'],
  [/^Only numeric fields can be grouped/, 'pivot.onlyNumbers'],
  [/(overlapping filter|already has a filter|report-filter selection|hidden items) that the (slicer|timeline) cannot/, 'pivot.hasFilter'],
  [/^(Slicer|Timeline( level)?|The slicer|The timeline) change failed/, 'pivot.controlFailed'],
  [/^(This|The|The saved) (slicer|timeline) |^This pivot cannot be opened for a (slicer|timeline)|^Date timelines|^(Resident )?[Ll]inked (slicer|control)|^A linked (slicer|control)|^The linked control|^A target of |^The requested pivots|linked-control/, 'pivot.controlUnsupported'],
  [/^This pivot table cannot be changed: | (is|are) shown as saved: |differs from its saved cells at|cannot be checked against its saved cells|cannot be recomputed \(|pivot charts? .*cannot follow its changes|cannot follow its charts/, 'pivot.asSaved'],
]
const SPILL = /^Pivot table (.*) can't fit: #SPILL!\. Cell ([A-Z]+\d+) on (.*) is in the way\.$/s
const REFRESHED = /^Pivot table (.*) was refreshed from the workbook's data, as Excel does when it opens this file\.$/s
const WILL_REFRESH = /^Pivot table (.*) is refreshed when Excel opens this file; here it is refreshed from the workbook's data on its first change$/s
const TAKEN = /^A data field named "(.*)" already exists\.$/s
const NOT_AVAILABLE = pivot['pivot.notAvailable']({ why: '' })

type PivotLine = (t: T<typeof pivot>) => string
/** A pivot notice from its message. It takes the pivot messages from the language, which the sheet's `t` does not hold. */
const notice = (id: string, line: PivotLine, routine = false): SheetNotice =>
  ({ id, line: (_, source = EN) => line(say(source, pivot)), ...(routine ? {} : { failed: true }) })
export const pivotPlain = (key: PlainPivotKey): SheetNotice => notice(key, (t) => t(key), ROUTINE.has(key))

/** Two notices said together. */
export const joinNotices = (first: SheetNotice, second: SheetNotice): SheetNotice => ({
  id: `${first.id}+${second.id}`, line: (t, source) => `${first.line(t, source)} ${second.line(t, source)}`, ...(first.failed || second.failed ? { failed: true } : {}),
})

/** The notice for one English sentence. One that is not known becomes a general line with the sentence as its detail. */
export function pivotNotice(message: string): SheetNotice {
  const exact = EXACT.get(message)
  if (exact) return pivotPlain(exact)
  for (const done of ['pivot.applied', 'pivot.resetDone'] as const) if (message.endsWith(` ${pivot[done]}`)) return joinNotices(pivotNotice(message.slice(0, -pivot[done].length - 1)), pivotPlain(done))
  if (message.startsWith(NOT_AVAILABLE)) {
    const why = pivotNotice(message.slice(NOT_AVAILABLE.length))
    return { id: `pivot.notAvailable:${why.id}`, failed: true, line: (t, source = EN) => say(source, pivot)('pivot.notAvailable', { why: why.line(t, source) }) }
  }
  const spill = SPILL.exec(message)
  if (spill) return notice(`pivot.spill:${message}`, (t) => t('pivot.spill', { name: spill[1]!, cell: spill[2]!, sheet: spill[3]! }))
  const refreshed = REFRESHED.exec(message)
  if (refreshed) return notice(`pivot.wasRefreshed:${message}`, (t) => t('pivot.wasRefreshed', { name: refreshed[1]! }), true)
  const willRefresh = WILL_REFRESH.exec(message)
  if (willRefresh) return notice(`pivot.refreshed:${message}`, (t) => t('pivot.refreshed', { name: willRefresh[1]! }), true)
  const taken = TAKEN.exec(message)
  if (taken) return notice(`pivot.nameTaken:${message}`, (t) => t('pivot.nameTaken', { name: taken[1]! }))
  const rule = RULES.find(([pattern]) => pattern.test(message))?.[1]
  if (rule) return notice(`${rule}:${message}`, (t) => t(rule, { raw: message }))
  const general = sheetErrorId(message)
  if (general) return { id: general, failed: true, line: (t) => t(general, { raw: message }) }
  return notice(`pivot.failed:${message}`, (t) => t('pivot.failed', { detail: message }))
}
/** What is worded for an error; `fallback` for what is no error. */
export const pivotError = (error: unknown, fallback: PlainPivotKey): SheetNotice => error instanceof Error ? pivotNotice(error.message) : pivotPlain(fallback)
/** What was left out or changed as the file loaded: it is about the sheet's view, not about a change the reader made. */
export function pivotLoadNotice(message: string): SheetNotice {
  const known = pivotNotice(message)
  return known.id.startsWith('pivot.failed:') ? { id: `sheet.notice:${message}`, line: (t) => t('sheet.notice', { detail: message }) } : known
}

/** Text for the pivot controls: `t` their own messages, `s` the sheet's, `said` a notice or an engine's sentence. */
export function pivotWordsIn(source: TextSource | undefined) {
  const s = say(source, sheet)
  return { t: say(source, pivot), s, tag: source?.tag, said: (message: SheetNotice | string | null) => !message ? '' : (typeof message === 'string' ? pivotNotice(message) : message).line(s, source) }
}
export type PivotText = ReturnType<typeof pivotWordsIn>
