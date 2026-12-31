/** Turns what the sheet engine reports into words for a reader. No React here. */
import { sheet } from '../../i18n/en/sheet'
import { sheetErrorId } from '../../i18n/sheetErrors'
import { EN, say } from '../../i18n/say'
import type { T, TextRef, TextSource } from '../../i18n/types'
import type { CfFacts } from '../../xlsx/cf/describe'
import { CF_LIMITS } from '../../xlsx/cf/limits'
import type { ViewportWords } from '../../xlsx/view/viewportWords'
import type { OperationRefusal, TypedCondition } from '../../xlsx/view/contracts'
import { boundedSelectionText, type CellPlace, type SelectionNews } from '../../xlsx/view/selection'
import type { ControlProgress, ControlResult, ControlSnapshot } from './controlsClient'

/** Words a notice as it renders, so a language change rewords what is on screen. A pivot notice, whose messages `t`
 * does not hold, takes them from `source`. */
export type SheetLine = (t: T<typeof sheet>, source?: TextSource) => string
/** A notice as it is stored. `id` says which notice it is, whatever the language. */
export interface SheetNotice { id: string; line: SheetLine; /** A refusal or a failure: the status line shows it whole. */ failed?: true }
export type Announce = (notice: SheetNotice | null) => void

/** The messages without arguments. */
export type PlainKey = { [K in keyof typeof sheet]: (typeof sheet)[K] extends string ? K : never }[keyof typeof sheet]
/** Whether the status line shows it whole, on more rows when it needs them. */
export const mayWrap = (notice: SheetNotice | null | undefined): boolean => !!notice?.failed
/** What went as asked, or is still going. Any other message without arguments is a failure. */
const ROUTINE: ReadonlySet<PlainKey> = new Set<PlainKey>(['sheet.allSelected', 'sheet.cleared', 'sheet.noRecords', 'sheet.sorted', 'sheet.filterApplied', 'sheet.filterReplaced', 'sheet.filterSame', 'sheet.filterSameReplaced', 'sheet.filterCleared', 'sheet.filterClearedSaved', 'sheet.sizesReset', 'sheet.canceled',
  'sheet.copied', 'sheet.copyWaiting', 'sheet.copyCanceled', 'sheet.resolving', 'sheet.classPending', 'sheet.valuesLoading', 'sheet.pivotExpanded', 'sheet.pivotCollapsed', 'sheet.printPreparing'])
export const plain = (key: PlainKey): SheetNotice => ({ id: key, line: (t) => t(key), ...(ROUTINE.has(key) ? {} : { failed: true }) })

const english = say(EN, sheet)

export function refusalNotice(refusal: OperationRefusal): SheetNotice {
  const detail = 'message' in refusal ? refusal.message : refusal.reason
  const id = sheetErrorId(detail, 'code' in refusal ? refusal.code : undefined, refusal.reason)
  // In English every refusal starts the same way; the detail alone is not a sentence there.
  return { id: id ?? `sheet.refused:${detail}`, failed: true, line: (t) => id ? t(id, { raw: english('sheet.refused', { detail }) }) : t('sheet.refused', { detail }) }
}

/** An engine's English sentence by its wording or its code, else a general line with that sentence as the detail. */
export function messageNotice(message: string, code?: unknown): SheetNotice {
  const raw = boundedSelectionText(message), id = sheetErrorId(raw, code)
  return id ? { id, failed: true, line: (t) => t(id, { raw }) } : { id: `sheet.failed:${raw}`, failed: true, line: (t) => t('sheet.failed', { detail: raw }) }
}

/** What is worded for an error; `fallback` for what is no error. */
export const errorNotice = (error: unknown, fallback: PlainKey): SheetNotice =>
  error instanceof Error ? messageNotice(error.message, (error as { code?: unknown }).code) : plain(fallback)

export function failureNotice(result: Exclude<ControlResult, { snapshot: ControlSnapshot }>): SheetNotice {
  if (result.kind === 'refused') return refusalNotice(result.refusal)
  return plain(result.kind === 'incomplete' ? 'sheet.incomplete' : result.kind === 'stale' ? 'sheet.stale' : 'sheet.canceled')
}

/** A stored notice in the reader's language; no text for none. */
export const noticeText = (notice: SheetNotice | null | undefined, t: T<typeof sheet>, source?: TextSource): string => notice?.line(t, source) ?? ''

/** A notice the loader left on the document. It carries its own English, so a sheet does not load the file of error texts. */
export const loaderNotice = (source: TextSource | undefined, { id, args }: TextRef, english: string): string =>
  (say(source, { [id]: english }) as (id: string, args?: Record<string, unknown>) => string)(id, args)

/** A cell's value: its text, or the words around it when it has some. */
export type CellWords = string | SheetLine
/** A cell's address, its value when given, and where it came from. */
export function cellText(t: T<typeof sheet>, { cell, original }: CellPlace, text?: CellWords): string {
  if (text === undefined) return original ? t('sheet.atOriginal', { cell, original }) : cell
  const value = boundedSelectionText(typeof text === 'string' ? text : text(t))
  return original ? t('sheet.atValueOriginal', { cell, value, original }) : t('sheet.atValue', { cell, value })
}
const NEWS = { activeMoved: 'sheet.activeMoved', anchorMoved: 'sheet.anchorMoved', 'filter-hidden': 'sheet.atFilterHidden', 'authored-hidden': 'sheet.atAuthorHidden' } as const
/** What a change of the selection announces; `text` is the active cell's value, when known. */
export function selectionNotice(news: SelectionNews, text?: CellWords): SheetNotice {
  if (news.kind === 'noRecords') return plain('sheet.noRecords')
  const { kind, at } = news, id = `sheet.selection:${kind}:${at.cell}`
  return { id, line: (t) => { const cell = cellText(t, at, text); return kind === 'active' ? cell : t(NEWS[kind], { cell }) } }
}
const SELECTED = { cells: 'sheet.selectedCells', column: 'sheet.selectedColumn', columns: 'sheet.selectedColumns', row: 'sheet.selectedRow', rows: 'sheet.selectedRows' } as const
/** What an extended selection covers: the names its headers show, and how many more ranges are selected. */
export interface SelectedSpan { kind: keyof typeof SELECTED; range: string; more: number }
export function extendedNotice(at: CellPlace, text: CellWords | undefined, { kind, range, more }: SelectedSpan): SheetNotice {
  return { id: `sheet.extended:${at.cell}:${range}:${more}`, line: (t) => {
    const selected = t(SELECTED[kind], { cell: cellText(t, at, text), range })
    return more ? t('sheet.moreRanges', { text: selected, n: more }) : selected
  } }
}

export const OPERATORS: Record<Extract<TypedCondition, { op: string }>['op'], `sheet.op${string}` & keyof typeof sheet> = {
  gt: 'sheet.opGt', gte: 'sheet.opGte', lt: 'sheet.opLt', lte: 'sheet.opLte', eq: 'sheet.opEq', neq: 'sheet.opNeq', between: 'sheet.opBetween', contains: 'sheet.opContains',
  'not-contains': 'sheet.opNotContains', begins: 'sheet.opBegins', ends: 'sheet.opEnds', before: 'sheet.opBefore', after: 'sheet.opAfter',
}
export const PRESETS = {
  today: 'sheet.presetToday', yesterday: 'sheet.presetYesterday', tomorrow: 'sheet.presetTomorrow',
  thisWeek: 'sheet.presetThisWeek', thisMonth: 'sheet.presetThisMonth', thisYear: 'sheet.presetThisYear',
} as const
const STEPS = {
  'loading-values': 'sheet.stepLoading', preparing: 'sheet.stepPreparing', searching: 'sheet.stepSearching',
  sorting: 'sheet.stepSorting', filtering: 'sheet.stepFiltering', applying: 'sheet.stepApplying',
} as const
/** How far a sort or a filter has come. */
export const progressNotice = ({ step, completed: n, total }: ControlProgress): SheetNotice => ({ id: STEPS[step], line: (t) => t(STEPS[step], { n, total }) })

const CF_PARTS = { number: 'sheet.cfNumber', fill: 'sheet.cfFill', font: 'sheet.cfFont', border: 'sheet.cfBorder' } as const
/** What a conditional format does to a cell, in at most `CF_LIMITS.descriptorUnits`: a bar without its icon when both are too long, else only that a format applies. */
export function cfText(t: T<typeof sheet>, facts: CfFacts): string {
  if (facts.kind === 'unavailable') return t('sheet.cfWithheld')
  const candidates: string[] = []
  if (facts.kind === 'formats') candidates.push(t('sheet.cfAppliedTo', { parts: facts.parts.map((part) => t(CF_PARTS[part])) }))
  else {
    const { bar, scale, icon } = facts
    if (bar !== undefined && icon) candidates.push(t('sheet.cfBarIcon', { share: bar, n: icon.at, total: icon.of }))
    if (bar !== undefined) candidates.push(t('sheet.cfBar', { share: bar }))
    else if (icon) candidates.push(t('sheet.cfIcon', { n: icon.at, total: icon.of }))
    if (scale !== undefined) candidates.push(t('sheet.cfScale', { share: scale }))
  }
  return candidates.find((text) => text.length <= CF_LIMITS.descriptorUnits) ?? t('sheet.cfApplied')
}

/** A sentence of the engine about memory that ran out. */
export const memoryNotice = (message: string): SheetNotice => messageNotice(message, 'resource-limit')
/** What is painted on the sheet in place of cells. */
export const paintWords = (t: T<typeof sheet>, source?: TextSource): ViewportWords => ({
  ...(source?.drawn ? { drawn: source.drawn(source.over) } : {}),
  loading: t('sheet.loadingCells'), coarse: t('sheet.paintZoomIn'), noLayout: t('sheet.paintNoLayout'), failed: t('sheet.paintFailed'),
  memory: (message) => memoryNotice(message).line(t),
})

/** One column or row, by the name its header shows. */
export interface AxisLine { column: boolean; name: string }
const axisKey = <K extends string>(at: AxisLine, what: K) => `sheet.${at.column ? 'column' : 'row'}${what[0]!.toUpperCase()}${what.slice(1)}` as `sheet.${'column' | 'row'}${Capitalize<K>}`

/** Why a column or a row kept its size. */
export function keptSizeNotice(at: AxisLine, why: 'hidden' | 'tooMany' | 'noMemory' | 'fitMemory' | 'notInMode' | 'notResized' | 'notFitted'): SheetNotice {
  const key = axisKey(at, why)
  return { id: `${key}:${at.name}`, failed: true, line: (t) => t(key, { name: at.name }) }
}
export function impossibleSizeNotice(at: AxisLine, px: number): SheetNotice {
  const key = axisKey(at, 'cannot')
  return { id: `${key}:${at.name}:${px}`, failed: true, line: (t) => t(key, { name: at.name, px }) }
}
/** The size a column or a row now has. */
export function sizedNotice(at: AxisLine, px: number, limits: { min: number; max: number }, fit: boolean): SheetNotice {
  const key = axisKey(at, px === limits.max ? fit ? 'fitMax' : 'sizeMax' : px === limits.min ? fit ? 'fitMin' : 'sizeMin' : fit ? 'fit' : 'size')
  return { id: `${key}:${at.name}:${px}`, line: (t) => t(key, { name: at.name, px }) }
}
