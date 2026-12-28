import type { RefusalReason } from '../xlsx/view/contracts'
import type { sheet } from './en/sheet'

/** The messages that in English show the sentence they are given. */
export type RawId = { [K in keyof typeof sheet]: (typeof sheet)[K] extends (args: { raw: string }) => string ? K : never }[keyof typeof sheet]

/** Errors and refusals a reader can cause that no code tells apart, by their English wording. */
const RULES: readonly (readonly [RegExp, RawId])[] = [
  [/^Query timed out/, 'sheet.timeout'],
  [/^No active cell/, 'sheet.noCell'],
  [/^Blank active cell and no data/, 'sheet.noData'],
  [/^Blank active cell and the used range holds more than one/, 'sheet.manyRegions'],
  [/^More than one table contains/, 'sheet.manyTables'],
  [/^Enter a calendar date|^Invalid calendar date/, 'sheet.badDate'],
  [/^Enter a finite number/, 'sheet.badNumber'],
  [/^Wildcard escape must|^Malformed wildcard/, 'sheet.badWildcard'],
  [/^Choose 1 to 8 sort levels|^Choose at most eight sort levels/, 'sheet.badLevels'],
  [/^Choose unique columns/, 'sheet.badColumns'],
  [/^Reversed date bounds|^Missing or reversed/, 'sheet.badOrder'],
  [/^Copy is too large/, 'sheet.copyLarge'],
  [/^Find would buffer more than/, 'sheet.manyHits'],
  [/^Not enough memory to lay out this text/, 'sheet.textMemory'],
  [/^Values changed;|^A values filter needs its value list/, 'sheet.valuesChanged'],
  [/^This filter's range is not known/, 'sheet.changed'],
  [/^Too many values selected/, 'sheet.manyValues'],
  [/^Selection too large for this viewing mode/, 'sheet.selectionLarge'],
  [/^This filter isn't available/, 'sheet.noTypedFilter'],
  // The sentences of VIEW_REFUSAL_MESSAGES (src/stream/remote/text-wire.ts).
  [/^Select a cell inside the data/, 'sheet.pickCell'],
  [/^Invalid operation range\.$/, 'sheet.badRange'],
  [/^Invalid sort or filter rule\.$/, 'sheet.badRule'],
  [/^This operation is not supported\.$/, 'sheet.unsupported'],
  [/^The source could not be read; retry\.$/, 'sheet.readFailed'],
  [/^This sheet is too large to sort or filter/, 'sheet.sheetLarge'],
]
/** The codes that the sheet engine, its worker and a stream give their errors. */
const CODES: ReadonlyMap<unknown, RawId> = new Map<unknown, RawId>([
  ['resource-limit', 'sheet.memory'], ['quota', 'sheet.memory'], ['stale', 'sheet.changed'], ['stale-source', 'sheet.changed'], ['stale-view', 'sheet.changed'],
  ['cancelled', 'sheet.stopped'], ['incomplete', 'sheet.stillLoading'], ['rate-limited', 'sheet.busy'], ['formula-value-unavailable', 'sheet.noFormulaValue'],
  ['view-state-limit', 'sheet.manySorted'], ['stale-filter-values', 'sheet.valuesChanged'], ['filter-condition-refused', 'sheet.noTypedFilter'],
  ['policy-refused', 'sheet.unsupported'], ['coverage-unknown', 'sheet.unsupported'], ['unsupported-op', 'sheet.unsupported'],
])
const REASONS: Partial<Record<RefusalReason, RawId>> = {
  merge: 'sheet.hasMerged',
  'fixed-array': 'sheet.hasArray',
  'dynamic-spill': 'sheet.hasSpill',
  'outside-column-data': 'sheet.outsideData',
  'drawing-impact': 'sheet.hasDrawing',
  'formula-value-unavailable': 'sheet.noFormulaValue',
  incomplete: 'sheet.stillLoading',
  'resource-limit': 'sheet.memory',
}

/** The message of an error or a refusal: its wording first, because a code can cover several causes. */
export function sheetErrorId(message: string, code?: unknown, reason?: RefusalReason): RawId | undefined {
  return RULES.find(([pattern]) => pattern.test(message))?.[1] ?? CODES.get(code) ?? (reason && REASONS[reason])
}
