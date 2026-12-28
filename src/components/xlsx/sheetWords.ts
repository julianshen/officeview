/** Turns what the sheet engine reports into words for a reader. No React here. */
import { sheet } from '../../i18n/en/sheet'
import { sheetErrorId } from '../../i18n/sheetErrors'
import { EN, say } from '../../i18n/say'
import type { T } from '../../i18n/types'
import type { OperationRefusal } from '../../xlsx/view/contracts'
import { boundedSelectionText } from '../../xlsx/view/selection'
import type { ControlResult, ControlSnapshot } from './controlsClient'

/** Words a notice as it renders, so a language change rewords what is on screen. */
export type SheetLine = (t: T<typeof sheet>) => string
/** A notice as it is stored. `id` says which notice it is, whatever the language. */
export interface SheetNotice { id: string; line: SheetLine }
/** A bare string is English that waits for its own stage: pivots, slicers and timelines. */
export type Announce = (notice: SheetNotice | string | null) => void

/** The messages without arguments. */
export type PlainKey = { [K in keyof typeof sheet]: (typeof sheet)[K] extends string ? K : never }[keyof typeof sheet]
export const plain = (key: PlainKey): SheetNotice => ({ id: key, line: (t) => t(key) })

const english = say(EN, sheet)

export function refusalNotice(refusal: OperationRefusal): SheetNotice {
  const detail = 'message' in refusal ? refusal.message : refusal.reason
  const id = sheetErrorId(detail, 'code' in refusal ? refusal.code : undefined, refusal.reason)
  // In English every refusal starts the same way; the detail alone is not a sentence there.
  return { id: `sheet.refused:${id ?? detail}`, line: (t) => id ? t(id, { raw: english('sheet.refused', { detail }) }) : t('sheet.refused', { detail }) }
}

/** An error by its wording or its code, else a general line with the English detail; `fallback` for what is no error. */
export function errorNotice(error: unknown, fallback: PlainKey): SheetNotice {
  if (!(error instanceof Error)) return plain(fallback)
  const raw = boundedSelectionText(error.message), id = sheetErrorId(raw, (error as { code?: unknown }).code)
  return id ? { id, line: (t) => t(id, { raw }) } : { id: `sheet.failed:${raw}`, line: (t) => t('sheet.failed', { detail: raw }) }
}

export function failureNotice(result: Exclude<ControlResult, { snapshot: ControlSnapshot }>): SheetNotice {
  if (result.kind === 'refused') return refusalNotice(result.refusal)
  return plain(result.kind === 'incomplete' ? 'sheet.incomplete' : result.kind === 'stale' ? 'sheet.stale' : 'sheet.canceled')
}
