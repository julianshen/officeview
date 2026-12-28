import { cellText, noticeText, selectionNotice, type SheetNotice } from '../../src/components/xlsx/sheetWords'
import { sheet } from '../../src/i18n/en/sheet'
import { EN, say } from '../../src/i18n/say'
import type { TextSource } from '../../src/i18n/types'
import type { SourceCell } from '../../src/xlsx/view/coordinates'
import type { ProjectedSheetMetrics } from '../../src/xlsx/view/projection'
import { cellPlace, type SelectionNews } from '../../src/xlsx/view/selection'

const t = say(EN, sheet)
/** A notice, or what a change of the selection announces, as an English reader sees it. */
export const inEnglish = (what: SheetNotice | SelectionNews | null | undefined): string =>
  !what ? '' : noticeText('line' in what ? what : selectionNotice(what), t)
export const cellInEnglish = (projection: ProjectedSheetMetrics, at: SourceCell, value?: string): string => cellText(t, cellPlace(projection, at), value)
export const spoken = (source: TextSource, notice: SheetNotice | string | null | undefined): string => noticeText(notice, say(source, sheet))
