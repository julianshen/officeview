/**
 * The paged viewer's offscreen chart layer (spec 6.6): one list per page or slide, in reading order, whose items
 * are `role="img"` elements named by each chart's description (labelled with the page's true chart count; a
 * `role="note"` entry says when some charts are not listed) (the canvas carries the pixels; the same pattern
 * as the sheet viewer's sheetCharts.tsx). With copying disallowed the descriptions are still read aloud, but the
 * layer carries no selectable text.
 */
import { useContext, type ReactElement } from 'react'
import { paged } from '../../i18n/en/paged'
import { TextContext, useText } from '../../i18n/react'
import type { Paintable } from '../../render/paint'
import type { PagedKind } from './PagedStatus'

const HIDDEN = { position: 'absolute', width: 1, height: 1, margin: -1, padding: 0, overflow: 'hidden', clipPath: 'inset(50%)', whiteSpace: 'nowrap', border: 0 } as const

const LIST = { document: 'paged.pageCharts', slides: 'paged.slideCharts', 'sheet-pages': 'paged.sheetCharts' } as const satisfies Record<PagedKind, keyof typeof paged>

export function PageCharts({ pages, kind, selectable }: { pages: readonly Paintable[]; kind: PagedKind; selectable: boolean }): ReactElement | null {
  const t = useText(paged), tag = useContext(TextContext)?.tag
  if (!pages.some(page => page.charts?.length)) return null
  return (
    <div data-testid="officeview-page-charts" style={{ ...HIDDEN, ...(selectable ? {} : { userSelect: 'none', WebkitUserSelect: 'none' }) }}>
      {pages.map((page, index) => page.charts?.length ? (
        <ul key={index} lang={tag} aria-label={t(LIST[kind], { n: index + 1, count: page.chartTotal ?? (page.charts.some(c => !c.notice) ? page.charts.length : undefined) })} data-page={index + 1}>
          {/* A notice (charts not listed, or descriptions refused) is a note, never presented as a chart. Both are written in English. */}
          {page.charts.map((chart, i) => <li key={i} lang={tag && 'en'} role={chart.notice ? 'note' : 'img'} aria-label={chart.description}>{selectable ? chart.description : null}</li>)}
        </ul>
      ) : null)}
    </div>
  )
}
