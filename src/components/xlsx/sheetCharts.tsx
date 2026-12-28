/** Accessible names and notices for a sheet's charts (the canvas carries the pixels). */
import { useContext, type ReactElement } from 'react'
import type { XlsxDrawing } from '../../xlsx/types'
import type { XlsxChartModel } from '../../xlsx/chartModel'
import { chartFacts } from '../../charts/describe'
import { sheet } from '../../i18n/en/sheet'
import { TextContext } from '../../i18n/react'
import { say } from '../../i18n/say'
import type { TextSource } from '../../i18n/types'
import { chartReason, chartText } from '../viewerControls'

/** Charts of a drawing tree, in drawing order (bounded by the drawing node budget). */
export function sheetCharts(drawings: readonly XlsxDrawing[] | undefined, out: XlsxChartModel[] = []): XlsxChartModel[] {
  for (const node of drawings ?? []) {
    if (node.content?.kind === 'xlsxChart') out.push(node.content.chart)
    if (node.children?.length) sheetCharts(node.children, out)
  }
  return out
}

/** One notice per chart shown as a placeholder card. */
export function chartNotices(source: TextSource | undefined, charts: readonly XlsxChartModel[]): string[] {
  const t = say(source, sheet)
  return charts.flatMap(({ title, unsupported }) => unsupported ? [t('sheet.chartNotice', { title, reason: chartReason(source, unsupported) })] : [])
}

const HIDDEN = { position: 'absolute', width: 1, height: 1, margin: -1, padding: 0, overflow: 'hidden', clipPath: 'inset(50%)', whiteSpace: 'nowrap', border: 0 } as const

/** A screen-reader list describing every chart on the active sheet. */
export function SheetChartDescriptions({ charts }: { charts: readonly XlsxChartModel[] }): ReactElement | null {
  const source = useContext(TextContext)
  if (!charts.length) return null
  return (
    <ul lang={source?.tag} aria-label={say(source, sheet)('sheet.charts', { n: charts.length })} data-testid="officeview-sheet-charts" style={HIDDEN}>
      {charts.map((chart, index) => <li key={index} role="img" aria-label={chartText(source, chartFacts(chart))} />)}
    </ul>
  )
}
