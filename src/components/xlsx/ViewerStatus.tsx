import { useContext, useEffect, useRef, useState, type CSSProperties, type ReactElement } from 'react'
import type { CellRead, Completeness, SourceStore } from '../../xlsx/view/contracts'
import { cellId, formatA1, MAX_ROWS, type SourceCell } from '../../xlsx/view/coordinates'
import type { HiddenTargetReason } from '../../xlsx/view/scrollWindow'
import { boundedSelectionText } from '../../xlsx/view/selection'
import { sheet } from '../../i18n/en/sheet'
import { TextContext, useText } from '../../i18n/react'
import type { T } from '../../i18n/types'
import { fade, Tick } from '../motion/presets'

export interface HiddenCellInspection {
  target: SourceCell
  hiddenReason: HiddenTargetReason
  source: Pick<SourceStore, 'stamp' | 'readCell'>
}
export interface ViewerStatusProps {
  records: { visible: number; total: number; completeness?: Completeness }
  announcement?: string
  /** The announcement may take more rows instead of ending in an ellipsis: a refusal or a failure says what to do. */
  wrap?: boolean
  /** Warnings from their source (resource budgets, truncated results): they lead the line with errors and notices. */
  warnings?: readonly string[]
  inspection?: HiddenCellInspection
  countMode?: 'records' | 'body'
  /** `errors` (and an `error` report's message) lead the line, before the counts, and let it wrap (ruling S5-C4). */
  loadReport?: { status: 'ready'; notices?: readonly string[]; errors?: readonly string[] } | { status: 'error'; message: string }
  /** Placement/appearance of the visible status line (GridSemantics). */
  style?: CSSProperties
  /** The status run fades in when this changes (the active sheet). */
  motionKey?: string
}
function inspectionText(t: T<typeof sheet>, read: CellRead | null): string {
  if (!read || read.kind === 'unknown') return t('sheet.cellLoading')
  if (read.kind === 'blank') return t('sheet.cellBlank')
  if (read.kind === 'error') return t(read.retryable ? 'sheet.cellRetry' : 'sheet.cellFailed', { code: read.code })
  const formula = read.cell.formula && boundedSelectionText(read.cell.formula)
  if (read.kind === 'unavailable') return formula ? t('sheet.cellNoValueFormula', { formula }) : t('sheet.cellNoValue')
  const value = boundedSelectionText(String(read.cell.value ?? ''))
  return formula ? t('sheet.cellFormula', { value, formula }) : t('sheet.cellValue', { value })
}
function countsText(t: T<typeof sheet>, valid: boolean, records: ViewerStatusProps['records'], mode: ViewerStatusProps['countMode']): string {
  if (!valid) return t('sheet.noCounts')
  const { completeness } = records, args = { n: records.visible, total: records.total }
  const counts = t(mode !== 'body' ? 'sheet.records' : completeness === 'complete' ? 'sheet.body' : 'sheet.bodyPartial', args)
  return completeness === 'loading' ? t('sheet.countsLoading', { counts }) : completeness === 'incomplete' ? t('sheet.countsIncomplete', { counts }) : counts
}
export function ViewerStatus({ records, announcement, wrap, warnings = [], inspection, countMode, loadReport, style, motionKey = '' }: ViewerStatusProps): ReactElement {
  const t = useText(sheet), tag = useContext(TextContext)?.tag
  const validCounts = Number.isSafeInteger(records?.total) && records.total >= 0 && records.total <= MAX_ROWS && Number.isSafeInteger(records.visible) && records.visible >= 0 && records.visible <= records.total
  const source = inspection?.source, row = inspection?.target.row, col = inspection?.target.col
  const owner = source?.stamp
  const sourceRef = useRef(source)
  sourceRef.current = source
  const key = inspection ? JSON.stringify([owner?.docId, owner?.sheetId, owner?.valueGen, row, col]) : ''
  const [snapshot, setSnapshot] = useState<{ key: string; read: CellRead } | null>(null)
  useEffect(() => {
    const port = sourceRef.current
    if (!port || row === undefined || col === undefined) return
    const controller = new AbortController(), stamp = { ...port.stamp }, target = { row, col }
    let alive = true
    void Promise.resolve().then(() => alive && !controller.signal.aborted ? port.readCell(target, { stamp, signal: controller.signal }) : null).then(read => {
      if (!read || !alive || controller.signal.aborted) return
      const current = sourceRef.current?.stamp
      if (!current || current.docId !== stamp.docId || current.sheetId !== stamp.sheetId || current.valueGen !== stamp.valueGen) {
        read = { kind: 'error', code: 'stale-source', retryable: true }
      } else if ((read.kind === 'cell' || read.kind === 'unavailable') && (read.cell.row !== row || read.cell.col !== col || read.cell.id !== cellId(row, col))) {
        read = { kind: 'error', code: 'page-error', retryable: false }
      }
      setSnapshot({ key, read })
    }).catch(() => { if (alive && !controller.signal.aborted) setSnapshot({ key, read: { kind: 'error', code: 'page-error', retryable: true } }) })
    return () => { alive = false; controller.abort() }
  }, [key])
  const counts = countsText(t, validCounts, records, countMode)
  // Errors, warnings and load notices lead the line, before the counts, so a narrow line still shows them; the counts
  // and the transient announcements (selection, copy) follow.
  const lead = [
    ...(loadReport?.status === 'error' ? [loadReport.message] : loadReport?.errors ?? []),
    ...warnings.filter(Boolean),
    ...(loadReport?.status === 'error' ? [] : loadReport?.notices ?? []),
  ]
  // One text run: a visible status line whose parts change must not move later parts (layout shift).
  const text = [
    ...lead.map(message => `${message} — `),
    counts,
    announcement ? ` — ${announcement}` : '',
    inspection ? ` — ${t(inspection.hiddenReason === 'filter-hidden' ? 'sheet.inspectFilter' : 'sheet.inspectAuthor', { cell: formatA1(inspection.target) })} ${inspectionText(t, snapshot?.key === key ? snapshot.read : null)}` : '',
  ].join('')
  // With an error, a warning or a notice that may wrap, the fixed one-line row becomes its minimum, and the text wraps instead of ending
  // in an ellipsis.
  const lineStyle = style && (lead.length || (wrap && announcement)) ? { ...style, height: 'auto', minHeight: style.height, whiteSpace: 'normal', overflow: 'visible', textOverflow: 'clip' } satisfies CSSProperties : style
  return <div role="status" aria-live="polite" aria-atomic="true" data-officeview-ui="viewer-status" lang={tag} className="ov:bg-chrome ov:border-t ov:border-border ov:text-muted ov:text-sm ov:px-3 ov:py-0" style={lineStyle} title={style ? text : undefined}>
    {/* The live region stays; the inline run inside it is keyed (opacity only, so the ellipsis still applies). */}
    <Tick k={motionKey} v={fade} className="">{text}</Tick>
  </div>
}
