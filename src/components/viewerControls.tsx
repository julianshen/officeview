/**
 * Viewer chrome shared by the page viewer and the interactive sheet viewport:
 * the Ctrl/Cmd+F search bar and the zoom control cluster.
 */
import { useContext, type ReactElement } from 'react'
import { ChevronDown, ChevronUp, Minus, Plus } from 'lucide-react'
import type { ChartFacts } from '../charts/describe'
import { registerChartReasons } from '../drawing/drawnText'
import { chartReasonId } from '../i18n/chartReasons'
import { controls } from '../i18n/en/controls'
import { TextContext, useText } from '../i18n/react'
import { say } from '../i18n/say'
import type { TextSource } from '../i18n/types'
import { Icon } from './Icon'
import { Tick } from './motion/presets'
import { buttonCls, iconButtonCls, inputBaseCls, inputCls } from './ui/kit'

/** The floating zoom pill: one surface holding ghost controls (§6.8: every control declares its own colour,
 * background, padding and border utilities). */
const ZOOM_BUTTON = iconButtonCls.replace('ov:size-(--ov-control-height)', 'ov:w-9 ov:h-9')
/** The readout is wider than a glyph: room for "400%". */
const ZOOM_READOUT = `${buttonCls('ghost', 'sm').replace('ov:h-(--ov-control-height) ov:px-2', 'ov:w-11 ov:h-9 ov:px-0')} ov:tabular-nums`
/** The floating pill's border box and its distance from the pane's right and bottom edges (CSS px): the sizes the classes
 * below lay out, for the grid to keep the active cell clear of it. */
export const ZOOM_PILL = { width: 124, height: 40, margin: 12 } as const

export function SearchBar({
  inputRef,
  query,
  onQuery,
  count,
  active,
  indexing,
  onPrev,
  onNext,
  countLabel,
  note,
  failure,
  variant = 'floating',
}: {
  inputRef: React.RefObject<HTMLInputElement | null>
  query: string
  onQuery: (q: string) => void
  count: number
  active: number
  indexing: boolean
  onPrev: () => void
  onNext: () => void
  /** Shown instead of `count`, e.g. a lower bound "200+" while results are partial. */
  countLabel?: string
  /** Qualifier appended in parentheses (unavailable values, incomplete sheets). */
  note?: string
  /** A failed search has no final match count. */
  failure?: string
  /** 'floating' overlays the viewer (sheet viewer); 'inline' sits in a toolbar. */
  variant?: 'floating' | 'inline'
}): ReactElement {
  const t = useText(controls), tag = useContext(TextContext)?.tag
  const status = indexing ? t('controls.indexing') : failure ?? (count === 0 ? (query ? t('controls.noMatches', { note }) : '') : t('controls.matchOf', { n: active + 1, total: countLabel ?? count, note }))
  const inline = variant === 'inline'
  // Both variants: the kit's field and ghost icon buttons (floating over the remote view, inline in a toolbar).
  const arrow = `${iconButtonCls} ov:shrink-0`
  const input = (
    <input
      ref={inputRef}
      type="search"
      value={query}
      placeholder={t('controls.searchHint')}
      aria-label={t('controls.search')}
      onChange={(e) => onQuery(e.target.value)}
      onKeyDown={(e) => {
        if (e.key === 'Enter') { e.preventDefault(); if (e.shiftKey) onPrev(); else onNext() }
        else if (e.key === 'Escape') { e.preventDefault(); onQuery('') }
      }}
      className={inline
        ? inputCls
        : `${inputBaseCls} ov:w-37 ov:min-w-0 ov:shrink ov:basis-24 ov:grow ov:max-w-37`}
    />
  )
  return (
    <div
      lang={tag}
      data-testid="officeview-search"
      data-officeview-chrome=""
      data-variant={variant}
      // floating: never wider than the viewer, the input shrinks and
      // status/buttons wrap; inline: one row that shrinks inside the toolbar
      className={inline
        ? 'ov:flex ov:flex-nowrap ov:items-center ov:gap-1 ov:min-w-0 ov:shrink ov:p-0 ov:text-text ov:bg-transparent ov:border-0'
        : `ov:absolute ov:top-[calc(env(safe-area-inset-top)+8px)] ov:right-3 ov:z-6 ov:max-w-[calc(100%-24px)] ov:box-border ov:flex ov:flex-wrap ov:justify-end ov:items-center ov:gap-1.5 ov:p-1.5 ov:text-text ov:rounded-panel ov:border ov:border-border ov:bg-surface ov:shadow-popover`}
    >
      {/* inline: 180 px, shrinking to 120 px before anything else gives way. */}
      {inline ? <div className="ov:basis-45 ov:min-w-30 ov:shrink-[1000]">{input}</div> : input}
      <span
        data-testid="officeview-search-status"
        // inline: no room is held while there is no status to show; the input (shrink 1000) gives way first, down to
        // its floor, and only a row too narrow even then truncates the status
        className={`ov:text-sm ov:text-muted ov:text-center ${inline ? 'ov:empty:hidden ov:min-w-0 ov:shrink ov:truncate' : 'ov:min-w-16'}`}
      >
        {status}
      </span>
      <button type="button" onClick={onPrev} disabled={count === 0} aria-label={t('controls.prevMatch')} className={arrow}><Icon icon={ChevronUp} name="chevron-up" /></button>
      <button type="button" onClick={onNext} disabled={count === 0} aria-label={t('controls.nextMatch')} className={arrow}><Icon icon={ChevronDown} name="chevron-down" /></button>
    </div>
  )
}

export function ZoomControls({
  zoom,
  onIn,
  onOut,
  onReset,
  atFit,
}: {
  zoom: number
  onIn: () => void
  onOut: () => void
  onReset: () => void
  atFit: boolean
}): ReactElement {
  const t = useText(controls), said = useContext(TextContext)
  return (
    <div
      role="group"
      lang={said?.tag}
      aria-label={t('controls.zoom')}
      data-testid="officeview-zoom-controls"
      data-officeview-chrome=""
      data-officeview-ui="zoom-pill"
      className="ov:absolute ov:right-3 ov:bottom-[calc(env(safe-area-inset-bottom)+12px)] ov:z-5 ov:flex ov:items-center ov:gap-0.5 ov:p-px ov:rounded-control ov:border ov:border-border ov:bg-surface ov:shadow-popover"
    >
      <button type="button" onClick={onOut} aria-label={t('controls.zoomOut')} disabled={atFit} className={ZOOM_BUTTON}><Icon icon={Minus} name="minus" size={16} /></button>
      <button
        type="button"
        onClick={onReset}
        aria-label={t('controls.zoomReset')}
        className={ZOOM_READOUT}
      >
        <Tick k={Math.round(zoom * 100)}>{said?.f.percent(zoom)}</Tick>
      </button>
      <button type="button" onClick={onIn} aria-label={t('controls.zoomIn')} className={ZOOM_BUTTON}><Icon icon={Plus} name="plus" size={16} /></button>
    </div>
  )
}

const CHART_TYPES = {
  bar: 'controls.chartBar', col: 'controls.chartCol', line: 'controls.chartLine', area: 'controls.chartArea', pie: 'controls.chartPie', doughnut: 'controls.chartDoughnut',
  ofPie: 'controls.chartOfPie', scatter: 'controls.chartScatter', bubble: 'controls.chartBubble', radar: 'controls.chartRadar', stock: 'controls.chartStock', contour: 'controls.chartContour',
  waterfall: 'controls.chartWaterfall', histogram: 'controls.chartHistogram', pareto: 'controls.chartPareto', boxWhisker: 'controls.chartBoxWhisker', funnel: 'controls.chartFunnel',
  treemap: 'controls.chartTreemap', sunburst: 'controls.chartSunburst',
  stackedbar: 'controls.chartStackedBar', stackedcol: 'controls.chartStackedCol', stackedline: 'controls.chartStackedLine', stackedarea: 'controls.chartStackedArea',
  percentbar: 'controls.chartPercentBar', percentcol: 'controls.chartPercentCol', percentline: 'controls.chartPercentLine', percentarea: 'controls.chartPercentArea',
} as const
/** The longest description, as in English. */
const CHART_TEXT_LIMIT = 1024
const clip = (text: string) => text.length > CHART_TEXT_LIMIT ? `${text.slice(0, CHART_TEXT_LIMIT - 1)}…` : text

/** For `i18n/load`, which words the painted card: it takes the rules from here so that they are no file of their own. */
registerChartReasons(chartReasonId)
/** Why a chart is a placeholder, from the engine's English reason. */
export function chartReason(source: TextSource | undefined, reason: string): string {
  const t = say(source, controls), id = chartReasonId(reason)
  return id ? t(id, { raw: reason }) : t('controls.chartWhyOther', { detail: reason })
}

/** The description of a chart. In English it is the engine's own `chartDescription`. */
export function chartText(source: TextSource | undefined, facts: ChartFacts): string {
  if (!source) return ''
  const t = say(source, controls), { title, series, seriesCount } = facts
  if (!facts.type) return clip(t('controls.chartCard', { title, reason: chartReason(source, facts.reason!) }))
  // Ten digits, like a cell. Numbers too long to read out are written as 1e+21 in every language.
  const num = (value: number) => {
    const n = Number(value.toPrecision(10)) + 0, size = Math.abs(n)
    return size && (size >= 1e21 || size < 1e-6) ? String(n) : source.f.num(n, { maximumSignificantDigits: 10 })
  }
  const types = CHART_TYPES as Partial<Record<string, (typeof CHART_TYPES)[keyof typeof CHART_TYPES]>>
  const type = t(types[`${facts.stacked ?? ''}${facts.type}`] ?? types[facts.type] ?? 'controls.chartOther')
  const parts = [t('controls.chartHead', { title, type, n: seriesCount })]
  if (facts.categoryCount) parts.push(t('controls.chartCategories', { n: facts.categoryCount, names: facts.categories }))
  for (const { name, values, min, max } of series) {
    parts.push(!values ? t('controls.chartRange', { name, min: num(min!), max: num(max!) }) : values.length ? t('controls.chartValues', { name, values: values.map(num) }) : t('controls.chartNoData', { name }))
  }
  if (seriesCount > series.length) parts.push(t('controls.chartMoreSeries', { n: seriesCount - series.length }))
  return clip(t(facts.truncated ? 'controls.chartAllCut' : 'controls.chartAll', { parts }))
}
