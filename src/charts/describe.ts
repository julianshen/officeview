/**
 * Accessible chart descriptions (spec 6.6). Each one is bounded and names the chart type, title, series names and
 * value range; a placeholder card says `placeholder: <reason>`. It is shared by the engine, the sheet viewer and
 * the paged viewer's per-page chart list (through the paintables metadata). Never imported eagerly.
 */
import type { ChartModel } from './model'

export function formatNumber(value: number, percent = false): string {
  if (percent) return `${Number((value * 100).toPrecision(6))}%`
  const rounded = Number(value.toPrecision(10))
  const [int, frac] = String(Math.abs(rounded)).split('.')
  if (int.includes('e')) return String(rounded)
  const grouped = int.replace(/\B(?=(\d{3})+(?!\d))/g, ',')
  return `${rounded < 0 ? '-' : ''}${grouped}${frac ? '.' + frac : ''}`
}

/** The longest description (characters); longer text is cut with an ellipsis. */
export const CHART_DESCRIPTION_LIMIT = 1024
/** The longest title or series name kept in a description. */
const NAME_LIMIT = 120
const TYPE_NAMES: Record<string, string> = {
  bar: 'Bar chart', col: 'Column chart', line: 'Line chart', area: 'Area chart', pie: 'Pie chart', doughnut: 'Doughnut chart',
  ofPie: 'Pie of pie chart', scatter: 'Scatter chart', bubble: 'Bubble chart', radar: 'Radar chart', stock: 'Stock chart', contour: 'Surface chart',
  waterfall: 'Waterfall chart', histogram: 'Histogram chart', pareto: 'Pareto chart', boxWhisker: 'Box & whisker chart', funnel: 'Funnel chart',
  treemap: 'Treemap chart', sunburst: 'Sunburst chart',
}
const clip = (text: string, limit: number) => text.length > limit ? `${text.slice(0, limit - 1)}…` : text

/** What a description is made of, bounded: at most 8 series, 12 categories, 12 values of a series, and cut names. */
export interface ChartFacts {
  /** The key of the type's name: a family, `bar` for bars that lie down, `col` for columns. Absent for a card. */
  type?: string
  stacked?: 'stacked' | 'percent'
  title?: string
  /** Why a card is shown, as the engine words it. */
  reason?: string
  /** `values` when there are no more than 12, else the range. */
  series: readonly { name: string; values?: readonly number[]; min?: number; max?: number }[]
  seriesCount: number
  /** Empty over 12 categories. */
  categories: readonly string[]
  categoryCount: number
  truncated: boolean
}
const SERIES_LIMIT = 8, LIST_LIMIT = 12
/** The most memory one `ChartFacts` holds. */
export const CHART_FACTS_BYTES = 256 + 2 * (NAME_LIMIT + CHART_DESCRIPTION_LIMIT) + SERIES_LIMIT * (96 + 2 * NAME_LIMIT + 8 * LIST_LIMIT) + LIST_LIMIT * (16 + 2 * NAME_LIMIT)
export const chartFactsBytes = (facts: ChartFacts): number => 256 + 2 * ((facts.title?.length ?? 0) + (facts.reason?.length ?? 0))
  + facts.series.reduce((n, s) => n + 96 + 2 * s.name.length + 8 * (s.values?.length ?? 0), 0) + facts.categories.reduce((n, c) => n + 16 + 2 * c.length, 0)

const mainGroup = (model: ChartModel) => model.groups.find(g => g.family === 'stock') ?? model.groups[0]
function chartType(model: ChartModel): string | undefined {
  if (model.unsupported) return undefined
  const group = mainGroup(model)
  // A histogram or Pareto is drawn as plain column (and line) groups after stage 1; it keeps its own name.
  return group && (model.derivedFamily ?? (group.family === 'bar' && group.barDir !== 'bar' ? 'col' : group.family))
}

/** The chart's type name ("Column chart"), or undefined for a card. */
export function chartTypeName(model: ChartModel): string | undefined {
  const type = chartType(model)
  return type && (TYPE_NAMES[type] ?? 'Chart')
}

export function chartFacts(model: ChartModel): ChartFacts {
  const type = chartType(model), title = model.title ? { title: clip(model.title, NAME_LIMIT) } : {}
  if (!type) return { ...title, reason: clip(model.unsupported ?? 'This chart has no data to draw', CHART_DESCRIPTION_LIMIT), series: [], seriesCount: 0, categories: [], categoryCount: 0, truncated: false }
  const { grouping } = mainGroup(model)
  // The first 8 series are read in place; the rest are only counted (no copy of the series list).
  let seriesCount = 0
  const series: Array<ChartFacts['series'][number]> = []
  for (const g of model.groups) for (const s of g.series) {
    if (seriesCount++ >= SERIES_LIMIT) continue
    // Read from the compact storage (state 1: a value): the first 12 values, else the range.
    const first: number[] = []
    let n = 0, min = Infinity, max = -Infinity
    const values = s.values
    for (let i = 0; i < (values?.length ?? 0); i++) if (values.states[i] === 1) { const v = values.values[i]; if (n++ < LIST_LIMIT) first.push(v); min = Math.min(min, v); max = Math.max(max, v) }
    series.push({ name: clip(s.name, NAME_LIMIT), ...(n <= LIST_LIMIT ? { values: first } : { min, max }) })
  }
  const categoryCount = model.categories.length
  return {
    type, ...title, ...(grouping === 'stacked' ? { stacked: 'stacked' as const } : grouping === 'percentStacked' ? { stacked: 'percent' as const } : {}),
    series, seriesCount, categories: categoryCount <= LIST_LIMIT ? model.categories.map(c => clip(c, NAME_LIMIT)) : [], categoryCount, truncated: !!model.truncated,
  }
}

/** Accessible description of a chart (also used for the placeholder card), in English. */
export const chartDescription = (model: ChartModel): string => describeFacts(chartFacts(model))
/** The English of `chartText`, which the interface cannot lend to the engine: a shared text file would load with every page. */
export function describeFacts(facts: ChartFacts): string {
  const name = facts.title ? `Chart: ${facts.title}.` : 'Chart.'
  if (!facts.type) return clip(`${name} placeholder: ${facts.reason}.`, CHART_DESCRIPTION_LIMIT)
  const kind = TYPE_NAMES[facts.type] ?? 'Chart'
  const parts = [`${name} ${facts.stacked ? `${facts.stacked === 'percent' ? '100% ' : ''}stacked ${kind.toLowerCase()}` : kind}, ${facts.seriesCount} series`]
  if (facts.categoryCount) parts.push(`${facts.categoryCount} categories${facts.categories.length ? ` (${facts.categories.join(', ')})` : ''}`)
  for (const s of facts.series) parts.push(`${s.name}: ${!s.values ? `${formatNumber(s.min!)} to ${formatNumber(s.max!)}` : s.values.length ? s.values.map(v => formatNumber(v)).join(', ') : 'no data'}`)
  if (facts.seriesCount > facts.series.length) parts.push(`${facts.seriesCount - facts.series.length} more series`)
  return clip(parts.join('; ') + (facts.truncated ? '; data truncated.' : '.'), CHART_DESCRIPTION_LIMIT)
}
