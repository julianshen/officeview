import type { controls } from './en/controls'

type ReasonId = Extract<keyof typeof controls, `controls.chartWhy${string}`>

/** Why a chart is a placeholder card, by the engine's English wording. The card itself stays in English. */
const RULES: readonly (readonly [RegExp, ReasonId])[] = [
  [/^This chart (type|format) is not supported|^ChartEx charts are not|uses XML the viewer/, 'controls.chartWhyType'],
  [/^3-D surface/, 'controls.chartWhySurface'],
  [/^Region map/, 'controls.chartWhyMap'],
  [/^Combination /, 'controls.chartWhyCombined'],
  [/^Funnel and waterfall/, 'controls.chartWhySeveral'],
  [/^Automatic histogram/, 'controls.chartWhyBins'],
  [/^This chart has no data/, 'controls.chartWhyEmpty'],
  [/^This chart's data is not available/, 'controls.chartWhyData'],
  [/^This chart's values are out of range/, 'controls.chartWhyRange'],
  [/^This chart's axes cannot be placed/, 'controls.chartWhyAxes'],
  [/^This chart could not be |^Chart data could not be read$|^invalid binning/, 'controls.chartWhyRead'],
  [/too many data points|too large to display|larger than the viewer reads|more cells than the viewer reads/, 'controls.chartWhyLarge'],
  [/^This chart needs more (worker )?memory/, 'controls.chartWhyMemory'],
  [/^Reading the chart data was cancelled/, 'controls.chartWhyStopped'],
]
export const chartReasonId = (reason: string): ReasonId | undefined => RULES.find(([pattern]) => pattern.test(reason))?.[1]
