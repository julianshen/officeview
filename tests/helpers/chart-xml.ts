/** Chart XML builders and paint probes shared by the chart axis tests. */
import { createCanvas } from 'canvas'
import { layoutChart } from '../../src/charts/layout'
import { parseXmlOrdered } from '../../src/core/xml'
import { parseXlsxChart } from '../../src/charts'
import type { ChartModel } from '../../src/charts/model'

export const C = 'http://schemas.openxmlformats.org/drawingml/2006/chart'
export const A = 'http://schemas.openxmlformats.org/drawingml/2006/main'
export const space = (plot: string) => `<c:chartSpace xmlns:c="${C}" xmlns:a="${A}"><c:chart><c:autoTitleDeleted val="1"/><c:plotArea>${plot}</c:plotArea></c:chart></c:chartSpace>`
export const lit = (values: number[]) => `<c:numLit><c:ptCount val="${values.length}"/>${values.map((v, i) => `<c:pt idx="${i}"><c:v>${v}</c:v></c:pt>`).join('')}</c:numLit>`
export const cats = (n: number) => `<c:cat><c:strLit><c:ptCount val="${n}"/>${Array.from({ length: n }, (_, i) => `<c:pt idx="${i}"><c:v>C${i + 1}</c:v></c:pt>`).join('')}</c:strLit></c:cat>`
export const color = (c: string) => `<c:spPr><a:solidFill><a:srgbClr val="${c}"/></a:solidFill><a:ln><a:solidFill><a:srgbClr val="${c}"/></a:solidFill></a:ln></c:spPr>`
export const ser = (i: number, values: number[], c = 'FF0000') => `<c:ser><c:idx val="${i}"/><c:order val="${i}"/>${color(c)}${cats(values.length)}<c:val>${lit(values)}</c:val></c:ser>`
export const xy = (i: number, xs: number[], ys: number[]) => `<c:ser><c:idx val="${i}"/><c:order val="${i}"/><c:xVal>${lit(xs)}</c:xVal><c:yVal>${lit(ys)}</c:yVal></c:ser>`
export const catAx = (id: string, cross: string, extra = '') => `<c:catAx><c:axId val="${id}"/>${extra}<c:crossAx val="${cross}"/></c:catAx>`
export const valAx = (id: string, cross: string, extra = '') => `<c:valAx><c:axId val="${id}"/>${extra}<c:crossAx val="${cross}"/></c:valAx>`
export const bar = (series: string, ids = ['1', '2'], dir = 'col', grouping = 'clustered') => `<c:barChart><c:barDir val="${dir}"/><c:grouping val="${grouping}"/>${series}${ids.map(id => `<c:axId val="${id}"/>`).join('')}</c:barChart>`
export const line = (series: string, ids = ['1', '2']) => `<c:lineChart><c:grouping val="standard"/>${series}${ids.map(id => `<c:axId val="${id}"/>`).join('')}</c:lineChart>`
export const parse = (plot: string): ChartModel => parseXlsxChart(parseXmlOrdered(space(plot)), undefined)!
/** Excel's secondary-axis shape: catAx 1 <-> valAx 2 (l); deleted catAx 3 <-> valAx 4 (r, crosses max). */

/** A context that records every call (and still draws). */
export function recorder(w = 800, h = 500) {
  const canvas = createCanvas(w, h), target = canvas.getContext('2d')
  const calls: Array<[string, unknown[]]> = []
  const ctx = new Proxy(target, {
    get(t, p) { const v = Reflect.get(t, p); return typeof v === 'function' ? (...args: unknown[]) => { calls.push([String(p), args]); return v.apply(t, args) } : v },
    set(t, p, v) { return Reflect.set(t, p, v) },
  }) as unknown as CanvasRenderingContext2D
  return { ctx, calls, texts: () => calls.filter(([name]) => name === 'fillText').map(([, args]) => String(args[0])), of: (name: string) => calls.filter(([n]) => n === name).map(([, args]) => args as number[]) }
}

export function retained(model: ChartModel, context: Parameters<typeof layoutChart>[6], w = 800, h = 500): number {
  return layoutChart(model, w, h, 1, 0, { width: () => { throw new Error("Expected cached placement") }, lineHeight: () => 14 }, context).retainedBytes
}
