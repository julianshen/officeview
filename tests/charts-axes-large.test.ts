// @vitest-environment node
/**
 * The 64-series x 4,096-point construction bound (A1a fix round 2, R1), in a file of its own: parsing its three
 * ~20 MB chart parts leaves a heap whose full collection takes seconds, and a test sharing the process inherits that pause.
 */
import { describe, expect, it } from 'vitest'
import { axisGraphBound } from '../src/charts/axes'
import { layoutBound, releaseWorkspaceLayouts } from '../src/charts/layout'
import { documentChartContext } from '../src/charts/context'
import { paintXlsxChart } from '../src/charts'
import { createChartWorkspace } from '../src/charts/workspace'
import type { ChartModel } from '../src/charts/model'
import { catAx, parse, recorder, retained, ser, valAx, xy } from './helpers/chart-xml'

describe('A1a fix round 2: measured construction at the series and point limits', () => {
  /** Paints while recording every per-slot array the construction allocates (length >= `slots`). */
  function measured(model: ChartModel, slots: number, paint: () => void): number {
    let bytes = 0
    const note = (length: number) => { if (length >= slots) bytes += length * 8 }
    const g = globalThis as unknown as Record<string, unknown>
    const F64 = Float64Array, Arr = Array, from = Array.from, slice = Array.prototype.slice
    class SpyF64 extends F64 { constructor(...args: unknown[]) { super(...(args as unknown as [number])); note(this.length) } }
    class SpyArray extends Arr<unknown> { constructor(...args: unknown[]) { super(...(args as unknown as [number])); note(this.length) } }
    g.Float64Array = SpyF64; g.Array = SpyArray
    Array.from = function (this: unknown, ...args: Parameters<typeof Array.from>) { const out = (from as (...a: unknown[]) => unknown[]).apply(Arr, args); note(out.length); return out } as typeof Array.from
    Array.prototype.slice = function (this: unknown[], start?: number, end?: number) { const out = slice.call(this, start, end); note(out.length); return out }
    try { paint() } finally { g.Float64Array = F64; g.Array = Arr; Array.from = from; Array.prototype.slice = slice }
    void model
    return bytes
  }
  const many = (family: 'line' | 'area' | 'scatter', grouping = 'standard') => {
    const values = Array.from({ length: 4096 }, (_, i) => (i * 7) % 13)
    const series = Array.from({ length: 64 }, (_, k) => family === 'scatter' ? xy(k, values.map((_, i) => i), values) : ser(k, values))
    const group = family === 'scatter' ? `<c:scatterChart><c:scatterStyle val="lineMarker"/>${series.join('')}<c:axId val="10"/><c:axId val="20"/></c:scatterChart>` + valAx('10', '20', '<c:axPos val="b"/>') + valAx('20', '10', '<c:axPos val="l"/>')
      : `<c:${family}Chart><c:grouping val="${grouping}"/>${series.join('')}<c:axId val="1"/><c:axId val="2"/></c:${family}Chart>` + catAx('1', '2') + valAx('2', '1')
    return parse(group)
  }

  it('R1: 64 series x 4,096 points: the measured construction stays within the admitted bound, which does not scale with series', () => {
    const models = [many('area', 'stacked'), many('line'), many('scatter')]
    for (const model of models) {
      const bound = axisGraphBound(model, 4096)
      const bytes = measured(model, 4096, () => { const r = recorder(400, 300); paintXlsxChart(model, r.ctx, 400, 300) })
      // Stacked areas keep the stack sums and the three streamed buffers: per-slot arrays exist, and stay bounded.
      if (model === models[0]) expect(bytes).toBeGreaterThanOrEqual(6 * 4096 * 8)
      expect(bytes).toBeLessThanOrEqual(bound)
    }
    {
      const model = models[0], bound = layoutBound(model)
      // A parent with exactly the bound admits the paint; one byte less refuses it with the card.
      for (const [room, native] of [[bound, true], [bound - 1, false]] as const) {
        let held = 0
        const workspace = createChartWorkspace('desktop', { reserve: b => { if (held + b > room) return false; held += b; return true }, release: (_t, b) => { held -= b } })
        const context = documentChartContext('desktop', undefined, undefined)
        const r = recorder(400, 300)
        paintXlsxChart(model, r.ctx, 400, 300, undefined, { ...context, workspace })
        expect(r.texts().join(' ').includes('memory')).toBe(!native)
        expect(held).toBe(native ? retained(model, { ...context, workspace }, 400, 300) : 0)
        releaseWorkspaceLayouts(workspace)
        expect(held).toBe(0)
      }
    }
  }, 120_000)

})
