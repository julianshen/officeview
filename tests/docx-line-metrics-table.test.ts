// @vitest-environment node
import { describe, expect, it } from 'vitest'
import type { MeasureFn } from '../src/docx/layout'
import { FONT_LINE_METRICS, lineMetrics, singleLineHeightPx } from '../src/docx/line-metrics'

const s = (fontFamily: string, fontSizePt = 12) => ({ fontFamily, fontSizePt, bold: false, italic: false })

describe('font line metrics', () => {
  it('Times New Roman 12 pt from hhea (2048 upm, 1825/443/87)', () => {
    const m = lineMetrics(s('Times New Roman'))
    expect(m.ascent).toBeCloseTo(1825 / 2048 * 16, 4)
    expect(m.descent).toBeCloseTo(443 / 2048 * 16, 4)
    expect(m.gap).toBeCloseTo(87 / 2048 * 16, 4)
  })

  it('Calibri single line is 1.2207 × size', () => {
    expect(singleLineHeightPx(s('Calibri', 11))).toBeCloseTo(2500 / 2048 * 11 * 4 / 3, 3)
  })

  it('case and spaces do not matter', () => {
    expect(lineMetrics(s(' times new ROMAN '))).toEqual(lineMetrics(s('Times New Roman')))
  })

  it('a localised CJK name resolves like its English name', () => {
    expect(FONT_LINE_METRICS['pmingliu']).toBeDefined()
    expect(lineMetrics(s('新細明體'))).toEqual(lineMetrics(s('PMingLiU')))
  })

  it('unknown font, canvas font box: that box, no gap', () => {
    const measure = Object.assign(() => 0, { fontBox: () => ({ ascent: 11, descent: 3 }) }) as MeasureFn
    expect(lineMetrics(s('NoSuchFont'), measure)).toEqual({ ascent: 11, descent: 3, gap: 0 })
  })

  it("unknown or empty font, no canvas box: today's 1.35 split", () => {
    const measure = Object.assign(() => 0, { fontBox: () => undefined }) as MeasureFn
    for (const f of ['NoSuchFont', '']) {
      for (const m of [lineMetrics(s(f)), lineMetrics(s(f), measure)]) {
        expect(m.ascent).toBeCloseTo(12 * 1.08, 9)
        expect(m.descent).toBeCloseTo(12 * 0.72, 9)
        expect(m.gap).toBe(0)
      }
    }
  })

  it('every table entry is a sane font', () => {
    expect(Object.keys(FONT_LINE_METRICS).length).toBeGreaterThan(28)
    for (const m of Object.values(FONT_LINE_METRICS)) {
      const r = (m.ascender + m.descender + m.lineGap) / m.upm
      expect(r).toBeGreaterThan(0.9)
      expect(r).toBeLessThan(1.6)
    }
  })
})

describe('the canvas measurer font box', () => {
  it('is undefined on a canvas without fontBoundingBox (node-canvas)', async () => {
    const { createCanvas } = await import('canvas')
    const { createMeasurer } = await import('../src/docx/layout')
    const measure = createMeasurer(createCanvas(10, 10).getContext('2d') as unknown as CanvasRenderingContext2D)
    expect(measure.fontBox?.(s('NoSuchFont'))).toBeUndefined()
  })

  it('reads fontBoundingBox once per font where the canvas has it', async () => {
    const { createMeasurer } = await import('../src/docx/layout')
    let calls = 0
    const ctx = { font: '', measureText: () => { calls++; return { width: 1, fontBoundingBoxAscent: 13, fontBoundingBoxDescent: 4 } } }
    const measure = createMeasurer(ctx as unknown as CanvasRenderingContext2D)
    expect(measure.fontBox?.(s('NoSuchFont'))).toEqual({ ascent: 13, descent: 4 })
    expect(measure.fontBox?.(s('NoSuchFont'))).toEqual({ ascent: 13, descent: 4 })
    expect(calls).toBe(1)
  })
})

describe('font names that are Object.prototype keys', () => {
  it('take the fallback instead of inherited properties', () => {
    for (const f of ['constructor', '__proto__', 'toString', 'hasOwnProperty']) {
      const m = lineMetrics(s(f))
      expect(m.ascent).toBeCloseTo(12 * 1.08, 9)
      expect(m.descent).toBeCloseTo(12 * 0.72, 9)
      expect(m.gap).toBe(0)
    }
  })
})

describe('a run style without a font family', () => {
  it('takes the fallback (callers building styles from partial defaults pass undefined)', () => {
    const m = lineMetrics({ fontFamily: undefined as unknown as string, fontSizePt: 12, bold: false, italic: false })
    expect(m.ascent).toBeCloseTo(12 * 1.08, 9)
    expect(m.gap).toBe(0)
  })
})
