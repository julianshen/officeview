/**
 * The vertical metrics Word lays a line of text out with. Word's single line height is the font's
 * `(hhea ascender + |descender| + lineGap) / unitsPerEm × size`, and the whole line gap sits above the text, so the
 * baseline is `(lineGap + ascender) / unitsPerEm × size` below the line's top (measured in Word 16.115, see
 * tests/fixtures/word-line-metrics). The browser can't supply this: canvas font boxes carry no line gap, and Office
 * fonts are often not installed, so the common fonts' numbers ship in a table read from their font files.
 */
import { FONT_LINE_METRICS_DATA } from './font-line-metrics.data'
import type { MeasureFn, RunStyle } from './layout'

/** A font's hhea metrics in font units (`descender` positive) and the file they were read from. */
export interface FontLineMetrics {
  upm: number
  ascender: number
  descender: number
  lineGap: number
  file: string
  version: string
}

/** Keyed by lower-cased family name, every name the font carries (localised CJK names included). */
export const FONT_LINE_METRICS: Readonly<Record<string, FontLineMetrics>> = FONT_LINE_METRICS_DATA

/** A run's line metrics in px: `gap + ascent` above the baseline, `descent` below (an East Asian font's extra below the text included). */
export interface LineMetricsPx {
  ascent: number
  descent: number
  gap: number
  /** Set when the font has no metrics anywhere and the numbers are the layout's original 1.35 × size estimate. */
  estimated?: true
}

/**
 * Word puts the extra space of an `auto` multiple below the text and that of `atLeast` above it: the share of the
 * extra that goes above the text, measured in Word 16.115 (tests/fixtures/word-line-metrics/measurements.json:
 * autoExtraAbove 0, atLeastExtraAbove 0.993).
 */
export const AUTO_EXTRA_ABOVE = 0
export const AT_LEAST_EXTRA_ABOVE = 1

/** Fonts with no metrics at all keep the layout's original 1.35 × size line, 60% of it above the baseline. */
const FALLBACK_LINE = 1.35
/**
 * A paragraph in such fonts keeps the layout's original spacing rule too: an empty or multiple-spaced line is 0.9 of
 * the estimate (times the multiple), never less than the line's own text. 1.35 × 0.9 is close to a real font's line.
 */
export const ESTIMATED_PARAGRAPH_SHARE = 0.9
export const ESTIMATED_LINE_PX_PER_PT = FALLBACK_LINE * (96 / 72)
const FALLBACK_ASCENT_SHARE = 0.6

const PX_PER_PT = 96 / 72

/**
 * East Asian fonts: Word's single line is 1.3 × (ascender + |descender|), without the font's own line gap, and half
 * of the extra sits above the text (issue #259: PMingLiU and Microsoft JhengHei measured in a Word for Mac PDF; the
 * other fonts follow the same rule unmeasured). Keyed by the font file, so every name of the font is covered.
 */
const EAST_ASIAN_FILES = new Set(['mingliu.ttc', 'MSJH.ttf', 'msyh.ttc', 'Simsun.ttc', 'msgothic.ttc', 'msmincho.ttc'])
const EAST_ASIAN_LINE = 1.3
const EAST_ASIAN_EXTRA_ABOVE = 0.5

export function lineMetrics(style: RunStyle, measure?: MeasureFn): LineMetricsPx {
  const sizePx = style.fontSizePt * PX_PER_PT
  const key = (style.fontFamily ?? '').trim().toLowerCase()
  // document-named fonts: only the table's own entries, never Object.prototype members ('constructor', ...)
  const font = Object.prototype.hasOwnProperty.call(FONT_LINE_METRICS, key) ? FONT_LINE_METRICS[key] : undefined
  if (font) {
    const scale = sizePx / font.upm
    if (EAST_ASIAN_FILES.has(font.file)) {
      const extra = (font.ascender + font.descender) * scale * (EAST_ASIAN_LINE - 1)
      return { ascent: font.ascender * scale, descent: font.descender * scale + extra * (1 - EAST_ASIAN_EXTRA_ABOVE), gap: extra * EAST_ASIAN_EXTRA_ABOVE }
    }
    return { ascent: font.ascender * scale, descent: font.descender * scale, gap: font.lineGap * scale }
  }
  const box = measure?.fontBox?.(style)
  if (box) return { ascent: box.ascent, descent: box.descent, gap: box.gap ?? 0 }
  const line = sizePx * FALLBACK_LINE
  return { ascent: line * FALLBACK_ASCENT_SHARE, descent: line * (1 - FALLBACK_ASCENT_SHARE), gap: 0, estimated: true }
}

/** The height of one single-spaced line in this style, px. */
export function singleLineHeightPx(style: RunStyle, measure?: MeasureFn): number {
  const m = lineMetrics(style, measure)
  return m.ascent + m.descent + m.gap
}
