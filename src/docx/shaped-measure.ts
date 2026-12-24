/**
 * Word text measured and drawn by the shaper (`PaintOptions.shaping`). A piece of text goes to the shaper when it
 * has a font for the run's family and every character; otherwise it is measured and drawn by the canvas, as without
 * shaping. Measuring and drawing ask the same shaper the same question, so they always agree: a word of a paragraph
 * with right-to-left text carries the embedding levels resolved for it (`RunStyle.levels`), and both use them.
 */
import type { ShapeDirection, ShapedText, ShapeStyle, TextShaper } from '../core/shaping/types'
import type { DocxTextRun } from './types'
import type { MeasureFn, RunStyle } from './layout'

const PX_PER_PT = 96 / 72
const SET = (n: number): string => `ss${String(n).padStart(2, '0')}`
const features = new WeakMap<DocxTextRun, Map<number, string>>()

/**
 * Word's OpenType settings for a run at a size, as a feature list for Latin, Greek and Cyrillic text. Word kerns
 * only from the size `w:kern` names and sets no ligatures or contextual alternates unless the run asks for them.
 * `openType` false is a document whose settings turn the `w14` features off.
 */
export function runFeatures(run: DocxTextRun, fontSizePt: number, openType = true): string {
  // A document that turns OpenType features off (see `DocxDocument.openTypeFeatures`) keeps only `w:kern`, which predates them.
  if (!openType) return `kern=${run.kernFromPt && fontSizePt >= run.kernFromPt ? 1 : 0},liga=0,clig=0,hlig=0,dlig=0,calt=0`
  let bySize = features.get(run)
  if (!bySize) { bySize = new Map(); features.set(run, bySize) }
  const known = bySize.get(fontSizePt)
  if (known !== undefined) return known
  const on = (flag: boolean | undefined): 0 | 1 => flag ? 1 : 0
  const list = [
    `kern=${on(!!run.kernFromPt && fontSizePt >= run.kernFromPt)}`,
    `liga=${on(run.ligatures?.standard)}`,
    `clig=${on(run.ligatures?.contextual)}`,
    `hlig=${on(run.ligatures?.historical)}`,
    `dlig=${on(run.ligatures?.discretional)}`,
    `calt=${on(run.contextualAlternates)}`,
    ...(run.numForm === 'lining' ? ['lnum'] : run.numForm === 'oldStyle' ? ['onum'] : []),
    ...(run.numSpacing === 'proportional' ? ['pnum'] : run.numSpacing === 'tabular' ? ['tnum'] : []),
    ...(run.stylisticSets ?? []).map(SET),
  ].join(',')
  bySize.set(fontSizePt, list)
  return list
}

/** Word's settings for text that belongs to no run (a list marker's own style, a default line). */
const WORD_DEFAULT_FEATURES = 'kern=0,liga=0,clig=0,hlig=0,dlig=0,calt=0'

export function shapeStyleOf(style: RunStyle): ShapeStyle {
  return { fontFamily: style.fontFamily, fontSizePt: style.fontSizePt, bold: style.bold, italic: style.italic, simpleFeatures: style.features ?? WORD_DEFAULT_FEATURES }
}

/** The shaped form of `text` in `style`, or undefined when the canvas measures and draws it. */
export function shapedFor(shaper: TextShaper | undefined, text: string, style: RunStyle, direction: ShapeDirection = 'ltr'): ShapedText | undefined {
  // A word of a paragraph whose levels were resolved carries them; they stand in place of a base direction.
  return shaper?.shape(text, shapeStyleOf(style), style.levels?.length === text.length ? style.levels : direction)
}

/** `base` with every piece of text the shaper can set measured by it, and its fonts' own line metrics. */
export function withShaper(base: MeasureFn, shaper: TextShaper | undefined): MeasureFn {
  if (!shaper) return base
  const measure: MeasureFn = (text, style) => shapedFor(shaper, text, style)?.width ?? base(text, style)
  measure.metrics = (style, text = 'Mg') => {
    const shaped = shapedFor(shaper, text, style), box = shaped && shaper.fontBox(style)
    // A measurer without ink metrics of its own gets the usual share of the size above and below the baseline.
    if (!shaped || !box) return base.metrics?.(style, text) ?? { ascent: style.fontSizePt * PX_PER_PT * 0.8, descent: style.fontSizePt * PX_PER_PT * 0.2 }
    return { ...shaper.inkBox(shaped), normalHeight: box.ascent + box.descent }
  }
  measure.fontBox = style => shaper.fontBox(style) ?? base.fontBox?.(style)
  // A shaper written before `levels` existed still shapes; its lines are placed as they are without one.
  if (shaper.levels) measure.levels = (text, rtl) => shaper.levels!(text, rtl ? 'rtl' : 'ltr')
  return measure
}
