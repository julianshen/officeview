/**
 * Chart text through the document's shaper. A chart measures and draws text in some thirty places, each by setting
 * `ctx.font` and calling `measureText` or `fillText`; rather than thread a shaper to every one, the chart paints into
 * a view of its context that sends both calls to the shaper when it has the font. So every piece is drawn by what
 * measured it, and text the shaper cannot set goes to the canvas on both sides. Import-safe: no engine here.
 */
import type { ShapeStyle, TextShaper } from '../core/shaping/types'
import { RECORD_TEXT, type TextRecordingContext } from '../core/text-recording'

type FamilyCss = (family: string) => string

/** As drawing text sets a run with no `kern` (and as cells are set): a chart's DrawingML text does not kern or ligate. */
const CHART_FEATURES = 'kern=0,liga=0,clig=0,hlig=0,dlig=0,calt=0'
const PX_TO_PT = 72 / 96
/** Every chart font string: `[italic ][bold ]<size>px <family list>` (textStyle.ts, paint.ts `font`, layout.ts). */
const CHART_FONT = /^(italic )?(bold )?([\d.]+)px (.+)$/

/** The family a CSS family list was built for, per shaper: the list alone no longer names it (aliases, fallbacks). */
const familiesByShaper = new WeakMap<TextShaper, Map<string, string>>()
const shaperIds = new WeakMap<TextShaper, number>()
let shaperSerial = 0

export interface ShapedChartContext {
  ctx: CanvasRenderingContext2D
  familyCss: FamilyCss
  /** Distinguishes layouts measured with this shaper from those measured by the canvas, or by another shaper. */
  layoutKey: string
}

/**
 * A view of `ctx` whose `measureText` and `fillText` use `shaper` for text in a chart font it can set. Everything
 * else, and text it cannot set, reaches `ctx` unchanged. `fillText` honours the context's `textAlign`,
 * `textBaseline` and the `maxWidth` argument as the canvas does, and tells a recording context what it drew.
 */
export function shapedChartContext(ctx: CanvasRenderingContext2D, shaper: TextShaper, familyCss: FamilyCss): ShapedChartContext {
  let families = familiesByShaper.get(shaper)
  if (!families) familiesByShaper.set(shaper, families = new Map())
  let id = shaperIds.get(shaper)
  if (id === undefined) shaperIds.set(shaper, id = ++shaperSerial)
  const known = families
  const css: FamilyCss = family => {
    const list = familyCss(family)
    // Kept for every list (one per distinct family name): a list dropped here would be read back by its first name.
    known.set(list, family)
    return list
  }

  // The font as the chart assigned it: the canvas may give it back rewritten. It follows save and restore.
  let font: string | undefined
  const saved: Array<string | undefined> = []
  const styleOf = (): ShapeStyle | undefined => {
    const parts = font === undefined ? null : CHART_FONT.exec(font)
    if (!parts) return undefined
    const family = known.get(parts[4]) ?? /^"((?:[^"\\]|\\.)*)"/.exec(parts[4])?.[1]
    return family ? { fontFamily: family, fontSizePt: Number(parts[3]) * PX_TO_PT, bold: !!parts[2], italic: !!parts[1], simpleFeatures: CHART_FEATURES } : undefined
  }
  const shape = (text: string) => {
    // Nothing to set, or control characters a font would draw as its missing glyph.
    if (!text) return undefined
    const style = styleOf()
    // The paragraph direction is the context's, as it is for `fillText`: a chart inside a right-to-left line is
    // painted with `direction` set, and a label mixing Hebrew or Arabic with digits or Latin is ordered by it.
    const shaped = style && shaper.shape(text.replace(/[\t\n\f\r]/g, ' '), style, ctx.direction === 'rtl' ? 'rtl' : 'ltr')
    return shaped ? { shaped, style: style! } : undefined
  }

  const measureText = (text: string): TextMetrics => {
    const set = shape(text)
    if (!set) return ctx.measureText(text)
    const width = set.shaped.width
    // Width is the shaper's; the few other metrics a caller may read are the canvas's, asked for only then.
    let canvas: TextMetrics | undefined
    return new Proxy({} as TextMetrics, { get: (_target, key) => key === 'width' ? width : (canvas ??= ctx.measureText(text))[key as keyof TextMetrics] })
  }

  const fillText = (text: string, x: number, y: number, maxWidth?: number): void => {
    const set = shape(text)
    if (!set) { if (maxWidth === undefined) ctx.fillText(text, x, y); else ctx.fillText(text, x, y, maxWidth); return }
    const { shaped, style } = set
    // The canvas draws nothing for a maxWidth that is not positive, and squeezes text wider than it.
    if (maxWidth !== undefined && !(maxWidth > 0)) return
    const squeeze = maxWidth !== undefined && shaped.width > maxWidth ? maxWidth / shaped.width : 1
    const width = shaped.width * squeeze
    const align = ctx.textAlign, rtl = ctx.direction === 'rtl'
    const left = align === 'center' ? x - width / 2 : align === 'right' || align === (rtl ? 'start' : 'end') ? x - width : x
    // Baselines are those of the em square, as the canvas places them.
    const sizePx = style.fontSizePt / PX_TO_PT, box = shaper.fontBox(style)
    const emAscent = box && box.ascent + box.descent > 0 ? sizePx * box.ascent / (box.ascent + box.descent) : sizePx * .8
    const baseline = ctx.textBaseline
    const base = baseline === 'top' ? y + emAscent : baseline === 'hanging' ? y + emAscent * .8 : baseline === 'middle' ? y + emAscent - sizePx / 2
      : baseline === 'bottom' || baseline === 'ideographic' ? y - (sizePx - emAscent) : y
    if (squeeze === 1) shaper.paint(ctx, shaped, left, base)
    else {
      ctx.save()
      try { ctx.translate(left, base); ctx.scale(squeeze, 1); shaper.paint(ctx, shaped, 0, 0) } finally { ctx.restore() }
    }
    // A recording context hears only fillText: same arguments, with the width that was drawn.
    ;(ctx as TextRecordingContext)[RECORD_TEXT]?.(text, x, y, width)
  }

  const bound = new Map<string | symbol, unknown>()
  const own: Record<string, unknown> = {
    measureText, fillText,
    save: () => { saved.push(font); ctx.save() },
    restore: () => { if (saved.length) font = saved.pop(); ctx.restore() },
  }
  const view = new Proxy(ctx, {
    get(target, key) {
      if (key === 'font') return font ?? target.font
      if (typeof key === 'string' && key in own) return own[key]
      const value = (target as unknown as Record<string | symbol, unknown>)[key]
      if (typeof value !== 'function') return value
      let fn = bound.get(key)
      if (!fn || (fn as { source?: unknown }).source !== value) {
        fn = Object.assign((value as (...args: unknown[]) => unknown).bind(target), { source: value })
        bound.set(key, fn)
      }
      return fn
    },
    set(target, key, value) {
      if (key === 'font') font = value as string
      ;(target as unknown as Record<string | symbol, unknown>)[key] = value
      return true
    },
  })
  return { ctx: view, familyCss: css, layoutKey: `shaper#${id}` }
}
