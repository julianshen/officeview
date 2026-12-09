/** Fractions (MathML Core `mfrac`; OMML `m:type` bar, noBar, skw, lin). */
import type { MathNode } from '../tree.js'
import type { Layout } from './layout.js'
import { decorate, fitVertical, place, smaller } from './style.js'
import { emptyBox, type Box, type Style } from './types.js'

type Frac = Extract<MathNode, { kind: 'frac' }>

export function fraction(engine: Layout, node: Frac, style: Style): Box {
  const ctx = engine.ctx
  if (node.type === 'lin') {
    const slash = ctx.glyphBox(ctx.glyphId(0x2f), style)
    return engine.place([
      { box: engine.slot('num', node.num, style), chain: [], prefix: '', spacing: true },
      { box: slash, chain: [], prefix: '', spacing: true },
      { box: engine.slot('den', node.den, style), chain: [], prefix: '', spacing: true },
    ], style, ['num', 'slash', 'den'])
  }
  const out = emptyBox()
  if (node.type === 'skw') {
    const inner: Style = { level: smaller(style), display: false, cramped: style.cramped }
    const num = engine.slot('num', node.num, inner)
    const den = engine.slot('den', node.den, { ...inner, cramped: true })
    const slash = ctx.glyphBox(ctx.glyphId(0x2215), style)
    const gap = ctx.k('SkewedFractionHorizontalGap', style)
    const centre = Math.max(num.width + gap / 2, slash.width / 2)
    // SkewedFractionVerticalGap separates the numerator's ink bottom from the denominator's ink top.
    place(out, num, centre - gap / 2 - num.width, -(den.ascent + ctx.k('SkewedFractionVerticalGap', style) + num.descent), ctx)
    decorate(out, 'slash', slash, centre - slash.width / 2, 0, ctx)
    place(out, den, centre + gap / 2, 0, ctx)
    out.width = Math.max(centre + gap / 2 + den.width, centre + slash.width / 2)
    fitVertical(out)
    return out
  }

  // In a display equation the parts keep their size at every depth (Word); in running text they shrink.
  const inner: Style = style.display || style.block
    ? { level: style.level, display: false, cramped: style.cramped, ...(style.block ? { block: true } : {}) }
    : { level: smaller(style), display: false, cramped: style.cramped }
  const num = engine.slot('num', node.num, inner)
  const den = engine.slot('den', node.den, { ...inner, cramped: true })
  const d = style.display
  const axis = ctx.k('AxisHeight', style)
  const width = Math.max(num.width, den.width)
  let up: number, down: number
  if (node.type === 'bar') {
    const t = ctx.k('FractionRuleThickness', style)
    up = Math.max(ctx.k(d ? 'FractionNumeratorDisplayStyleShiftUp' : 'FractionNumeratorShiftUp', style),
      ctx.k(d ? 'FractionNumDisplayStyleGapMin' : 'FractionNumeratorGapMin', style) + t / 2 + axis + num.descent)
    down = Math.max(ctx.k(d ? 'FractionDenominatorDisplayStyleShiftDown' : 'FractionDenominatorShiftDown', style),
      ctx.k(d ? 'FractionDenomDisplayStyleGapMin' : 'FractionDenominatorGapMin', style) + t / 2 - axis + den.ascent)
    const rule = emptyBox()
    rule.width = width
    rule.ascent = t
    rule.draws.push(ctx.rule(0, -t, width, t))
    decorate(out, 'rule', rule, 0, -(axis - t / 2), ctx)
  } else {
    up = ctx.k(d ? 'StackTopDisplayStyleShiftUp' : 'StackTopShiftUp', style)
    down = ctx.k(d ? 'StackBottomDisplayStyleShiftDown' : 'StackBottomShiftDown', style)
    const gap = ctx.k(d ? 'StackDisplayStyleGapMin' : 'StackGapMin', style)
    const delta = (gap - ((up - num.descent) - (den.ascent - down))) / 2
    if (delta > 0) {
      up += delta
      down += delta
    }
  }
  place(out, num, (width - num.width) / 2, -up, ctx)
  place(out, den, (width - den.width) / 2, down, ctx)
  out.width = width
  fitVertical(out)
  return out
}
