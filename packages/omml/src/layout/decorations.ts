/** Accents (MathML Core `mover` with an accent; OMML `m:acc`) and bars (OMML `m:bar`, top or bottom). */
import type { MathNode } from '../tree.js'
import type { Layout } from './layout.js'
import { decorate, place } from './style.js'
import { emptyBox, type Box, type Style } from './types.js'

type Acc = Extract<MathNode, { kind: 'acc' }>
type Bar = Extract<MathNode, { kind: 'bar' }>

/**
 * The accent meets the base at their top-accent attachment points (a multi-glyph base, or a glyph without one, uses
 * half its width; an accent without one, half its advance), stretched to the base width when it has a horizontal
 * construction, and raised by how far the base rises above AccentBaseHeight.
 */
export function accent(engine: Layout, node: Acc, style: Style): Box {
  const ctx = engine.ctx
  const font = ctx.font
  const base = engine.slot('base', node.base, { ...style, cramped: true })
  if (node.chr === '') return base
  const glyph = ctx.glyphId(node.chr.codePointAt(0)!)
  const mark = accentMark(engine, glyph, base.width, style)
  const attach = (b: Box) => {
    if (b.glyph) {
      const value = font.topAccentAttachment(b.glyph.id)
      if (value !== undefined) return value * b.glyph.scale
    }
    return b.width / 2
  }
  const baseAttach = base.glyph ? attach(base) : base.width / 2
  const markAttach = attach(mark)
  const rise = Math.max(0, base.ascent - ctx.k('AccentBaseHeight', style))
  const markX = baseAttach - markAttach
  const shift = Math.max(0, -markX)
  const out = emptyBox()
  place(out, base, shift, 0, ctx)
  decorate(out, 'accent', mark, shift + markX, -rise, ctx)
  out.width = Math.max(shift + base.width, shift + markX + mark.width)
  out.italic = base.italic
  out.ascent = Math.max(base.ascent, mark.ascent + rise)
  out.descent = Math.max(base.descent, mark.descent - rise)
  return out
}

/**
 * The accent glyph for a base width: the widest size variant that still fits the base (so x̂ keeps the small hat), an
 * assembly when the base is wider than every variant, or the glyph itself when it has no horizontal construction.
 */
function accentMark(engine: Layout, glyph: number, width: number, style: Style): Box {
  const ctx = engine.ctx
  const construction = ctx.font.horizontalConstruction(glyph)
  if (!construction || construction.variants.length === 0) return ctx.glyphBox(glyph, style)
  const scale = ctx.scale(style)
  const variants = construction.variants
  const last = variants[variants.length - 1]
  if (width / scale > last.advance && construction.assembly) return ctx.stretched(glyph, 'horizontal', width, style)
  const fits = variants.filter(v => v.advance <= width / scale)
  return ctx.rawGlyph((fits.length > 0 ? fits[fits.length - 1] : variants[0]).glyphId, scale)
}

export function bar(engine: Layout, node: Bar, style: Style): Box {
  const ctx = engine.ctx
  const k = (name: string) => ctx.k(name, style)
  const over = node.pos === 'top'
  const base = engine.slot('base', node.base, over ? { ...style, cramped: true } : style)
  const t = k(over ? 'OverbarRuleThickness' : 'UnderbarRuleThickness')
  const out = emptyBox()
  place(out, base, 0, 0, ctx)
  const rule = emptyBox()
  rule.width = base.width
  rule.ascent = t
  rule.draws.push(ctx.rule(0, -t, base.width, t))
  if (over) {
    const ruleTop = base.ascent + k('OverbarVerticalGap') + t
    decorate(out, 'rule', rule, 0, -ruleTop + t, ctx)
    out.ascent = ruleTop + k('OverbarExtraAscender')
    out.descent = base.descent
  } else {
    const ruleBottom = base.descent + k('UnderbarVerticalGap') + t
    decorate(out, 'rule', rule, 0, ruleBottom, ctx)
    out.ascent = base.ascent
    out.descent = ruleBottom + k('UnderbarExtraDescender')
  }
  out.width = base.width
  out.italic = base.italic
  return out
}
