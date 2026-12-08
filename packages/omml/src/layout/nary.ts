/**
 * N-ary operators and lower/upper limits (MathML Core `munderover` / `msubsup` on a large operator; OMML `m:limLoc`,
 * `m:grow`, `m:subHide`, `m:supHide`). Limits go above and below only in display style; elsewhere (inline, or a
 * non-display part of a display equation such as a fraction's numerator) they sit beside the operator as scripts,
 * whatever `limLoc` says. Word 16.115 draws them so (captured 2026-12-09); it is TeX's movable-limits rule.
 * The n-ary's base is not part of its head box; the row lays it out after the head (an `op` atom) with TeX spacing.
 */
import type { MathNode } from '../tree.js'
import type { Layout } from './layout.js'
import { placeScripts } from './scripts.js'
import { decorate, place, smaller, type Ctx } from './style.js'
import { emptyBox, type Box, type Style } from './types.js'

type Nary = Extract<MathNode, { kind: 'nary' }>
type Lim = Extract<MathNode, { kind: 'limLow' | 'limUpp' }>

const isIntegral = (cp: number) => (cp >= 0x222b && cp <= 0x2233) || (cp >= 0x2a0b && cp <= 0x2a1c)

/** Places limits centred over and under a base box (already holding its parts), shifting halves of `italic` apart. */
function underOver(ctx: Ctx, base: Box, baseY: number, under: Box | undefined, over: Box | undefined, style: Style, italic: number, name?: string): Box {
  const k = (n: string) => ctx.k(n, style)
  const out = emptyBox()
  const baseTop = -baseY + base.ascent, baseBottom = baseY + base.descent
  const centres = [base.width / 2]
  const overCentre = base.width / 2 + italic / 2, underCentre = base.width / 2 - italic / 2
  if (over) centres.push(overCentre - over.width / 2)
  if (under) centres.push(underCentre - under.width / 2)
  const shift = Math.max(0, -Math.min(0, ...centres.slice(1)))
  if (name) decorate(out, name, base, shift, baseY, ctx)
  else place(out, base, shift, baseY, ctx)
  let right = shift + base.width
  if (over) {
    const rise = baseTop + Math.max(k('UpperLimitGapMin') + over.descent, k('UpperLimitBaselineRiseMin'))
    const x = shift + overCentre - over.width / 2
    place(out, over, x, -rise, ctx)
    right = Math.max(right, x + over.width)
  }
  if (under) {
    const drop = baseBottom + Math.max(k('LowerLimitGapMin') + under.ascent, k('LowerLimitBaselineDropMin'))
    const x = shift + underCentre - under.width / 2
    place(out, under, x, drop, ctx)
    right = Math.max(right, x + under.width)
  }
  out.width = right
  out.ascent = Math.max(0, ...out.kids.map(kid => kid.box.ascent - kid.y))
  out.descent = Math.max(0, ...out.kids.map(kid => kid.box.descent + kid.y))
  return out
}

/** The n-ary's head: the operator glyph with its limits. Its base is laid out by the row after it. */
export function naryHead(engine: Layout, node: Nary, style: Style, baseExtent: { ascent: number; descent: number }): Box {
  const ctx = engine.ctx
  // An explicitly empty m:chr has no operator glyph; its limits and base still lay out.
  const cp = node.chr === '' ? undefined : node.chr.codePointAt(0)!
  const axis = ctx.k('AxisHeight', style)
  let target = style.display ? ctx.k('DisplayOperatorMinHeight', style) : 0
  if (node.grow) target = Math.max(target, 2 * Math.max(baseExtent.ascent - axis, baseExtent.descent + axis))
  const op = cp === undefined ? emptyBox() : target > 0 ? ctx.stretched(ctx.glyphId(cp), 'vertical', target, style) : ctx.glyphBox(ctx.glyphId(cp), style)
  const opY = cp === undefined ? 0 : -axis + (op.ascent - op.descent) / 2

  const limits: Style = { level: smaller(style), display: false, cramped: style.cramped }
  const sub = node.subHide ? undefined : engine.slot('sub', node.sub, { ...limits, cramped: true })
  const sup = node.supHide ? undefined : engine.slot('sup', node.sup, limits)
  const loc = !style.display ? 'subSup' : node.limLoc ?? (cp !== undefined && isIntegral(cp) ? ctx.settings.intLim : ctx.settings.naryLim)

  let head: Box
  if (loc === 'undOvr') head = underOver(ctx, op, opY, sub, sup, style, op.italic, 'op')
  else {
    const carrier = emptyBox()
    decorate(carrier, 'op', op, 0, opY, ctx)
    carrier.width = op.width
    carrier.ascent = op.ascent - opY
    carrier.descent = op.descent + opY
    carrier.italic = op.italic
    // with both limits hidden there is nothing to place, and no script space after the operator
    head = sub || sup ? placeScripts(ctx, carrier, sub, sup, style, { alnScr: false, largeOp: true }) : carrier
  }
  head.cls = 'op'
  return head
}

export function limit(engine: Layout, node: Lim, style: Style): Box {
  const base = engine.slot('base', node.base, style)
  const lim = engine.slot('lim', node.lim, { level: smaller(style), display: false, cramped: node.kind === 'limLow' || style.cramped })
  return node.kind === 'limLow' ? underOver(engine.ctx, base, 0, lim, undefined, style, 0) : underOver(engine.ctx, base, 0, undefined, lim, style, 0)
}
