/** Radicals (MathML Core `msqrt` / `mroot`; OMML `m:degHide`). */
import type { MathNode } from '../tree'
import type { Layout } from './layout'
import { decorate, place, smaller } from './style'
import { emptyBox, type Box, type Style } from './types'

type Rad = Extract<MathNode, { kind: 'rad' }>

export function radical(engine: Layout, node: Rad, style: Style): Box {
  const ctx = engine.ctx
  const k = (name: string) => ctx.k(name, style)
  const base = engine.slot('base', node.base, { ...style, cramped: true })
  const t = k('RadicalRuleThickness')
  const gap = k(style.display ? 'RadicalDisplayStyleVerticalGap' : 'RadicalVerticalGap')
  const sign = ctx.stretched(ctx.glyphId(0x221a), 'vertical', base.ascent + base.descent + gap + t, style)
  // MathML Core msqrt: the bar is exactly gap + thickness above the radicand; a sign taller than needed hangs below.
  const ruleTop = base.ascent + gap + t
  const signY = -ruleTop + sign.ascent
  const rootAscent = ruleTop + k('RadicalExtraAscender')
  const rootDescent = Math.max(base.descent, signY + sign.descent)

  const out = emptyBox()
  let signX = 0
  const deg = node.degHide || node.deg.length === 0 ? undefined : engine.slot('deg', node.deg, { level: smaller(style, 2), display: false, cramped: false })
  if (deg) {
    // MathML Core mroot: the after-kern is clamped at minus the degree's width; the degree's baseline is raised by
    // RadicalDegreeBottomRaisePercent of the whole square root's height, measured from its bottom.
    const before = k('RadicalKernBeforeDegree'), after = Math.max(k('RadicalKernAfterDegree'), -deg.width)
    const raise = (ctx.font.constants.RadicalDegreeBottomRaisePercent / 100) * (rootAscent + rootDescent) - rootDescent
    place(out, deg, before, -raise, ctx)
    signX = Math.max(0, before + deg.width + after)
  }
  decorate(out, 'radical', sign, signX, signY, ctx)
  const baseX = signX + sign.width
  place(out, base, baseX, 0, ctx)
  const rule = emptyBox()
  rule.width = base.width
  rule.ascent = t
  rule.draws.push(ctx.rule(0, -t, base.width, t))
  decorate(out, 'rule', rule, baseX, -ruleTop + t, ctx)

  out.width = baseX + base.width
  out.ascent = Math.max(rootAscent, ...out.kids.map(kid => kid.box.ascent - kid.y))
  out.descent = Math.max(rootDescent, ...out.kids.map(kid => kid.box.descent + kid.y))
  return out
}
