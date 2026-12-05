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
  let gap = k(style.display ? 'RadicalDisplayStyleVerticalGap' : 'RadicalVerticalGap')
  const target = base.ascent + base.descent + gap + t
  const sign = ctx.stretched(ctx.glyphId(0x221a), 'vertical', target, style)
  const height = sign.ascent + sign.descent
  if (height > target) gap += (height - target) / 2
  const ruleTop = base.ascent + gap + t

  const out = emptyBox()
  let signX = 0
  const deg = node.degHide || node.deg.length === 0 ? undefined : engine.slot('deg', node.deg, { level: smaller(style, 2), display: false, cramped: false })
  if (deg) {
    const before = k('RadicalKernBeforeDegree'), after = k('RadicalKernAfterDegree')
    signX = Math.max(0, before + deg.width + after)
    const degX = signX - after - deg.width
    const signBottom = -ruleTop + height
    const raise = (ctx.font.constants.RadicalDegreeBottomRaisePercent / 100) * height
    place(out, deg, Math.max(0, degX), signBottom - raise - deg.descent, ctx)
    if (degX < 0) signX -= degX
  }
  decorate(out, 'radical', sign, signX, -ruleTop + sign.ascent, ctx)
  const baseX = signX + sign.width
  place(out, base, baseX, 0, ctx)
  const rule = emptyBox()
  rule.width = base.width
  rule.ascent = t
  rule.draws.push(ctx.rule(0, -t, base.width, t))
  decorate(out, 'rule', rule, baseX, -ruleTop + t, ctx)

  out.width = baseX + base.width
  out.ascent = Math.max(ruleTop + k('RadicalExtraAscender'), ...out.kids.map(kid => kid.box.ascent - kid.y))
  out.descent = Math.max(0, ...out.kids.map(kid => kid.box.descent + kid.y))
  return out
}
