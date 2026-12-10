/** Radicals (MathML Core `msqrt` / `mroot`; OMML `m:degHide`). */
import type { MathNode } from '../tree.js'
import type { Layout } from './layout.js'
import { decorate, place, smaller } from './style.js'
import { emptyBox, type Box, type Style } from './types.js'

type Rad = Extract<MathNode, { kind: 'rad' }>

export function radical(engine: Layout, node: Rad, style: Style): Box {
  const ctx = engine.ctx
  const k = (name: string) => ctx.k(name, style)
  const base = engine.slot('base', node.base, { ...style, cramped: true })
  const t = k('RadicalRuleThickness')
  const minGap = k(style.display ? 'RadicalDisplayStyleVerticalGap' : 'RadicalVerticalGap')
  const needed = base.ascent + base.descent + minGap + t
  const sign = ctx.stretched(ctx.glyphId(0x221a), 'vertical', needed, style)
  // A sign taller than needed shares its spare height above and below the radicand, as Word and TeX set it (measured
  // in Word 16.115): the gap under the bar grows by half the spare, and the sign hangs below by the other half.
  const gap = minGap + Math.max(0, sign.ascent + sign.descent - needed) / 2
  const ruleTop = base.ascent + gap + t
  const signY = -ruleTop + sign.ascent
  const rootAscent = ruleTop + k('RadicalExtraAscender')
  const rootDescent = Math.max(base.descent, signY + sign.descent)

  const out = emptyBox()
  let signX = 0
  const deg = node.degHide || node.deg.length === 0 ? undefined : engine.slot('deg', node.deg, { level: smaller(style, 2), display: false, cramped: false })
  if (deg) {
    // MathML Core mroot: the before-kern is clamped at 0 and the after-kern at minus the degree's width; the degree's
    // bottom is raised RadicalDegreeBottomRaisePercent of the whole square root's height above the root's bottom.
    const before = Math.max(0, k('RadicalKernBeforeDegree')), after = Math.max(k('RadicalKernAfterDegree'), -deg.width)
    const raise = (ctx.font.constants.RadicalDegreeBottomRaisePercent / 100) * (rootAscent + rootDescent)
    place(out, deg, before, rootDescent - raise - deg.descent, ctx)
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
