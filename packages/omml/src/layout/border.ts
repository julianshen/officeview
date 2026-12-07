/**
 * Border box (`m:borderBox`, plan ruling 10): the base framed by rules `OverbarRuleThickness` thick, padded by three
 * times that on every side (Chromium's `menclose` box). Hidden sides keep their space, so hiding never moves the base.
 * Strikes cross the padded area: horizontal and vertical as rules, the diagonals as `line` items.
 */
import type { MathNode } from '../tree.js'
import type { Layout } from './layout.js'
import { place } from './style.js'
import { emptyBox, type Box, type DrawItem, type Style } from './types.js'

type Border = Extract<MathNode, { kind: 'borderBox' }>

export function borderBox(engine: Layout, node: Border, style: Style): Box {
  const ctx = engine.ctx
  const base = engine.slot('base', node.base, style)
  const t = ctx.k('OverbarRuleThickness', style)
  const edge = t + 3 * t
  const out = emptyBox()
  place(out, base, edge, 0, ctx)
  out.width = base.width + 2 * edge
  out.ascent = base.ascent + edge
  out.descent = base.descent + edge
  const w = out.width, top = -out.ascent, bot = out.descent
  const innerTop = top + t, innerBot = bot - t
  const add = (name: string, item: DrawItem) => {
    out.draws.push(item)
    if (!ctx.wantParts) return
    const [x0, y0, x1, y1] = item.kind === 'glyph' ? [item.x, item.y, item.x, item.y]
      : [Math.min(item.x, item.x + item.w), Math.min(item.y, item.y + item.h), Math.max(item.x, item.x + item.w), Math.max(item.y, item.y + item.h)]
    out.parts.push({ path: name, x: x0, y: 0, width: x1 - x0, ascent: -y0, descent: y1 })
  }
  if (!node.hideTop) add('rule.top', ctx.rule(0, top, w, t))
  if (!node.hideBot) add('rule.bot', ctx.rule(0, bot - t, w, t))
  if (!node.hideLeft) add('rule.left', ctx.rule(0, top, t, out.ascent + out.descent))
  if (!node.hideRight) add('rule.right', ctx.rule(w - t, top, t, out.ascent + out.descent))
  if (node.strikeH) add('strike.h', ctx.rule(t, (innerTop + innerBot) / 2 - t / 2, w - 2 * t, t))
  if (node.strikeV) add('strike.v', ctx.rule(w / 2 - t / 2, innerTop, t, innerBot - innerTop))
  if (node.strikeBLTR) add('strike.bltr', ctx.line(t, innerBot, w - t, innerTop, t))
  if (node.strikeTLBR) add('strike.tlbr', ctx.line(t, innerTop, w - t, innerBot, t))
  return out
}
