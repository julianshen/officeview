/**
 * Group character (`m:groupChr`, plan ruling 11): a horizontally stretched character above or below the base, at the
 * base's size, with the MATH stretch-stack gaps between their inks. `vertJc` names the element whose baseline is the
 * group's baseline: the top element or the bottom one (ECMA-376 §22.1.2.119).
 */
import type { MathNode } from '../tree'
import type { Layout } from './layout'
import { decorate, place } from './style'
import { emptyBox, type Box, type Style } from './types'

type Group = Extract<MathNode, { kind: 'groupChr' }>

export function groupChar(engine: Layout, node: Group, style: Style): Box {
  const ctx = engine.ctx
  const base = engine.slot('base', node.base, style)
  if (node.chr === '') return base
  const chr = ctx.stretched(ctx.glyphId(node.chr.codePointAt(0)!), 'horizontal', base.width, style)
  const below = node.pos === 'bot'
  // Baselines in a frame where the base's is 0, y down.
  const chrY = below
    ? base.descent + ctx.k('StretchStackGapBelowMin', style) + chr.ascent
    : -(base.ascent + ctx.k('StretchStackGapAboveMin', style) + chr.descent)
  const topIsChr = !below
  const onBaseline = node.vertJc === 'top' ? (topIsChr ? 'chr' : 'base') : (topIsChr ? 'base' : 'chr')
  const dy = onBaseline === 'chr' ? -chrY : 0
  const width = Math.max(base.width, chr.width)
  const out = emptyBox()
  place(out, base, (width - base.width) / 2, dy, ctx)
  decorate(out, 'chr', chr, (width - chr.width) / 2, chrY + dy, ctx)
  out.width = width
  out.ascent = Math.max(base.ascent - dy, chr.ascent - (chrY + dy))
  out.descent = Math.max(base.descent + dy, chr.descent + chrY + dy)
  return out
}
