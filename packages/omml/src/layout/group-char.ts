/**
 * Group character (`m:groupChr`, plan ruling 11): a horizontally stretched character above or below the base, at the
 * base's size, with the MATH stretch-stack gaps between their inks. `vertJc` names the element whose baseline is the
 * group's baseline: the top element or the bottom one (ECMA-376 §22.1.2.119).
 */
import type { MathNode } from '../tree.js'
import type { Layout } from './layout.js'
import { decorate, place, type Ctx } from './style.js'
import { emptyBox, type Box, type Style } from './types.js'

type Group = Extract<MathNode, { kind: 'groupChr' }>

export function groupChar(engine: Layout, node: Group, style: Style): Box {
  const ctx = engine.ctx
  const base = engine.slot('base', node.base, style)
  if (node.chr === '') return base
  const chr = ctx.stretched(ctx.glyphId(node.chr.codePointAt(0)!), 'horizontal', base.width, style)
  const below = node.pos === 'bot'
  const ink = glyphInk(ctx, chr)
  // Baselines in a frame where the base's is 0, y down.
  const chrY = below
    ? base.descent + ctx.k('StretchStackGapBelowMin', style) + ink.ascent
    : -(base.ascent + ctx.k('StretchStackGapAboveMin', style) + ink.descent)
  const topIsChr = !below
  const onBaseline = node.vertJc === 'top' ? (topIsChr ? 'chr' : 'base') : (topIsChr ? 'base' : 'chr')
  const dy = onBaseline === 'chr' ? -chrY : 0
  const width = Math.max(base.width, chr.width)
  const out = emptyBox()
  place(out, base, (width - base.width) / 2, dy, ctx)
  decorate(out, 'chr', chr, (width - chr.width) / 2, chrY + dy, ctx)
  out.width = width
  out.ascent = Math.max(base.ascent - dy, ink.ascent - (chrY + dy))
  out.descent = Math.max(base.descent + dy, ink.descent + chrY + dy)
  return out
}

/**
 * The character's true ink above and below its baseline. A stretched box's extents start at 0, so a brace drawn
 * wholly above its baseline would otherwise measure from the baseline, not from its ink.
 */
function glyphInk(ctx: Ctx, box: Box): { ascent: number; descent: number } {
  let ascent = -Infinity, descent = -Infinity
  for (const d of box.draws) {
    if (d.kind !== 'glyph') continue
    const bounds = ctx.font.glyphBounds(d.glyphId)
    if (!bounds) continue
    ascent = Math.max(ascent, bounds.yMax * d.scale - d.y)
    descent = Math.max(descent, d.y - bounds.yMin * d.scale)
  }
  return Number.isFinite(ascent) ? { ascent, descent } : { ascent: box.ascent, descent: box.descent }
}
