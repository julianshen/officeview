/** Scripts (MathML Core `msub` / `msup` / `msubsup`, with italic correction and MATH kerning on a glyph base). */
import type { MathNode } from '../tree'
import type { Layout } from './layout'
import { place, smaller, type Ctx } from './style'
import { emptyBox, type Box, type Style } from './types'

export type ScriptOptions = { alnScr: boolean; largeOp: boolean }

type Corner = 'topRight' | 'bottomRight' | 'topLeft' | 'bottomLeft'

/** Kerning at a glyph box's corner, at a height in caller units measured up from that glyph's baseline. */
function kern(ctx: Ctx, box: Box, corner: Corner, height: number): number {
  if (!box.glyph) return 0
  const { id, scale } = box.glyph
  return ctx.font.mathKern(id, corner, height / scale) * scale
}

/**
 * OpenType MATH cut-in kerning: the base's corner kern plus the script's facing corner kern, summed at two correction
 * heights (given from the base baseline), and the smaller sum is used. `shift` moves a height into the script's own
 * coordinates (y up), so the script's kern is read at `height - shift`.
 */
function cutIn(ctx: Ctx, base: Box, baseCorner: Corner, script: Box, scriptCorner: Corner, shift: number, heights: [number, number]): number {
  return Math.min(...heights.map(h => kern(ctx, base, baseCorner, h) + kern(ctx, script, scriptCorner, h - shift)))
}

/** Places a base with an optional subscript and superscript. `base` is placed at the origin. */
export function placeScripts(ctx: Ctx, base: Box, sub: Box | undefined, sup: Box | undefined, style: Style, options: ScriptOptions): Box {
  const out = emptyBox()
  place(out, base, 0, 0, ctx)
  const k = (name: string) => ctx.k(name, style)
  // MathML Core msub / msup / msubsup: the base-ink terms apply to every base, a single glyph included.
  let subShift = 0, supShift = 0
  if (sub) subShift = Math.max(k('SubscriptShiftDown'), base.descent + k('SubscriptBaselineDropMin'), sub.ascent - k('SubscriptTopMax'))
  if (sup) supShift = Math.max(k(style.cramped ? 'SuperscriptShiftUpCramped' : 'SuperscriptShiftUp'), base.ascent - k('SuperscriptBaselineDropMax'), sup.descent + k('SuperscriptBottomMin'))
  if (sub && sup) {
    const gap = (supShift - sup.descent) - (sub.ascent - subShift)
    if (gap < k('SubSuperscriptGapMin')) {
      subShift += k('SubSuperscriptGapMin') - gap
      // Only a pair that needed the gap fix trades sub depth for superscript height.
      const lift = Math.min(k('SuperscriptBottomMaxWithSubscript') - (supShift - sup.descent), subShift - Math.max(k('SubscriptShiftDown'), base.descent + k('SubscriptBaselineDropMin'), sub.ascent - k('SubscriptTopMax')))
      if (lift > 0) {
        supShift += lift
        subShift -= lift
      }
    }
  }
  const italic = base.italic
  let right = base.width
  if (sup) {
    // A large operator's advance already covers its overhang (OpenType MATH): only the subscript uses the correction.
    const x = options.largeOp ? base.width : base.width + italic + (options.alnScr ? 0 : cutIn(ctx, base, 'topRight', sup, 'bottomLeft', supShift, [supShift - sup.descent, base.ascent]))
    place(out, sup, x, -supShift, ctx)
    right = Math.max(right, x + sup.width)
  }
  if (sub) {
    const x = options.alnScr ? base.width + italic : base.width - (options.largeOp ? italic : 0) + cutIn(ctx, base, 'bottomRight', sub, 'topLeft', -subShift, [sub.ascent - subShift, -base.descent])
    place(out, sub, x, subShift, ctx)
    right = Math.max(right, x + sub.width)
  }
  out.width = right + k('SpaceAfterScript')
  out.ascent = Math.max(base.ascent, sup ? supShift + sup.ascent : 0, sub ? sub.ascent - subShift : 0)
  out.descent = Math.max(base.descent, sub ? subShift + sub.descent : 0, sup ? sup.descent - supShift : 0)
  return out
}

type Scripted = Extract<MathNode, { kind: 'sSub' | 'sSup' | 'sSubSup' }>

export function scripts(engine: Layout, node: Scripted, style: Style): Box {
  const level = smaller(style)
  const base = engine.slot('base', node.base, style)
  const sub = node.kind === 'sSup' ? undefined : engine.slot('sub', node.sub, { level, display: false, cramped: true })
  const sup = node.kind === 'sSub' ? undefined : engine.slot('sup', node.sup, { level, display: false, cramped: style.cramped })
  return placeScripts(engine.ctx, base, sub, sup, style, { alnScr: node.kind === 'sSubSup' && node.alnScr, largeOp: false })
}
