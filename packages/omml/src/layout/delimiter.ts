/**
 * Delimiters (OMML `m:d`): fences and separators around items. With `grow`, each is stretched vertically: `centered`
 * symmetric about the math axis, `match` to exactly the content's extent. An empty character draws nothing.
 */
import type { MathNode } from '../tree'
import type { Layout } from './layout'
import { decorate, place } from './style'
import { emptyBox, type Box, type Style } from './types'

type Delim = Extract<MathNode, { kind: 'd' }>

export function delimiter(engine: Layout, node: Delim, style: Style): Box {
  const ctx = engine.ctx
  const items = node.items.map((row, i) => engine.slot(`items.${i}`, row, style))
  const ascent = Math.max(0, ...items.map(b => b.ascent))
  const descent = Math.max(0, ...items.map(b => b.descent))
  const axis = ctx.k('AxisHeight', style)

  const fence = (chr: string): Box | undefined => {
    if (chr === '') return undefined
    const glyph = ctx.glyphId(chr.codePointAt(0)!)
    if (!node.grow) return ctx.glyphBox(glyph, style)
    const target = node.shp === 'match' ? ascent + descent : 2 * Math.max(ascent - axis, descent + axis)
    return ctx.stretched(glyph, 'vertical', target, style)
  }
  /** Baseline offset (y down) that centres a stretched fence on the axis, or on the content for `match`. */
  const fenceY = (b: Box) => {
    if (!node.grow) return 0
    const centre = node.shp === 'match' ? (descent - ascent) / 2 : -axis
    return centre + (b.ascent - b.descent) / 2
  }

  const out = emptyBox('inner')
  out.edges = { left: 'open', right: 'close' }
  let x = 0
  const put = (name: string, b: Box | undefined) => {
    if (!b) return
    decorate(out, name, b, x, fenceY(b), ctx)
    x += b.width
  }
  put('open', fence(node.begChr))
  items.forEach((item, i) => {
    if (i > 0) put(`sep.${i - 1}`, fence(node.sepChr))
    place(out, item, x, 0, ctx)
    x += item.width
  })
  put('close', fence(node.endChr))
  out.width = x
  out.ascent = Math.max(0, ...out.kids.map(kid => kid.box.ascent - kid.y))
  out.descent = Math.max(0, ...out.kids.map(kid => kid.box.descent + kid.y))
  return out
}
