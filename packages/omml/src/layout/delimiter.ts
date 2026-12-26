/**
 * Delimiters (OMML `m:d`): fences and separators around items. With `grow`, each is stretched vertically: `centered`
 * symmetric about the math axis (less the shortfall Word allows), `match` to exactly the content's extent. An empty character draws nothing.
 */
import type { MathNode } from '../tree.js'
import type { Layout } from './layout.js'
import { decorate, place } from './style.js'
import { emptyBox, type Box, type Style } from './types.js'

type Delim = Extract<MathNode, { kind: 'd' }>

/** Measured in Word 16.115 (STIX Two Math, 12 pt): a variant is kept until the content is 6/5 of it… */
const DELIMITER_FACTOR = 5 / 6
/** …or taller than it by more than this many em: 5 pt at 12 pt. Word keeps the same variant from 10 to 48 pt, so it grows with the text. */
const DELIMITER_SHORTFALL_EM = 5 / 12

export function delimiter(engine: Layout, node: Delim, style: Style): Box {
  const ctx = engine.ctx
  const items = node.items.map((row, i) => engine.slot(`items.${i}`, row, style))
  const ascent = Math.max(0, ...items.map(b => b.ascent))
  const descent = Math.max(0, ...items.map(b => b.descent))
  const axis = ctx.k('AxisHeight', style)

  /** A fence or separator, and whether it stretches (a glyph with no vertical construction, like a comma, does not). */
  const fence = (chr: string): { box: Box; stretchy: boolean } | undefined => {
    if (chr === '') return undefined
    const glyph = ctx.glyphId(chr.codePointAt(0)!)
    if (!node.grow || !ctx.font.verticalConstruction(glyph)) return { box: ctx.glyphBox(glyph, style), stretchy: false }
    if (node.shp === 'match') return { box: ctx.stretched(glyph, 'vertical', ascent + descent, style), stretchy: true }
    // Symmetric about the axis, the fence may fall short of the content as in Word (and TeX): it covers the larger of
    // DELIMITER_FACTOR of the symmetric extent and that extent less DELIMITER_SHORTFALL_EM.
    const full = 2 * Math.max(ascent - axis, descent + axis)
    const target = Math.max(full * DELIMITER_FACTOR, full - DELIMITER_SHORTFALL_EM * ctx.scale(style) * ctx.font.unitsPerEm)
    return { box: ctx.stretched(glyph, 'vertical', target, style), stretchy: true }
  }
  /** Baseline offset (y down) that centres a stretched fence on the axis, or on the content for `match`. */
  const fenceY = (f: { box: Box; stretchy: boolean }) => {
    if (!f.stretchy) return 0
    const centre = node.shp === 'match' ? (descent - ascent) / 2 : -axis
    return centre + (f.box.ascent - f.box.descent) / 2
  }

  const out = emptyBox('inner')
  out.edges = { left: 'open', right: 'close' }
  let x = 0
  const put = (name: string, f: { box: Box; stretchy: boolean } | undefined) => {
    if (!f) return
    decorate(out, name, f.box, x, fenceY(f), ctx)
    x += f.box.width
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
