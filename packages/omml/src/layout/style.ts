/** The layout context: font, size, styles and scaled constants, glyph boxes, and box assembly helpers. */
import type { MathFont } from '../font/font.js'
import type { MathSettings } from '../settings.js'
import { stretchGlyph } from './stretch.js'
import { emptyBox, LAYOUT_LIMITS, LayoutError, type Box, type Style } from './types.js'

export class Ctx {
  private items = 0
  private work = 0
  constructor(readonly font: MathFont, readonly fontSize: number, readonly settings: MathSettings, readonly wantParts: boolean, readonly unitsPerPoint = 1) {}

  /** Twips (1/20 point) → caller units. */
  twips(n: number): number {
    return (n * this.unitsPerPoint) / 20
  }

  /** Font units → caller units at a style's script level. */
  scale(style: Style): number {
    const c = this.font.constants
    const pct = style.level === 0 ? 100 : style.level === 1 ? c.ScriptPercentScaleDown : c.ScriptScriptPercentScaleDown
    return (this.fontSize * (pct || 100)) / 100 / this.font.unitsPerEm
  }

  /** A MATH constant in caller units at a style. */
  k(name: string, style: Style): number {
    return (this.font.constants[name] ?? 0) * this.scale(style)
  }

  /** Counts draw items as they are created. */
  count(n = 1): void {
    this.items += n
    if (this.items > LAYOUT_LIMITS.drawItems) throw new LayoutError('layout-too-large', `more than ${LAYOUT_LIMITS.drawItems} draw items`)
  }

  /** Counts layout work (atoms placed, part paths built, part records copied), checked before the work is done. */
  spend(n: number): void {
    this.work += n
    if (this.work > LAYOUT_LIMITS.work) throw new LayoutError('layout-too-large', `more than ${LAYOUT_LIMITS.work} units of layout work`)
  }

  /** Checks a glyph's outline once, so draw never meets a refused one. */
  checked(glyphId: number): number {
    const outline = this.font.outline(glyphId)
    if ('refused' in outline) throw new LayoutError('font-glyph', outline.detail)
    return glyphId
  }

  glyphId(cp: number): number {
    const g = this.font.glyphForCodePoint(cp)
    if (g === 0) throw new LayoutError('missing-glyph', `U+${cp.toString(16)} is not in the font`)
    return g
  }

  /** A box holding one glyph (already mapped, before script variants) at a style. */
  glyphBox(glyphId: number, style: Style): Box {
    const id = this.checked(style.level > 0 ? this.font.scriptVariant(glyphId, style.level as 1 | 2) : glyphId)
    return this.rawGlyph(id, this.scale(style))
  }

  /** A box holding one glyph id exactly as given, at a scale. */
  rawGlyph(id: number, scale: number): Box {
    this.checked(id)
    const bounds = this.font.glyphBounds(id)
    const box = emptyBox()
    box.width = this.font.advance(id) * scale
    box.italic = this.font.italicCorrection(id) * scale
    box.glyph = { id, scale }
    if (bounds) {
      this.count()
      box.ascent = bounds.yMax * scale
      box.descent = -bounds.yMin * scale
      box.draws.push({ kind: 'glyph', glyphId: id, x: 0, y: 0, scale })
    }
    return box
  }

  /**
   * A glyph stretched along an axis to `target` caller units at a style's scale. A single variant is an ordinary glyph
   * box. A vertical assembly stacks its parts with each part's ink bottom at its offset, from the baseline up; a
   * horizontal assembly lines its parts' origins up along the baseline.
   */
  stretched(glyphId: number, axis: 'vertical' | 'horizontal', target: number, style: Style): Box {
    const scale = this.scale(style)
    const out = stretchGlyph(this.font, glyphId, axis, target / scale)
    if ('refused' in out) throw new LayoutError(out.reason, out.detail)
    if (out.parts.length === 1) {
      const box = this.rawGlyph(out.parts[0].glyphId, scale)
      box.italic = out.italicCorrection * scale
      return box
    }
    const box = emptyBox()
    for (const part of out.parts) {
      const id = this.checked(part.glyphId)
      const bounds = this.font.glyphBounds(id)
      if (!bounds) continue
      this.count()
      if (axis === 'vertical') {
        box.draws.push({ kind: 'glyph', glyphId: id, x: 0, y: -(part.offset - bounds.yMin) * scale, scale })
      } else {
        box.draws.push({ kind: 'glyph', glyphId: id, x: part.offset * scale, y: 0, scale })
        box.ascent = Math.max(box.ascent, bounds.yMax * scale)
        box.descent = Math.max(box.descent, -bounds.yMin * scale)
      }
    }
    box.width = out.width * scale
    if (axis === 'vertical') box.ascent = out.size * scale
    box.italic = out.italicCorrection * scale
    return box
  }

  rule(x: number, y: number, w: number, h: number) {
    this.count()
    return { kind: 'rule' as const, x, y, w, h }
  }

  /** A straight stroke from (x1, y1) to (x2, y2), `thickness` thick, centred on that segment. */
  line(x1: number, y1: number, x2: number, y2: number, thickness: number) {
    this.count()
    return { kind: 'line' as const, x: x1, y: y1, w: x2 - x1, h: y2 - y1, thickness }
  }
}

/** Places `child` in `parent` at (x, y) (y down, child baseline), carrying its parts. Does not change metrics. */
export function place(parent: Box, child: Box, x: number, y: number, ctx: Ctx): void {
  parent.kids.push({ box: child, x, y })
  if (ctx.wantParts) {
    ctx.spend(child.parts.length)
    for (const p of child.parts) parent.parts.push({ ...p, x: p.x + x, y: p.y + y })
  }
}

/** Places a drawn decoration (fence, rule box, radical sign…) and records it as a part named `name`. */
export function decorate(parent: Box, name: string, child: Box, x: number, y: number, ctx: Ctx): void {
  place(parent, child, x, y, ctx)
  if (ctx.wantParts) parent.parts.push({ path: name, x, y, width: child.width, ascent: child.ascent, descent: child.descent })
}

/** Names a laid-out row as a slot: adds a part for the slot and prefixes its inner parts with `name/`. */
export function asSlot(name: string, row: Box, ctx: Ctx): Box {
  if (ctx.wantParts) {
    ctx.spend(row.parts.length)
    row.parts = [{ path: name, x: 0, y: 0, width: row.width, ascent: row.ascent, descent: row.descent }, ...row.parts.map(p => ({ ...p, path: `${name}/${p.path}` }))]
  }
  return row
}

/** Sets a box's extents from its children (baseline at 0) and own draws, keeping width as given. */
export function fitVertical(box: Box): void {
  let ascent = 0, descent = 0
  for (const kid of box.kids) {
    ascent = Math.max(ascent, kid.box.ascent - kid.y)
    descent = Math.max(descent, kid.box.descent + kid.y)
  }
  for (const d of box.draws) if (d.kind === 'rule') {
    ascent = Math.max(ascent, -d.y)
    descent = Math.max(descent, d.y + d.h)
  }
  box.ascent = ascent
  box.descent = descent
}

export const child = (style: Style, change: Partial<Style>): Style => ({ ...style, ...change })
export const smaller = (style: Style, by = 1): Style['level'] => Math.min(2, style.level + by) as Style['level']
