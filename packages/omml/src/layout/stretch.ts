/**
 * Stretchy glyphs (OpenType MATH `MathGlyphConstruction` / `GlyphAssembly`; MathML Core, "Shaping of the glyph
 * assembly"): the first size variant that covers the target, else an assembly whose extenders repeat the fewest times
 * that reach it, with overlaps spread evenly so the assembly is exactly the target, else the largest variant.
 */
import type { MathFont } from '../font/font.js'
import { LAYOUT_LIMITS, type LayoutRefusal } from './types.js'

/** Font units. `offset`: along the axis from the start (bottom for vertical, left for horizontal). */
export type StretchedGlyph = { parts: { glyphId: number; offset: number }[]; size: number; width: number; italicCorrection: number }

export function stretchGlyph(font: MathFont, glyphId: number, axis: 'vertical' | 'horizontal', target: number): StretchedGlyph | LayoutRefusal {
  const construction = axis === 'vertical' ? font.verticalConstruction(glyphId) : font.horizontalConstruction(glyphId)
  const single = (id: number, size: number): StretchedGlyph =>
    ({ parts: [{ glyphId: id, offset: 0 }], size, width: axis === 'vertical' ? font.advance(id) : size, italicCorrection: font.italicCorrection(id) })
  if (!construction || construction.variants.length === 0 && !construction.assembly) {
    const b = font.glyphBounds(glyphId)
    return single(glyphId, axis === 'vertical' ? (b ? b.yMax - b.yMin : 0) : font.advance(glyphId))
  }
  for (const v of construction.variants) if (v.advance >= target) return single(v.glyphId, v.advance)
  const assembly = construction.assembly
  if (!assembly || assembly.parts.length === 0) {
    const largest = construction.variants[construction.variants.length - 1]
    return single(largest.glyphId, largest.advance)
  }

  const overlapMin = font.minConnectorOverlap
  const parts = assembly.parts
  const extenders = parts.filter(p => p.extender)
  for (const p of extenders) {
    if (p.fullAdvance - overlapMin <= 0) return { refused: true, reason: 'bad-assembly', detail: `extender glyph ${p.glyphId} adds no length` }
  }
  const fixed = parts.filter(p => !p.extender)
  const base = fixed.reduce((sum, p) => sum + p.fullAdvance, 0) - Math.max(0, fixed.length - 1) * overlapMin
  const perRepeat = extenders.reduce((sum, p) => sum + p.fullAdvance - overlapMin, 0)
  let repeats = 0
  if (extenders.length > 0 && target > base) {
    // With r repeats there are fixed + r·extenders parts; once at least one part exists, each repeat adds perRepeat.
    repeats = fixed.length === 0 ? Math.max(1, Math.ceil((target + overlapMin) / perRepeat)) : Math.ceil((target - base) / perRepeat)
  }
  const count = fixed.length + repeats * extenders.length
  if (count > LAYOUT_LIMITS.assemblyParts) return { refused: true, reason: 'layout-too-large', detail: `assembly of ${count} parts` }
  if (count === 0) return single(glyphId, 0)

  const sequence: typeof parts = []
  for (const p of parts) {
    if (!p.extender) sequence.push(p)
    else for (let i = 0; i < repeats; i++) sequence.push(p)
  }
  for (let i = 1; i < sequence.length; i++) {
    const cap = Math.min(sequence[i - 1].endConnector, sequence[i].startConnector)
    if (cap < overlapMin) return { refused: true, reason: 'bad-assembly', detail: `a joint's connectors (${cap}) are shorter than minConnectorOverlap ${overlapMin}` }
  }
  const total = sequence.reduce((sum, p) => sum + p.fullAdvance, 0)
  const overlaps = spreadOverlaps(sequence, overlapMin, total - target)
  const out: StretchedGlyph['parts'] = []
  let at = 0
  for (let i = 0; i < sequence.length; i++) {
    if (i > 0) at -= overlaps[i - 1]
    out.push({ glyphId: sequence[i].glyphId, offset: at })
    at += sequence[i].fullAdvance
  }
  const width = axis === 'vertical' ? Math.max(...sequence.map(p => font.advance(p.glyphId))) : at
  return { parts: out, size: at, width, italicCorrection: assembly.italicCorrection }
}

/**
 * Overlaps for each joint summing to `wanted` where the connectors allow: every joint gets at least `overlapMin`, at most
 * the shorter of its two connectors (checked by the caller to be at least `overlapMin`), and otherwise one common
 * level (water-filling).
 */
function spreadOverlaps(sequence: { startConnector: number; endConnector: number }[], overlapMin: number, wanted: number): number[] {
  const caps = sequence.slice(1).map((p, i) => Math.min(sequence[i].endConnector, p.startConnector))
  if (caps.length === 0) return []
  const at = (level: number) => caps.reduce((sum, cap) => sum + Math.min(cap, Math.max(overlapMin, level)), 0)
  if (at(overlapMin) >= wanted) return caps.map(() => overlapMin)
  const top = Math.max(...caps)
  if (at(top) <= wanted) return caps
  let lo = overlapMin, hi = top
  for (let i = 0; i < 60; i++) {
    const mid = (lo + hi) / 2
    if (at(mid) < wanted) lo = mid
    else hi = mid
  }
  return caps.map(cap => Math.min(cap, Math.max(overlapMin, hi)))
}
