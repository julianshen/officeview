/**
 * `ssty` (script style) alternates from GSUB: the lookups of every `ssty` feature, in lookup order, type 3
 * (alternate) and type 1 (single), with type 7 extensions unwrapped. Level 1 takes alternate 0 and level 2
 * alternate 1, clamped to what exists. The first lookup that maps a glyph wins.
 */
import { readCoverage } from './coverage.js'
import { FontReadError, type Reader } from './reader.js'

export function readSsty(gsub: Reader | undefined): Map<number, [number, number]> {
  const out = new Map<number, [number, number]>()
  if (!gsub) return out
  const featureList = gsub.u16(6), lookupList = gsub.u16(8)
  const lookups = new Set<number>()
  const features = gsub.u16(featureList)
  for (let i = 0; i < features; i++) {
    const record = featureList + 2 + i * 6
    if (gsub.tag(record) !== 'ssty') continue
    const feature = featureList + gsub.u16(record + 4)
    const count = gsub.u16(feature + 2)
    for (let k = 0; k < count; k++) lookups.add(gsub.u16(feature + 4 + k * 2))
  }
  const lookupCount = gsub.u16(lookupList)
  for (const index of [...lookups].sort((a, b) => a - b)) {
    if (index >= lookupCount) throw new FontReadError(`ssty lookup ${index} of ${lookupCount}`)
    const lookup = lookupList + gsub.u16(lookupList + 2 + index * 2)
    const type = gsub.u16(lookup)
    const subtables = gsub.u16(lookup + 4)
    for (let s = 0; s < subtables; s++) {
      let sub = lookup + gsub.u16(lookup + 6 + s * 2)
      let kind = type
      if (kind === 7) {
        kind = gsub.u16(sub + 2)
        sub += gsub.u32(sub + 4)
      }
      const format = gsub.u16(sub)
      const coverage = readCoverage(gsub, sub + gsub.u16(sub + 2))
      for (const [glyph, cov] of coverage) {
        if (out.has(glyph)) continue
        if (kind === 3 && format === 1) {
          if (cov >= gsub.u16(sub + 4)) continue
          const set = sub + gsub.u16(sub + 6 + cov * 2)
          const count = gsub.u16(set)
          if (!count) continue
          const first = gsub.u16(set + 2)
          out.set(glyph, [first, count > 1 ? gsub.u16(set + 4) : first])
        } else if (kind === 1 && format === 1) {
          const target = (glyph + gsub.i16(sub + 4)) & 0xffff
          out.set(glyph, [target, target])
        } else if (kind === 1 && format === 2) {
          if (cov >= gsub.u16(sub + 4)) continue
          const target = gsub.u16(sub + 6 + cov * 2)
          out.set(glyph, [target, target])
        } else throw new FontReadError(`ssty lookup type ${kind} format ${format}`)
      }
    }
  }
  return out
}
