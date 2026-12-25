/**
 * Visual order by embedding level (UAX #9 rule L2). Import-safe: no HarfBuzz and no bidi tables, so layout code can
 * order a line's pieces without loading the shaping engine.
 */

/** Something with a resolved embedding level, in logical order. */
export interface Leveled { level: number }

/** `items` in visual order, left to right: from the highest level down to the lowest odd one, each stretch at or above it is reversed. */
export function visualOrder<T extends Leveled>(items: readonly T[]): T[] {
  const order = items.slice()
  let highest = 0, lowestOdd = Infinity
  for (const item of order) {
    highest = Math.max(highest, item.level)
    if (item.level & 1) lowestOdd = Math.min(lowestOdd, item.level)
  }
  for (let level = highest; level >= lowestOdd; level--) {
    for (let i = 0; i < order.length; i++) {
      if (order[i].level < level) continue
      let end = i
      while (end + 1 < order.length && order[end + 1].level >= level) end++
      for (let a = i, b = end; a < b; a++, b--) { const swap = order[a]; order[a] = order[b]; order[b] = swap }
      i = end
    }
  }
  return order
}
