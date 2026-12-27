import { expect, it } from 'vitest'
import { growRegion } from '../src/worker/vba/rangeGeometry'

// Independent, deliberately slow reference. Expand to include every
// populated neighbor of the rectangle, then rescan the whole grid.
function envelope(mask: number, anchor: number) {
  let top = Math.floor(anchor / 3), left = anchor % 3, bottom = top, right = left
  for (;;) {
    const area = (bottom - top + 1) * (right - left + 1)
    for (let i = 0; i < 9; i++) {
      if (!(mask & (1 << i))) continue
      const row = Math.floor(i / 3), col = i % 3
      if (row < top - 1 || row > bottom + 1 || col < left - 1 || col > right + 1) continue
      top = Math.min(top, row)
      bottom = Math.max(bottom, row)
      left = Math.min(left, col)
      right = Math.max(right, col)
    }
    if (area === (bottom - top + 1) * (right - left + 1)) return [top + 1, left + 1, bottom + 1, right + 1]
  }
}

it('finds the same occupied region from every filled anchor on every 3 by 3 grid', () => {
  const scratch = new Int32Array(8)
  for (let mask = 1; mask < 512; mask++) for (let i = 0; i < 9; i++) {
    if (!(mask & (1 << i))) continue
    const r = 1 + Math.floor(i / 3), c = 1 + i % 3
    const rect = Int32Array.of(r, c, r, c)
    growRegion(rect, scratch, 3, 3, (row, col) => !!(mask & (1 << ((row - 1) * 3 + col - 1))), () => {})
    expect([...rect]).toEqual(envelope(mask, i))
  }
})

it('bounds the number of visits along a tall, narrow region', () => {
  const rect = Int32Array.of(2048, 2, 2048, 2)
  let visits = 0
  growRegion(rect, new Int32Array(8), 1048576, 16384, (row, col) => {
    visits++
    return col === 2 && row <= 4096
  }, () => {})
  expect([...rect]).toEqual([1, 2, 4096, 2])
  expect(visits).toBeLessThan(4096 * 6)
})
