import { describe, expect, it } from 'vitest'
import { bottomLimit, paperHit } from '../src/components/xlsx/pivot/paperHit'

const px = (style: object, side: 't' | 'r' | 'b' | 'l') => Number.parseFloat((style as Record<string, string>)[`--ov-hit-${side}`]!)
const layer = { width: 1000, height: 600 }

describe('paperHit: the coarse-pointer hit area of a paper header control (S3-R9)', () => {
  it('grows a small control to 44 x 44, centred when there is room', () => {
    const hit = paperHit({ x: 100, y: 100, width: 30, height: 20 }, layer)
    expect([px(hit, 't'), px(hit, 'r'), px(hit, 'b'), px(hit, 'l')]).toEqual([12, 7, 12, 7])
  })

  it('leaves a side that is already 44 alone', () => {
    const hit = paperHit({ x: 100, y: 100, width: 62, height: 24 }, layer)
    expect([px(hit, 'l'), px(hit, 'r')]).toEqual([0, 0])
    expect(px(hit, 't') + px(hit, 'b')).toBe(20)
  })

  it('takes the rest from the side with room when a neighbour is close', () => {
    const hit = paperHit({ x: 100, y: 100, width: 48, height: 25 }, layer, { bottom: 130 })
    expect(px(hit, 'b')).toBe(5)
    expect(px(hit, 't')).toBe(14)
  })

  it('stops at the neighbours and the layer edges even when 44 does not fit', () => {
    const hit = paperHit({ x: 100, y: 10, width: 48, height: 25 }, layer, { bottom: 40 })
    expect(px(hit, 't')).toBe(10)
    expect(px(hit, 'b')).toBe(5)
  })

  it('cuts the area back (a negative reach) from a neighbour the drawn box already overlaps', () => {
    const hit = paperHit({ x: 687, y: 314, width: 62, height: 24 }, layer, { right: 736 })
    expect(px(hit, 'r')).toBe(-13)
    expect(px(hit, 'l')).toBe(0)
  })
})

describe('bottomLimit: the nearest control drawn below a header control', () => {
  const control = { x: 100, y: 50, width: 60, height: 20 }
  it('is the top of the nearest box below that shares a column with the control', () => {
    expect(bottomLimit(control, [{ x: 0, y: 90, width: 120, height: 5 }, { x: 140, y: 76, width: 40, height: 5 }, { x: 300, y: 72, width: 40, height: 5 }])).toBe(76)
  })
  it('ignores boxes above or overlapping the control and is unbounded with none below', () => {
    expect(bottomLimit(control, [{ x: 100, y: 0, width: 60, height: 20 }, { x: 100, y: 60, width: 60, height: 20 }])).toBeUndefined()
  })
  it('keeps a 25%-zoom Timeline level select off the period bar right under it (PR #134 review)', () => {
    const level = { x: 200, y: 66, width: 19, height: 5 }
    const hit = paperHit(level, layer, { bottom: bottomLimit(level, [{ x: 150, y: 76, width: 80, height: 4.33 }]) })
    expect(level.y + level.height + px(hit, 'b')).toBeLessThanOrEqual(76)
  })
})
