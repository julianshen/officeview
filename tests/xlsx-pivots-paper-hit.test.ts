import { describe, expect, it } from 'vitest'
import { paperHit } from '../src/components/xlsx/pivot/paperHit'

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
