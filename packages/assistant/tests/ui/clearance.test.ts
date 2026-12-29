/** Where the pencil button goes when the viewer has controls in its corner. */
import { describe, expect, it } from 'vitest'
import { liftOver, type Box } from '../../src/ui/clearance'

const box = (left: number, top: number, right: number, bottom: number): Box => ({ left, top, right, bottom })
/** The button at rest in the corner of a 1300 x 800 box. */
const REST = box(1220, 720, 1284, 784)

describe('liftOver', () => {
  it('is 0 when nothing is in the corner', () => {
    expect(liftOver(REST, [], 0)).toBe(0)
    expect(liftOver(REST, [box(524, 744, 776, 792), box(1003, 212, 1288, 252)], 0)).toBe(0)
  })

  it('puts the button 8 px above a control it would cover', () => {
    expect(liftOver(REST, [box(1003, 748, 1288, 788)], 0)).toBe(784 - (748 - 8))
  })

  it('keeps going when the first step lands on another control: sheet tabs, then the zoom pill above them', () => {
    const tabs = box(1250, 740, 1290, 770), pill = box(1164, 683, 1288, 723)
    expect(liftOver(REST, [tabs, pill], 0)).toBe(784 - (683 - 8))
    expect(liftOver(REST, [pill, tabs], 0)).toBe(784 - (683 - 8))
  })

  it('does not move for a control that only touches its edge', () => {
    expect(liftOver(REST, [box(1100, 740, 1220, 770), box(1230, 784, 1280, 800)], 0)).toBe(0)
  })

  it('ignores a control that is not drawn', () => {
    expect(liftOver(REST, [box(1240, 740, 1240, 740)], 0)).toBe(0)
  })

  it('stays in the corner when there is no room above the controls', () => {
    expect(liftOver(REST, [box(1003, 748, 1288, 788)], 700)).toBe(0)
  })
})
