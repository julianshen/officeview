import { describe, it, expect } from 'vitest'
import { gridPick } from '../src/components/xlsx/MacroSheet'
import { WorkbookSnapshot } from '../src/xlsx/vba/overlay'
import { GRID_PICK, Wire } from '../src/worker/vba/wire'
import { OfficePackage } from '../src/core/zip'
import { parseXlsx } from '../src/xlsx/parse'
import { businessWorkbook } from './helpers/vba-workbook'
import type { GridSelectionPart } from '../src/xlsx/view/contracts'

const part = (): GridSelectionPart => ({
  rows: { kind: 'intervals', intervals: [{ r0: 4, r1: 7 }] }, cols: [{ c0: 10, c1: 20 }],
})

describe('frozen worksheet selection', () => {
  it('copies the active source cell and inclusive bounds into the procedure snapshot', async () => {
    const from = part()
    const pick = gridPick(6, 15, from)
    const expected = [7, 16, 5, 11, 8, 21]
    from.cols[0].c0 = 15
    expect(pick).toEqual(expected)
    const sheet = new WorkbookSnapshot(await parseXlsx(await OfficePackage.load(await businessWorkbook())))
    const w = new Wire(new Uint8Array(4096))
    sheet.encode(w, new Map(), 1, pick)
    w.finish()
    const input = new Wire(w.bytes, true)
    expect(input.uint()).toBe(2)
    expect(input.uint()).toBe(GRID_PICK | 1)
    expect(expected.map(() => input.uint())).toEqual(expected)
    // Snapshot cells remain in workbook order even when Orders is active.
    expect(input.text(128)).toBe('Data')
    expect(() => sheet.encode(new Wire(new Uint8Array(4096)), new Map(), 1, [9,16,5,11,8,21])).toThrow()
  })

  it('never infers a rectangle around fragmented, opaque or invalid selections', () => {
    expect(gridPick(4, 10)).toBeUndefined()
    expect(gridPick(4, 10, { ...part(), cols: [{c0:10,c1:10},{c0:12,c1:20}] })).toBeUndefined()
    expect(gridPick(4, 10, { ...part(), rows: {kind:'intervals', intervals:[{r0:4,r1:4},{r0:7,r1:7}]} })).toBeUndefined()
    expect(gridPick(4, 10, { ...part(), rows: {kind:'list',r0:4,r1:7,rows:new Uint32Array([4,7])} })).toBeUndefined()
    expect(gridPick(8, 10, part())).toBeUndefined()
    expect(gridPick(4, 9, part())).toBeUndefined()
    expect(gridPick(4.5, 10, part())).toBeUndefined()
  })

  it('bounds the selection independently of the worksheet dimensions', () => {
    const last = { rows: {kind:'intervals' as const, intervals:[{r0:1048575,r1:1048575}]}, cols:[{c0:12288,c1:16383}] }
    expect(gridPick(1048575,16383,last)).toEqual([1048576,16384,1048576,12289,1048576,16384])
    last.cols[0].c0--
    expect(gridPick(1048575,16383,last)).toBeUndefined()
  })
})
