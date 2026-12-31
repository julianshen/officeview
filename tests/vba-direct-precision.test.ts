import { expect, it } from 'vitest'
import { OfficePackage } from '../src/core/zip'
import { parseXlsx } from '../src/xlsx/parse'
import { WorkbookSnapshot } from '../src/xlsx/vba/overlay'
import { ChainOp, Wire } from '../src/worker/vba/wire'
import { literalBook } from './helpers/vba-literal'

const output = { sheet: 0, row: 1, col: 1 }
const choices = [{ name: 'Gap', fn: true, index: 0 }]
const empty = new Map()
async function snapshot(args: string) {
  const bytes = await literalBook(args)
  return new WorkbookSnapshot(await parseXlsx(await OfficePackage.load(bytes)))
}

it('uses the worksheet precision of a typed constant for both direct and planned calls', async () => {
  const s = await snapshot('4503599627370496')
  const w = new Wire(new Uint8Array(1024))
  s.reviewChain(output, empty, choices).encode(w)
  w.finish()
  const r = new Wire(w.bytes, true)
  expect([r.uint(), r.uint(), r.uint()]).toEqual([1, 2, ChainOp.Number])
  expect(r.value()).toBe(4503599627370490)
  expect(s.formula(output, empty)?.args).toEqual([4503599627370490])
})

it('applies a sign after truncation, counting neither leading zeroes nor a decimal point', async () => {
  const s = await snapshot('-4503599627370496,+0004503599627370496,0.001234567890123459,-0.1234567890123459')
  expect(s.formula(output, empty)?.args).toEqual([
    -4503599627370490, 4503599627370490, 0.00123456789012345, -0.123456789012345,
  ])
})

it('preserves text, Booleans, saved numeric cells and earlier writes in direct calls', async () => {
  const s = await snapshot('A2,"4503599627370496",FALSE,TRUE')
  expect(s.formula(output, empty)?.args).toEqual([4503599627370496, '4503599627370496', false, true])
  const overlay = new Map([['0/1/0', { sheet: 0, row: 1, col: 0, value: 0.1 + 0.2 }]])
  expect(s.formula(output, overlay)?.args[0]).toBe(0.30000000000000004)
})

it.each(['9007199254740992', '-9007199254740992', '0.' + '0'.repeat(400) + '1',
  '0.' + '0'.repeat(323) + '24703282292062328'])('refuses unsafe magnitudes and underflow (%#)', async arg => {
  const s = await snapshot(arg)
  expect(s.formula(output, empty)).toBeUndefined()
  expect(() => s.reviewChain(output, empty, choices)).toThrow('numeric precision')
})

it('accepts a long representation of zero without opening exponent or expression syntax', async () => {
  expect((await snapshot('0.' + '0'.repeat(400))).formula(output, empty)?.args).toEqual([0])
  for (const token of ['1e3', '1.', '.2', '2+3', '--1']) {
    expect((await snapshot(token)).formula(output, empty)).toBeUndefined()
  }
})
