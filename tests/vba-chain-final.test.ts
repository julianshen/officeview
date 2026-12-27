import { describe, expect, it } from 'vitest'
import { OfficePackage } from '../src/core/zip'
import { ChainOp, Wire } from '../src/worker/vba/wire'
import { parseXlsx } from '../src/xlsx/parse'
import { planChain, type CellInfo, type Op } from '../src/xlsx/vba/chain'
import { WorkbookSnapshot } from '../src/xlsx/vba/overlay'
import { buildVbaCase, VBA_CASES } from './helpers/vba-cases'
import { addr, makeWorkbook, udfs } from './helpers/vba-lookup-plan'

const data: Record<string, CellInfo> = { A1: { value: 1 }, B1: { value: 2 }, C1: { value: 3 } }
const plan = (formula: string, cells: Record<string, CellInfo> = data) =>
  planChain(addr('H1'), makeWorkbook({ 0: { ...cells, H1: { formula, value: 0 } } }), udfs({ Fee: 0 }))
// Additive operations in evaluation order. A trailing ! marks the final one.
const signs = (ops: Op[]) => ops.flatMap(op => op.kind === '+' || op.kind === '-' ? op.kind + (op.final ? '!' : '') : []).join(' ')

describe('final worksheet addition and subtraction (V2)', () => {
  it.each([
    ['Fee(1)+2', '+!'],
    ['=Fee(1)-2', '-!'],
    ['=Fee(1) - 2 \t\r\n', '-!'],
    ['(Fee(1)+2)-3', '+ -!'],
    ['Fee(1)+2-3', '+ -!'],
    ['Fee(1)-2+3', '- +!'],
    ['Fee(1)-(2+3)', '+ -!'],
    ['2*3+Fee(1)', '+!'],
    ['Fee(1)-2*3', '-!'],
    ['Fee(1)--2', '-!'],
    ['-Fee(1)+2', '+!'],
    ['Fee(1+2)-3', '+ -!'],
    ['Fee(1)-Fee(2+3)', '+ -!'],
  ])('marks only the last operation of the whole formula in %s', (formula, expected) => {
    const { ops } = plan(formula).cells.at(-1)!
    expect(signs(ops)).toBe(expected)
    expect(ops.at(-1)).toMatchObject({ final: true })
  })

  it.each([
    ['(Fee(1)-2)', '-'],
    ['((Fee(1)+2)-3)', '+ -'],
    ['-(Fee(1)-2)', '-'],
    ['(Fee(1)-2)*3', '-'],
    ['2*(Fee(1)+3)', '+'],
    ['Fee(1+2)', '+'],
    ['Fee(1,2-3)', '-'],
    ['ROUND(Fee(1)+2,1-1)', '+ -'],
    ['SUMPRODUCT(A1:B1,B1:C1)/(Fee(1)+2)', '+'],
    ['Fee(1)*2', ''],
    ['-Fee(1)', ''],
  ])('marks no grouped, nested or non-additive result in %s', (formula, expected) => {
    expect(signs(plan(formula).cells.at(-1)!.ops)).toBe(expected)
  })

  it('never marks the additions inside SUM', () => {
    const cells = { ...data, G1: { formula: 'Fee(1)', value: 0 } }
    for (const [formula, expected] of [
      ['SUM(A1:C1,G1)', '+ + +'], ['(SUM(A1:C1,G1))', '+ + +'],
      ['SUM(A1:B1,G1)-3', '+ + -!'], ['G1+SUM(A1:C1)', '+ + +!'],
    ]) expect(signs(plan(formula, cells).cells.at(-1)!.ops), formula).toBe(expected)
  })

  it('decides separately for every formula cell in the chain', () => {
    const chain = plan('F1-G1', { ...data, F1: { formula: 'Fee(1)+2', value: 0 }, G1: { formula: '(A1-B1)', value: 0 } })
    expect(chain.cells.map(({ ops }) => signs(ops))).toEqual(['+!', '-', '-!'])
  })

  it.each(['Fee(1)+', 'Fee(1)+2)', 'Fee(1)+2 3', 'Fee(1)+2,'])('still refuses malformed %s', formula => {
    expect(() => plan(formula)).toThrow('MacroUnsupportedError')
  })

  it('sends distinct codes for ordinary and final operations', async () => {
    expect([ChainOp.FinalAdd, ChainOp.FinalSubtract]).toEqual([19, 20])
    const fee = VBA_CASES.find(c => c.id === 'F13-ordinary')!
    const doc = await parseXlsx(await OfficePackage.load(await buildVbaCase(fee)))
    const codes = (formula: string) => {
      doc.sheets[0].rows[1].cells[4].formula = formula
      const w = new Wire(new Uint8Array(4096))
      new WorkbookSnapshot(doc).reviewChain({ sheet: 0, row: 1, col: 4 }, new Map(), [{ name: fee.entry, index: 0, fn: true }]).encode(w)
      w.finish()
      const r = new Wire(w.bytes, true)
      expect(r.uint()).toBe(1)
      const found: ChainOp[] = []
      for (let left = r.uint(); left > 0; left--) {
        const op = r.uint()
        if (op === ChainOp.Number) r.value()
        else if (op === ChainOp.Call) { r.uint(); r.text(); r.uint() }
        else found.push(op)
      }
      r.done()
      return found
    }
    expect(codes('AddFee(1)+2')).toEqual([19])
    expect(codes('(AddFee(1)+2)-3')).toEqual([ChainOp.Add, 20])
    expect(codes('((AddFee(1)-2)+3)')).toEqual([ChainOp.Subtract, ChainOp.Add])
  })
})
