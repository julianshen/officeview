import { describe, expect, it } from 'vitest'
import { evaluateFormula, evaluateFormulaInternal } from '../src/xlsx/formula/evaluator'
import { translateSharedFormula } from '../src/xlsx/formula/shared'
import { parseFormula } from '../src/xlsx/formula/parser'
import controls from '../validation/vba-native/2026-12-27/precision.json'

describe('Excel worksheet arithmetic', () => {
  const residual = 5.551115123125783e-17
  for (const { cell, original, raw } of controls.results) {
    if (/A[12]\b/.test(original)) continue // references covered by the workbook checks
    it('matches Excel 16.118.1 at ' + cell, () => {
      expect(evaluateFormulaInternal(original)).toBe(Number(raw))
    })
  }

  it('distinguishes the root operation from intermediate, grouped and nested arithmetic', () => {
    for (const [expr, result] of [
      ['(0.1+0.2)+(-0.3)', 0], ['(0.1+0.2)-0.3  ', 0],
      ['((0.1+0.2)-0.3)', residual], ['(0.1+0.2)-0.3+0', residual],
      ['ABS((0.1+0.2)-0.3)', residual], ['((0.1+0.2)-0.3)*2', residual * 2],
    ] as const) {
      expect(evaluateFormulaInternal(parseFormula(expr)), expr).toBe(result)
    }
  })

  it('preserves grouping when a shared formula is moved and reparsed', () => {
    for (const [expr, want] of [['(0.1+0.2)-A1', 0], ['((0.1+0.2)-A1)', residual]] as const) {
      const { ast, formula } = translateSharedFormula(expr, 1, 0)
      expect(formula).toContain('B1')
      for (const input of [ast, formula]) expect(evaluateFormulaInternal(input, { getCellValue: () => 0.3 })).toBe(want)
    }
  })

  it('rounds signed amounts, ties, negative places and fractional digits', () => {
    for (const [expr, want] of [
      ['ROUND(4.35*100,-1)', 440], ['ROUND(-4.35*100,-1)', -440],
      ['ROUNDUP(-12.341,2)', -12.35], ['ROUNDDOWN(-12.349,2)', -12.34],
      ['ROUNDUP(125,-1.5)', 130], ['ROUNDDOWN(125,-1)', 120],
      ['ROUNDUP(1E-300,15)', 1e-15], ['ROUNDDOWN(1E-300,15)', 0],
      ['ROUNDUP(1,1000)', 1], ['ROUNDUP(1,-1000)', '#NUM!'], ['ROUNDDOWN(1,-1000)', 0],
      ['ROUNDUP(1/0,1)', '#DIV/0!'], ['ROUNDDOWN(1,"no")', '#VALUE!'], ['ROUNDUP(1)', '#VALUE!'],
    ] as const) expect(evaluateFormula(expr), expr).toBe(want)
  })
})

it('shortens typed constants before arithmetic and keeps the exponent', () => {
  expect(evaluateFormulaInternal('4503599627370496')).toBe(4503599627370490)
  expect(evaluateFormulaInternal('1.999999999999999')).toBe(1.99999999999999)
  expect(evaluateFormulaInternal('0.000001234567890123459e20')).toBe(123456789012345)
  expect(evaluateFormulaInternal('1.00000000000001E-15')).toBe(1.00000000000001e-15)
  expect(evaluateFormulaInternal('INT(4.35*100)')).toBe(435)
  expect(evaluateFormulaInternal('INT(2-1E-15)')).toBe(2)
  expect(evaluateFormulaInternal('INT(2-1E-14)')).toBe(1)
})
