import { expect, it } from 'vitest'
import { filterCriterion, filterMatches } from '../src/worker/vba/sortFilter'

it('compares stored numbers at 15 significant digits without treating blanks as zero', () => {
  const samples = [-2, 0, 1.5, 2, null]
  for (const [input, mask] of [
    ['>=1.5', '00110'], ['>1.5', '00010'], ['<=0', '11000'], ['<-1', '10000'],
    ['=0', '01000'], ['<>0', '10110'], [1.5, '00100'], ['=+2', '00010'],
    ['=', '00001'], ['<>', '11110'],
  ] as const) {
    const test = filterCriterion(input)!
    expect(samples.map(n => +filterMatches(test, n)).join(''), String(input)).toBe(mask)
  }
})

// Excel for Mac 16.118.1 and Excel for the web, validation/vba-native/2027-01-01/V60.md.
it('ignores a rounding error in the stored number, as Excel does', () => {
  // The fifteenth digit still counts: 0.300000000000001 and 0.299999999999999 differ from 0.3.
  const samples = [0.1 + 0.2, 0.3, 0.3 - 1e-16, 0.300000000000001, 1.255, 0.299999999999999]
  for (const [input, mask] of [
    ['=0.3', '111000'], ['<>0.3', '000111'], ['>0.3', '000110'], ['>=0.3', '111110'],
    ['<0.3', '000001'], ['<=0.3', '111001'], [0.3, '111000'], ['>1.25', '000010'], [0.1 + 0.2, '111000'],
  ] as const) {
    const test = filterCriterion(input)!
    expect(samples.map(n => +filterMatches(test, n)).join(''), String(input)).toBe(mask)
  }
  expect(filterMatches(filterCriterion('=-0.3')!, -0.1 - 0.2)).toBe(true)
  expect(filterMatches(filterCriterion('<-0.3')!, -0.1 - 0.2)).toBe(false)
  expect(filterMatches(filterCriterion('=0')!, -0)).toBe(true)
  // Sixteen digits round to fifteen; fifteen are kept.
  expect(filterMatches(filterCriterion('>1000000000000000')!, 1000000000000001)).toBe(false)
  expect(filterMatches(filterCriterion('>100000000000000')!, 100000000000001)).toBe(true)
  for (const input of ['=0.3', '<>0.3']) for (const cell of ['0.3', true, null]) expect(filterMatches(filterCriterion(input)!, cell)).toBe(false)
})

it('preserves exact ASCII text and distinguishes blanks from spaces', () => {
  expect(filterMatches(filterCriterion('SKU-31')!, 'sku-31')).toBe(true)
  expect(filterMatches(filterCriterion('=')!, ' ')).toBe(false)
  expect(filterMatches(filterCriterion('<>')!, false)).toBe(true)
})

it.each(['', ' ', '2', '1e3', '=East', '<>West', '==1', '>=', '><', '=>7', '>= 7', ' <5',
  '>0 ', '>5%', '<1,000', '<1/2', '>$2', '>Jan 5', '>NaN', '>=Infinity', '>=1e3',
  '>1000000000000001', '>2*', '?#', 'False', '1/2/2026', '>' + '1'.repeat(255), Infinity,
])('refuses ambiguous or out-of-scope criteria %s', value => {
  expect(filterCriterion(value)).toBeUndefined()
})
