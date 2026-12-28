import { expect, it } from 'vitest'
import { filterCriterion, filterMatches } from '../src/worker/vba/sortFilter'

it('compares stored numbers without rounding values or treating blanks as zero', () => {
  const samples = [-2, 0, 1.5, 2, null]
  for (const [input, mask] of [
    ['>=1.5', '00110'], ['>1.5', '00010'], ['<=0', '11000'], ['<-1', '10000'],
    ['=0', '01000'], ['<>0', '10110'], [1.5, '00100'], ['=+2', '00010'],
    ['=', '00001'], ['<>', '11110'],
  ] as const) {
    const test = filterCriterion(input)!
    expect(samples.map(n => +filterMatches(test, n)).join(''), String(input)).toBe(mask)
  }
  expect(filterMatches(filterCriterion('>0.3')!, 0.1 + 0.2)).toBe(true)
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
