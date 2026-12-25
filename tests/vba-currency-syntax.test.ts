import { expect, it } from 'vitest'
import { Parser } from '../src/worker/vba/parser'
import { MacroError, Tag } from '../src/worker/vba/syntax'

const parse = (body: string) => new Parser().module(new TextEncoder().encode(
  'Function Fee(ByVal cost As Currency) As Currency\nDim tax As Currency\n' + body + '\nEnd Function'))

it('retains the exact spelling of Currency amounts and distinguishes ordinary numeric literals', () => {
  const s = parse('tax = Round(cost * 0.0825@, 2)\nFee = tax + 10@')
  const tags = (tag: Tag) => Array.from({ length: s.nodes }, (_, i) => i + 1)
    .filter(i => s.tag[i] === tag).map(i => s.raw(s.token[i]))
  expect(tags(Tag.Currency)).toEqual(['0.0825@', '10@'])
  expect(tags(Tag.Number)).toEqual(['2'])
  expect(s.word(s.c[s.first])).toBe('currency')
  expect(s.word(s.b[s.b[s.first]])).toBe('currency')
})

it('allows signed currency ranges and comparisons in a Select Case', () => {
  parse('Select Case cost\nCase -1.25@ To +2@, Is > 3.5@\nFee = CCur(1)\nEnd Select')
})

it.each(['.5@', '1.@', '2@@', '1.00001@', '12 @', '1e2@', '2@x', '2@.5', 'cost@', '9'.repeat(65) + '@'])(
  'refuses unsupported or malformed notation %s', amount => {
    expect(() => parse('Fee = ' + amount)).toThrow(MacroError)
  })
