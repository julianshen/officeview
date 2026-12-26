import { expect, it } from 'vitest'
import { Parser } from '../src/worker/vba/parser'
import { Tag } from '../src/worker/vba/syntax'

const parse = (body: string) => new Parser().module(new TextEncoder().encode('Sub Main()\n' + body + '\nEnd Sub'))

it('parses End as a range member after a dot, including in With', () => {
  const s = parse('With Range("A1")\nRange("B1").Value = .End(xlDown).Row + Range("A1").End(xlToRight).Column\nEnd With')
  const members = []
  for (let i = 1; i <= s.nodes; i++) if (s.tag[i] === Tag.Member) members.push(s.word(s.token[i]))
  expect(members).toEqual(['value', 'end', 'row', 'end', 'column'])
})

it.each(['Dim End As Long', 'x = End(xlUp)', 'x = Range("A1").If', 'With Range("A1")\nx = .Sub\nEnd With'])(
  'keeps reserved words unavailable in %s', body => {
    expect(() => parse(body)).toThrow('identifier')
  })
