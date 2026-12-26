import { expect, it } from 'vitest'
import { Parser } from '../src/worker/vba/parser'
import { MacroError, ParamMode, Tag, Token, type Syntax } from '../src/worker/vba/syntax'

const parse = (source: string) => new Parser().module(new TextEncoder().encode(source))
const sub = (body: string) => `Sub Main()\n${body}\nEnd Sub`
const first = (body: string) => {
  const s = parse(sub(body))
  return { s, id: s.next[s.first] }
}
const refusal = (source: string) => {
  try { parse(source) } catch (error) {
    if (error instanceof MacroError) return { name: `${error.name} ${error.feature}`, text: source.slice(error.start, error.end) }
    throw error
  }
  return { name: 'accepted', text: '' }
}
const failure = (body: string) => refusal(sub(body)).name
const date = (s: Syntax, id: number) => {
  expect([s.tag[id], s.type[s.token[id]]]).toEqual([Tag.Date, Token.Date])
  return [s.a[id], s.b[id], s.c[id]]
}

it.each<[string, number[]]>([
  ['#1/2/2020#', [2020, 1, 2]], ['#01/02/2020#', [2020, 1, 2]], ['#1/02/2020#', [2020, 1, 2]], ['#12/31/9999#', [9999, 12, 31]],
  ['#1/1/0100#', [100, 1, 1]], ['#2/29/2024#', [2024, 2, 29]], ['#2/29/2000#', [2000, 2, 29]], ['#2/28/1900#', [1900, 2, 28]],
  ['#4/30/2025#', [2025, 4, 30]], ['#8/31/2025#', [2025, 8, 31]],
])('stores the fields of %s', (literal, fields) => {
  const { s, id } = first(`d = ${literal}`)
  expect(date(s, s.b[id])).toEqual(fields)
  expect(s.raw(s.token[s.b[id]])).toBe(literal)
})

it.each([
  '#2/29/2023#', '#2/29/1900#', '#2/29/2100#', '#2/30/2024#', '#4/31/2025#', '#6/31/2025#', '#9/31/2025#', '#11/31/2025#', '#1/32/2025#',
  '#0/1/2025#', '#1/0/2025#', '#13/1/2025#', '#31/12/2025#', '#1/1/0099#', '#1/1/0000#',
])('refuses the date value %s', literal => {
  const expected = { name: 'MacroUnsupportedError date value', text: literal }
  expect(refusal(sub(`d = ${literal}`))).toEqual(expected)
  expect(refusal(sub(`Select Case d\nCase ${literal}\nEnd Select`))).toEqual(expected)
  expect(refusal(`Sub Main(Optional ByVal d As Date = ${literal})\nEnd Sub`)).toEqual(expected)
  expect(refusal(sub(`If False Then\nd = ${literal}\nEnd If`))).toEqual(expected)
})

it.each([
  '#1/2/20#', '#1/2/202#', '#1/2/20200#', '#001/2/2020#', '#1/002/2020#', '#1/2#', '#2020#', '#2020/1/2#', '#2020-01-02#', '#1-2-2020#',
  '#1.2.2020#', '# 1/2/2020#', '#1/2/2020 #', '#1 / 2 / 2020#', '#Jan 2, 2020#', '#2 January 2020#', '#1/2/2020 10:30:00 AM#', '#10:30#',
  '#12:00:00 AM#', '#-1/2/2020#', '#/2/2020#', '#1//2020#', '#1/2/2020', '#1/2/', '#', '##', '#１/2/2020#',
])('refuses the literal form %s', literal => {
  expect(refusal(sub(`d = ${literal}`))).toEqual({ name: 'MacroUnsupportedError date literal', text: '#' })
})

it('does not read a date past the end of its line or module', () => {
  expect(failure('d = #1/2/\n2020#')).toBe('MacroUnsupportedError date literal')
  const parser = new Parser()
  const encode = (source: string) => new TextEncoder().encode(source)
  parser.module(encode(sub('d = #1/2/2020#')))
  expect(() => parser.module(encode('Sub Other()\nd = #1/2/20'))).toThrow('date literal')
})

it.each(['x# = 1', 'x_# = 1', 'x = 1#', 'x = 1.5#', '#If True Then', '#Const x = 1', '#1/2/2020#', 'x = 1#1/2/2020#'])('keeps suffixes and directives refused: %s', body => {
  expect(failure(body)).toBe('MacroUnsupportedError character')
})

it('leaves dates in strings and comments alone', () => {
  const { s, id } = first('s = "#2/30/2020#" \' #13/99/2020#')
  expect(s.tag[s.b[id]]).toBe(Tag.Text)
})

it('declares Date wherever a scalar type is allowed', () => {
  const s = parse('Function Due(ByVal a As Date, b As Date, Optional ByVal c As Date = #3/4/2025#) As Date\nDim x As Date\nDim y(1 To 2) As Date\nDim z() As date\nEnd Function')
  const proc = s.first, types = [s.c[proc]], modes = []
  for (let p = s.b[proc]; p; p = s.next[p]) { types.push(s.b[p]); modes.push(s.flags[p]) }
  const c = s.next[s.next[s.b[proc]]]
  expect(date(s, s.c[c])).toEqual([2025, 3, 4])
  const kinds = []
  for (let id = s.next[proc]; id !== s.jump[proc]; id = s.next[id]) { types.push(s.b[id]); kinds.push(s.tag[s.c[id]]) }
  expect(types.map(t => s.word(t))).toEqual(Array(7).fill('date'))
  expect(modes).toEqual([ParamMode.ByVal, ParamMode.ByRef, ParamMode.Optional])
  expect(kinds).toEqual([0, Tag.Dimension, Tag.Dynamic])
})

it('takes a date default for an Optional Variant and still requires one for Date', () => {
  const s = parse('Sub Main(Optional ByVal v As Variant = #1/2/2020#)\nEnd Sub')
  expect(date(s, s.c[s.b[s.first]])).toEqual([2020, 1, 2])
  expect(refusal('Sub Main(Optional ByVal d As Date)\nEnd Sub').name).toBe('MacroUnsupportedError typed Optional without default')
  expect(refusal('Sub Main(Optional ByVal d As Date = -#1/2/2020#)\nEnd Sub').name).toBe('MacroSyntaxError numeric Optional default')
  expect(refusal('Sub Main(Optional ByVal d As Date = #1/2/2020# + 1)\nEnd Sub').name).toBe('MacroSyntaxError )')
})

it('uses dates as operands and arguments', () => {
  const { s, id } = first('ok = d + 1 >= #1/2/2020# And Due(#3/4/2025#, 2) < #5/6/2030#')
  const and = s.b[id], left = s.a[and], right = s.b[and]
  expect([and, left, right].map(n => s.raw(s.token[n]))).toEqual(['And', '>=', '<'])
  expect(date(s, s.b[left])).toEqual([2020, 1, 2])
  expect(date(s, s.b[s.a[right]])).toEqual([2025, 3, 4])
  expect(s.raw(s.token[s.next[s.b[s.a[right]]]])).toBe('2')
  expect(date(s, s.b[right])).toEqual([2030, 5, 6])
  // The fields are numbers, not child nodes. The binder decides on the sign.
  const signed = first('d = -#1/2/2020#')
  const unary = signed.s.b[signed.id]
  expect(signed.s.tag[unary]).toBe(Tag.Unary)
  expect(date(signed.s, signed.s.a[unary])).toEqual([2020, 1, 2])
})

it('parses single, compared and ranged Case dates', () => {
  const { s, id } = first('Select Case d\nCase #1/2/2020#, Is >= #3/4/2025#, #5/6/2026# To #7/8/2027#\nEnd Select')
  const one = s.a[s.next[id]], two = s.next[one], three = s.next[two]
  expect([date(s, s.a[one]), s.b[one], s.c[one]]).toEqual([[2020, 1, 2], 0, 0])
  expect([date(s, s.a[two]), s.b[two], s.raw(s.c[two])]).toEqual([[2025, 3, 4], 0, '>='])
  expect([date(s, s.a[three]), date(s, s.b[three]), s.c[three], s.next[three]]).toEqual([[2026, 5, 6], [2027, 7, 8], 0, 0])
})

it.each([
  ['Case #1/2/2020# To 5', 'MacroUnsupportedError mixed Case range'],
  ['Case 1 To #1/2/2020#', 'MacroUnsupportedError mixed Case range'],
  ['Case -1 To #1/2/2020#', 'MacroUnsupportedError mixed Case range'],
  ['Case "a" To #1/2/2020#', 'MacroSyntaxError numeric range'],
  ['Case #1/2/2020# To "a"', 'MacroSyntaxError numeric Case literal'],
  ['Case -#1/2/2020#', 'MacroSyntaxError numeric Case literal'],
  ['Case #1/2/2020# To -#1/2/2020#', 'MacroSyntaxError numeric Case literal'],
  ['Case #1/2/2020# + 1', 'MacroUnsupportedError trailing syntax'],
])('refuses %s', (clause, expected) => {
  expect(failure(`Select Case d\n${clause}\nEnd Select`)).toBe(expected)
})

it.each([
  ['Dim a(#1/2/2020# To 3) As Long', 'MacroUnsupportedError array bound'],
  ['Dim a(1 To #1/2/2020#) As Long', 'MacroUnsupportedError array bound'],
  ['d = #1/2/2020# #1/2/2020#', 'MacroUnsupportedError trailing syntax'],
  ['d = #1/2/2020#5', 'MacroUnsupportedError trailing syntax'],
  ['Helper #1/2/2020#', 'MacroUnsupportedError trailing syntax'],
  // Left to the binder, like a member of a number or string literal.
  ['d = #1/2/2020#.Year', 'accepted'],
  ['Dim d As Time', 'MacroUnsupportedError scalar type'],
])('handles %s', (body, expected) => {
  expect(failure(body)).toBe(expected)
})
