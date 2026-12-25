import { expect, it } from 'vitest'
import { Parser } from '../src/worker/vba/parser'
import { MacroError, Tag } from '../src/worker/vba/syntax'

const parse = (body: string) => new Parser().module(new TextEncoder().encode(`Sub Main()\n${body}\nEnd Sub`))
const first = (body: string) => {
  const s = parse(body)
  return { s, id: s.next[s.first] }
}
const bounds = (declaration: string) => {
  const { s, id } = first(declaration), out: number[][] = []
  expect(s.tag[id]).toBe(Tag.Local)
  for (let d = s.c[id]; d; d = s.next[d]) {
    expect(s.tag[d]).toBe(Tag.Dimension)
    out.push([s.a[d], s.b[d]])
  }
  return out
}
const failure = (body: string) => {
  try { parse(body) } catch (error) {
    if (error instanceof MacroError) return `${error.name} ${error.feature}`
    throw error
  }
  return 'accepted'
}

it.each([
  ['Dim a(1 To 3) As Long', [[1, 3]]],
  ['Dim a(-2 To 2, 1 To 4) As Long', [[-2, 2], [1, 4]]],
  ['Dim a(0 To 0) As Long', [[0, 0]]],
  ['dim a ( - 5 to + 5 ) as long', [[-5, 5]]],
  ['Dim a(-2147483648 To -2147483648, 2147483647 To 2147483647) As Long',
    [[-2147483648, -2147483648], [2147483647, 2147483647]]],
  ['Dim a(0001 To 0002) As Long', [[1, 2]]],
  ['Dim a As Long', []],
])('records signed bounds of %s', (declaration, expected) => {
  expect(bounds(declaration)).toEqual(expected)
})

it.each(['Long', 'Double', 'Currency', 'String', 'Boolean', 'Variant'])('allows elements declared As %s', type => {
  const { s, id } = first(`Dim a(1 To 2) As ${type}`)
  expect([s.word(s.a[id]), s.word(s.b[id])]).toEqual(['a', type.toLowerCase()])
})

it.each([
  ['Dim a() As Long', 'MacroUnsupportedError dynamic array'],
  ['Dim a(5) As Long', 'MacroUnsupportedError array lower bound'],
  ['Dim a(1 To 2, 5) As Long', 'MacroUnsupportedError array lower bound'],
  ['Dim a(1 To 2, 1 To 2, 1 To 2) As Long', 'MacroUnsupportedError array dimensions'],
  ['Dim a(2 To 1) As Long', 'MacroSyntaxError reversed array bounds'],
  ['Dim a(1 To 2, -1 To -2) As Long', 'MacroSyntaxError reversed array bounds'],
  ['Dim a(1 To 2147483648) As Long', 'MacroUnsupportedError array bound'],
  ['Dim a(-2147483649 To 1) As Long', 'MacroUnsupportedError array bound'],
  ['Dim a(1 To 99999999999999999999) As Long', 'MacroUnsupportedError array bound'],
  ['Dim a(1 To 2.0) As Long', 'MacroUnsupportedError array bound'],
  ['Dim a(1 To 2@) As Long', 'MacroUnsupportedError array bound'],
  ['Dim a(1 To "2") As Long', 'MacroUnsupportedError array bound'],
  ['Dim a(1 To n) As Long', 'MacroUnsupportedError array bound'],
  ['Dim a(1 To Empty) As Long', 'MacroUnsupportedError array bound'],
  ['Dim a(1 To --2) As Long', 'MacroSyntaxError array bound'],
  ['Dim a(1 To 1 + 1) As Long', 'MacroSyntaxError )'],
  ['Dim a(1 To (2)) As Long', 'MacroSyntaxError array bound'],
  ['Dim a(1 To) As Long', 'MacroSyntaxError array bound'],
  ['Dim a(To 2) As Long', 'MacroUnsupportedError array bound'],
  ['Dim a(1 To 2,) As Long', 'MacroSyntaxError array bound'],
  ['Dim a(1 To 2 As Long', 'MacroSyntaxError )'],
  ['Dim a(1 To 2)', 'MacroSyntaxError as'],
  ['Dim a(1 To 2) As Object', 'MacroUnsupportedError scalar type'],
  ['Dim a(1 To 2) As Long, b As Long', 'MacroUnsupportedError trailing syntax'],
  ['ReDim a(1 To 2)', 'MacroUnsupportedError statement'],
  ['ReDim Preserve a(1 To 2)', 'MacroUnsupportedError statement'],
  ['Dim Erase As Long', 'MacroSyntaxError identifier'],
  ['Dim ReDim(1 To 3) As Long', 'MacroSyntaxError identifier'],
  ['Erase a', 'MacroUnsupportedError statement'],
])('refuses %s', (body, expected) => {
  expect(failure(body)).toBe(expected)
})

it('keeps an indexed assignment target as a call on a bare name', () => {
  const { s, id } = first('a(i, -1) = a(1, 2) + 1'), target = s.a[id]
  expect([s.tag[id], s.tag[target], s.tag[s.a[target]], s.word(s.token[s.a[target]])]).toEqual([Tag.Assign, Tag.Call, Tag.Name, 'a'])
  const subscript = s.b[target], second = s.next[subscript]
  expect([s.tag[subscript], s.tag[second], s.next[second]]).toEqual([Tag.Name, Tag.Unary, 0])
  expect(s.tag[s.b[id]]).toBe(Tag.Binary)
})

it('leaves comparisons on the right side of an indexed assignment', () => {
  const { s, id } = first('a(1) = b(1) = 2')
  expect([s.tag[s.a[id]], s.tag[s.b[id]]]).toEqual([Tag.Call, Tag.Binary])
})

it('parses LBound and UBound as ordinary calls', () => {
  const { s, id } = first('n = LBound(a) + UBound(a, 2)'), sum = s.b[id]
  expect([s.a[sum], s.b[sum]].map(c => [s.tag[c], s.word(s.token[s.a[c]])])).toEqual([[Tag.Call, 'lbound'], [Tag.Call, 'ubound']])
})

it.each([
  ['a() = 1', 'MacroUnsupportedError assignment target'],
  ['a(1)(2) = 1', 'MacroUnsupportedError indirect call'],
  ['(a)(1) = 1', 'MacroUnsupportedError grouped statement target'],
  ['x.a(1) = 1', 'MacroUnsupportedError assignment target'],
  ['a(1) + 1 = 2', 'MacroUnsupportedError statement'],
  ['a(, 1) = 1', 'MacroSyntaxError argument'],
  ['a(1,) = 1', 'MacroSyntaxError argument'],
  ['Let a(1) = 1', 'MacroUnsupportedError statement'],
])('refuses target %s', (body, expected) => {
  expect(failure(body)).toBe(expected)
})

it.each(['a() As Long', 'ByVal a() As Long', 'ByRef a() As Long', 'ByRef a(1 To 2) As Long'])('refuses array parameter %s', parameter => {
  expect(() => new Parser().module(new TextEncoder().encode(`Sub Main(${parameter})\nEnd Sub`))).toThrow('array parameter')
})
