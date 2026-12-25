import { expect, it } from 'vitest'
import { Parser } from '../src/worker/vba/parser'
import { LIMIT, MacroError, Tag, type Syntax } from '../src/worker/vba/syntax'

const parse = (body: string) => new Parser().module(new TextEncoder().encode(`Sub Main()\n${body}\nEnd Sub`))
const first = (body: string) => {
  const s = parse(body)
  return { s, id: s.next[s.first] }
}
const failure = (body: string) => {
  try { parse(body) } catch (error) {
    if (error instanceof MacroError) return `${error.name} ${error.feature}`
    throw error
  }
  return 'accepted'
}
// Prefix form, so that operand order and grouping are visible.
const show = (s: Syntax, id: number): string => {
  const text = s.raw(s.token[id])
  switch (s.tag[id]) {
    case Tag.Binary: return `(${text} ${show(s, s.a[id])} ${show(s, s.b[id])})`
    case Tag.Unary: return `(${text} ${show(s, s.a[id])})`
    case Tag.WithRef: return 'With'
    case Tag.Member: return `${show(s, s.a[id])}.${text}`
    case Tag.Call: {
      const args: string[] = []
      for (let a = s.b[id]; a; a = s.next[a]) args.push(show(s, a))
      return `${show(s, s.a[id])}[${args.join(', ')}]`
    }
    default: return text
  }
}
const bounds = (s: Syntax, id: number) => {
  const out: string[][] = []
  for (let d = s.b[id]; d; d = s.next[d]) {
    expect(s.tag[d]).toBe(Tag.Bounds)
    out.push([show(s, s.a[d]), show(s, s.b[d])])
  }
  return out
}

it.each(['Long', 'Double', 'Currency', 'String', 'Boolean', 'Variant'])('declares a dynamic array As %s', type => {
  const { s, id } = first(`Dim a() As ${type}`), dynamic = s.c[id]
  expect([s.tag[id], s.raw(s.a[id]), s.word(s.b[id])]).toEqual([Tag.Local, 'a', type.toLowerCase()])
  expect([s.tag[dynamic], s.a[dynamic], s.b[dynamic], s.next[dynamic]]).toEqual([Tag.Dynamic, 0, 0, 0])
})

it.each<[string, number, string[][]]>([
  ['ReDim a(1 To 3)', 0, [['1', '3']]],
  ['ReDim Preserve a(1 To 3)', 1, [['1', '3']]],
  ['redim preserve A ( 0 to 0 )', 1, [['0', '0']]],
  ['ReDim a(-2 To n, 1 To 4)', 0, [['(- 2)', 'n'], ['1', '4']]],
  ['ReDim a(lo + 1 To hi * 2 - 1)', 0, [['(+ lo 1)', '(- (* hi 2) 1)']]],
  ['ReDim a(1 To (n + 1) * 2, (lo) To (hi))', 0, [['1', '(* (+ n 1) 2)'], ['lo', 'hi']]],
  ['ReDim a(LBound(b, 1) To UBound(b, 2), 1 To Size(1, Size(2, n)))', 0, [['LBound[b, 1]', 'UBound[b, 2]'], ['1', 'Size[1, Size[2, n]]']]],
  ['ReDim a(1 To Count())', 0, [['1', 'Count[]']]],
  ['ReDim a(1 To Range("A1:A5").Rows.Count)', 0, [['1', 'Range["A1:A5"].Rows.Count']]],
  // Order and value are runtime checks for expressions.
  ['ReDim a(2 To 1)', 0, [['2', '1']]],
])('parses %s', (body, preserve, expected) => {
  const { s, id } = first(body)
  expect([s.tag[id], s.word(s.a[id]), s.flags[id]]).toEqual([Tag.ReDim, 'a', preserve])
  expect(bounds(s, id)).toEqual(expected)
})

it('resolves a leading dot inside a bound', () => {
  const { s, id } = first('With Range("A1:A5")\nReDim a(1 To .Rows.Count)\nEnd With')
  const redim = s.next[id]
  expect(bounds(s, redim)).toEqual([['1', 'With.Rows.Count']])
})

it('parses Erase and continues with the next statement', () => {
  const { s, id } = first('Erase a\nReDim a(1 To 2)\na(1) = 5')
  expect([s.tag[id], s.raw(s.a[id]), s.b[id]]).toEqual([Tag.Erase, 'a', 0])
  const redim = s.next[id], assign = s.next[redim]
  expect([s.tag[redim], s.tag[assign], show(s, s.a[assign])]).toEqual([Tag.ReDim, Tag.Assign, 'a[1]'])
})

it.each([
  // Declarations
  ['Dim a() As Range', 'MacroUnsupportedError scalar type'],
  ['Dim a() As Object', 'MacroUnsupportedError scalar type'],
  ['Dim a()', 'MacroSyntaxError as'],
  ['Dim a()() As Long', 'MacroSyntaxError as'],
  ['Dim a(,) As Long', 'MacroSyntaxError array bound'],
  ['Dim a() As Long, b() As Long', 'MacroUnsupportedError trailing syntax'],
  ['Dim a As Long()', 'MacroUnsupportedError trailing syntax'],
  ['Dim a(1 To n) As Long', 'MacroUnsupportedError array bound'],
  ['Dim Preserve As Long', 'MacroSyntaxError identifier'],
  // ReDim bounds
  ['ReDim a(5)', 'MacroUnsupportedError array lower bound'],
  ['ReDim a(n + 1)', 'MacroUnsupportedError array lower bound'],
  ['ReDim a(F(1, 2))', 'MacroUnsupportedError array lower bound'],
  ['ReDim a(1 To 2, 5)', 'MacroUnsupportedError array lower bound'],
  ['ReDim a(5, 1 To 2)', 'MacroUnsupportedError array lower bound'],
  ['ReDim a(1 To 2, 1 To 2, 1 To 2)', 'MacroUnsupportedError array dimensions'],
  ['ReDim a()', 'MacroSyntaxError argument'],
  ['ReDim a(1 To)', 'MacroSyntaxError argument'],
  ['ReDim a(To 2)', 'MacroSyntaxError identifier'],
  ['ReDim a(1 To 2,)', 'MacroSyntaxError argument'],
  ['ReDim a(, 1 To 2)', 'MacroSyntaxError argument'],
  ['ReDim a(1 To , 1 To 2)', 'MacroSyntaxError argument'],
  ['ReDim a(1 To 2 To 3)', 'MacroSyntaxError )'],
  ['ReDim a(1 2)', 'MacroSyntaxError to'],
  ['ReDim a(1 To 2', 'MacroSyntaxError )'],
  ['ReDim a(1 To F(2)', 'MacroSyntaxError )'],
  ['ReDim a(1 To F(2', 'MacroSyntaxError unclosed parenthesis'],
  ['ReDim a((1 To 2))', 'MacroSyntaxError unclosed parenthesis'],
  ['ReDim a(1 To (2, 3))', 'MacroSyntaxError group'],
  ['ReDim a(1 To 2))', 'MacroUnsupportedError trailing syntax'],
  ['ReDim a(1 To 2 +)', 'MacroSyntaxError argument'],
  ['ReDim a(1 To .Count)', 'MacroSyntaxError member outside With'],
  // ReDim targets and lists
  ['ReDim a(1 To 2), b(1 To 2)', 'MacroUnsupportedError multiple arrays'],
  ['ReDim Preserve a(1 To 2), b(1 To 2)', 'MacroUnsupportedError multiple arrays'],
  ['ReDim a(1 To 3) As Long', 'MacroUnsupportedError ReDim type'],
  ['ReDim a(1 To 2) As Long, b(1 To 2)', 'MacroUnsupportedError ReDim type'],
  ['ReDim a(1 To 2) = 1', 'MacroUnsupportedError trailing syntax'],
  ['ReDim a(1 To 2)(1 To 2)', 'MacroUnsupportedError trailing syntax'],
  ['ReDim', 'MacroSyntaxError identifier'],
  ['ReDim Preserve', 'MacroSyntaxError identifier'],
  ['ReDim Preserve(1 To 2)', 'MacroSyntaxError identifier'],
  ['ReDim Preserve Preserve a(1 To 2)', 'MacroSyntaxError identifier'],
  ['ReDim a', 'MacroSyntaxError ('],
  ['ReDim a Preserve (1 To 2)', 'MacroSyntaxError ('],
  ['ReDim x.a(1 To 2)', 'MacroSyntaxError ('],
  ['ReDim (a)(1 To 2)', 'MacroSyntaxError identifier'],
  ['ReDim Shell(1 To 2)', 'MacroForbiddenError shell'],
  // Erase
  ['Erase', 'MacroSyntaxError identifier'],
  ['Erase a, b', 'MacroUnsupportedError multiple arrays'],
  ['Erase a()', 'MacroUnsupportedError trailing syntax'],
  ['Erase a(1)', 'MacroUnsupportedError trailing syntax'],
  ['Erase x.a', 'MacroUnsupportedError trailing syntax'],
  ['Erase (a)', 'MacroSyntaxError identifier'],
])('refuses %s', (body, expected) => {
  expect(failure(body)).toBe(expected)
})

it.each([
  ['a comma', 'n = 1, 2'], ['a closing parenthesis', 'n = 1)'], ['a For limit list', 'For i = 1 To 2, 3\nNext'],
])('still refuses %s after an ordinary expression', (_name, body) => {
  expect(failure(body)).toBe('MacroSyntaxError parenthesis')
})

it('refuses arrays at module level and in a return type', () => {
  const module = (source: string) => () => new Parser().module(new TextEncoder().encode(source))
  expect(module('ReDim a(1 To 2)\n')).toThrow('module declaration')
  expect(module('Dim a() As Long\n')).toThrow('module declaration')
  expect(module('Function F() As Long()\nEnd Function')).toThrow('trailing syntax')
})

it('bounds expression depth and nodes', () => {
  const nested = (n: number) => `ReDim a(1 To ${'F('.repeat(n)}1${')'.repeat(n)})`
  expect(failure(nested(LIMIT.depth - 1))).toBe('accepted')
  expect(failure(nested(LIMIT.depth + 1))).toBe('MacroLimitError operator depth')
  expect(failure(Array(6000).fill('ReDim a(1 To 2)').join('\n'))).toBe('MacroLimitError nodes')
})
