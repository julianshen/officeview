import { expect, it } from 'vitest'
import { Parser } from '../src/worker/vba/parser'
import { MacroError, Tag } from '../src/worker/vba/syntax'

const parse = (source: string) => new Parser().module(new TextEncoder().encode(source))
const fn = (parameters: string, body = 'F = 1') =>
  parse(`Function F(${parameters}) As Variant\nDim v As Variant\n${body}\nEnd Function`)
const failure = (run: () => unknown) => {
  try { run() } catch (error) {
    if (error instanceof MacroError) return `${error.name} ${error.feature}`
    throw error
  }
  return 'accepted'
}

it('records Variant locals, ByVal parameters and function returns', () => {
  const s = fn('ByVal x As Variant'), param = s.b[s.first], local = s.next[s.first]
  expect(s.word(s.c[s.first])).toBe('variant')
  expect([s.word(s.a[param]), s.word(s.b[param]), s.flags[param], s.c[param]]).toEqual(['x', 'variant', 0, 0])
  expect([s.tag[local], s.word(s.b[local])]).toEqual([Tag.Local, 'variant'])
})

it('links trailing optional parameters to their default literals', () => {
  const s = fn('ByVal a As Long, Optional ByVal b As Variant, Optional ByVal c As Long = 2, ' +
    'Optional ByVal d As Double = -1.5, Optional ByVal e As Currency = +2.50@, ' +
    'Optional ByVal f As String = "a, b", Optional ByVal g As Boolean = True, Optional ByVal h As Variant = "x"')
  const seen: unknown[] = []
  for (let p = s.b[s.first]; p; p = s.next[p]) {
    const id = s.c[p], signed = s.tag[id] === Tag.Unary, literal = signed ? s.a[id] : id
    seen.push([s.word(s.a[p]), s.flags[p], id && s.tag[literal],
      id && (signed ? s.raw(s.token[id]) : '') + s.raw(s.token[literal])])
  }
  expect(seen).toEqual([
    ['a', 0, 0, 0], ['b', 1, 0, 0], ['c', 1, Tag.Number, '2'], ['d', 1, Tag.Number, '-1.5'],
    ['e', 1, Tag.Currency, '+2.50@'], ['f', 1, Tag.Text, '"a, b"'], ['g', 1, Tag.Boolean, 'True'],
    ['h', 1, Tag.Text, '"x"'],
  ])
})

it('recognizes an explicit Empty reset without allowing Empty as an identifier', () => {
  const s = fn('', 'v = Empty')
  expect(s.tag[s.b[s.next[s.next[s.first]]]]).toBe(Tag.Empty)
  expect(() => fn('', 'Dim Empty As Long')).toThrow(MacroError)
})

it('parses IsMissing and IsEmpty as ordinary calls', () => {
  const s = fn('Optional ByVal x As Variant', 'If IsMissing(x) Or IsEmpty(v) Then\nF = 0\nEnd If')
  const calls = Array.from({ length: s.nodes }, (_, i) => i + 1)
    .filter(i => s.tag[i] === Tag.Call).map(i => s.word(s.token[s.a[i]]))
  expect(calls.sort()).toEqual(['isempty', 'ismissing'])
})

it.each([
  ['Optional ByVal x As Long', 'typed Optional without default'],
  ['Optional ByVal x As Variant, ByVal y As Long', 'required parameter after Optional'],
  ['Optional x As Variant', 'ByRef parameter'],
  ['Optional ByRef x As Variant', 'ByRef parameter'],
  ['ByVal Optional x As Variant', ''],
  ['ParamArray x As Variant', 'ByRef parameter'],
  ['ByVal x', ''],
  ['Optional ByVal x = 2', ''],
  ['ByVal x As Object', 'scalar type'],
  ['ByVal x As Long = 2', ''],
  ['Optional ByVal x As Long =', ''],
  ['Optional ByVal x As Long = 1 + 2', ''],
  ['Optional ByVal x As Long = --2', ''],
  ['Optional ByVal x As Boolean = -True', ''],
  ['Optional ByVal x As Variant = Empty', 'Optional default'],
  ['Optional ByVal x As Long = Abs(2)', 'Optional default'],
  ['Optional ByVal x As Variant,', ''],
  ['Optional ByVal x As Variant,, Optional ByVal y As Variant', ''],
])('refuses parameter list %s', (parameters, feature) => {
  const result = failure(() => fn(parameters))
  expect(result).not.toBe('accepted')
  expect(result).toContain(feature)
})

it.each(['F = G(, 2)', 'F = G(1, , 2)', 'F = G(1,)', 'F = G(x:=1)', 'Dim w'])('refuses %s', body => {
  expect(failure(() => fn('Optional ByVal x As Variant', body))).not.toBe('accepted')
})
