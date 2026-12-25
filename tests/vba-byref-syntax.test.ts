import { expect, it } from 'vitest'
import { Parser } from '../src/worker/vba/parser'
import { MacroError, ParamMode, Syntax, Tag } from '../src/worker/vba/syntax'

const parse = (source: string) => new Parser().module(new TextEncoder().encode(source))
const helper = (parameters: string) => parse(`Private Sub Helper(${parameters})\nEnd Sub`)
const failure = (run: () => unknown) => {
  try { run() } catch (error) {
    if (error instanceof MacroError) return `${error.name} ${error.feature}`
    throw error
  }
  return 'accepted'
}
const parameters = (s: Syntax) => {
  const out: unknown[] = []
  for (let p = s.b[s.first]; p; p = s.next[p]) out.push([s.word(s.a[p]), s.word(s.b[p]), s.flags[p]])
  return out
}
/** Direct arguments of the outer call in the only statement, as [text, grouped]. */
const passed = (statement: string) => {
  const s = parse(`Sub Main()\n${statement}\nEnd Sub`), i = s.next[s.first]
  const call = s.tag[i] === Tag.Assign ? s.b[i] : s.a[i], out: unknown[] = []
  expect(s.tag[call]).toBe(Tag.Call)
  for (let a = s.b[call]; a; a = s.next[a]) out.push([s.tag[a] === Tag.Name ? s.word(s.token[a]) : Tag[s.tag[a]], s.flags[a]])
  return out
}

it('records the passing mode of every parameter', () => {
  expect(parameters(helper('ByRef a As Long, b As Variant, ByVal c As Currency, byref d As String, e As Boolean, Optional ByVal f As Double = 1'))).toEqual([
    ['a', 'long', ParamMode.ByRef], ['b', 'variant', ParamMode.ByRef], ['c', 'currency', ParamMode.ByVal],
    ['d', 'string', ParamMode.ByRef], ['e', 'boolean', ParamMode.ByRef], ['f', 'double', ParamMode.Optional],
  ])
})

it.each([
  ['Optional x As Long = 1', 'MacroUnsupportedError ByRef parameter'],
  ['Optional ByRef x As Variant', 'MacroUnsupportedError ByRef parameter'],
  ['ParamArray x() As Variant', 'MacroUnsupportedError ByRef parameter'],
  ['ByRef a As Long, ParamArray x() As Variant', 'MacroUnsupportedError ByRef parameter'],
  ['ByRef ParamArray x() As Variant', 'MacroSyntaxError'],
  ['x', 'MacroSyntaxError as'],
  ['ByRef x', 'MacroSyntaxError as'],
  ['ByRef x As Object', 'MacroUnsupportedError scalar type'],
  ['ByRef x() As Long', 'MacroUnsupportedError array parameter'],
  ['ByRef ByVal x As Long', 'MacroSyntaxError identifier'],
  ['ByVal ByRef x As Long', 'MacroSyntaxError identifier'],
  ['ByRef Optional x As Variant', 'MacroSyntaxError identifier'],
  ['ByRef x As Long = 1', 'MacroSyntaxError'],
  ['x As Long,', 'MacroSyntaxError identifier'],
  ['Optional ByVal a As Variant, ByRef b As Long', 'MacroSyntaxError required parameter after Optional'],
  ['Optional ByVal a As Variant, b As Long', 'MacroSyntaxError required parameter after Optional'],
])('refuses parameter list %s', (list, expected) => {
  expect(failure(() => helper(list))).toContain(expected)
})

it.each([
  ['Call Helper(x)', [['x', 0]]],
  ['Call Helper(x, x)', [['x', 0], ['x', 0]]],
  ['Call Helper((x), y)', [['x', 1], ['y', 0]]],
  ['Call Helper(((x)))', [['x', 1]]],
  ['Call Helper(x + 1, (x + 1), -x)', [['Binary', 0], ['Binary', 0], ['Unary', 0]]],
  ['Call Helper(Other(x), (Other(x)))', [['Call', 0], ['Call', 0]]],
  ['r = Helper(x)', [['x', 0]]],
  ['r = Helper((x))', [['x', 1]]],
  ['Helper (x)', [['x', 1]]],
  ['Helper(x)', [['x', 1]]],
])('marks grouped names in %s', (statement, expected) => {
  expect(passed(statement)).toEqual(expected)
})

it.each([
  'Call (Helper)(x)', 'Call (Helper(x))', '(x) = 1', 'x = (Helper)(v)',
  'Helper(x, y)', 'Dim ParamArray As Long',
])('rejects ambiguous targets or invalid declarations in %s', statement => {
  expect(() => parse(`Sub Main()\n${statement}\nEnd Sub`)).toThrow(MacroError)
})
