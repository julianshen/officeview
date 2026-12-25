import { expect, it } from 'vitest'
import { Parser } from '../src/worker/vba/parser'
import { LIMIT, MacroError, Tag, type Syntax } from '../src/worker/vba/syntax'

const bytes = (source: string) => new TextEncoder().encode(source)
const parse = (...lines: string[]) => new Parser().module(bytes(`Sub Main()\n${lines.join('\n')}\nEnd Sub`))
const failure = (...lines: string[]) => {
  try { parse(...lines) } catch (error) {
    if (error instanceof MacroError) return `${error.name} ${error.feature}`
    throw error
  }
  return 'accepted'
}
// Statements of the given tag in source order.
const all = (s: Syntax, tag: Tag) => {
  const out: number[] = []
  for (let id = s.first; id; id = s.next[id]) if (s.tag[id] === tag) out.push(id)
  return out
}
const refs = (s: Syntax) => {
  const out: number[] = []
  for (let id = 1; id <= s.nodes; id++) if (s.tag[id] === Tag.WithRef) out.push(id)
  return out
}
const text = (s: Syntax, id: number) => s.raw(s.token[id])

it.each(['Next', 'Next cell', 'NEXT CELL'])('links For Each to %s', next => {
  const s = parse('For Each cell In Range("A1:B2")', 'n = n + 1', next)
  const [each] = all(s, Tag.Each), [end] = all(s, Tag.Next)
  expect([s.tag[s.a[each]], text(s, s.a[each])]).toEqual([Tag.Name, 'cell'])
  expect([s.tag[s.b[each]], text(s, s.a[s.b[each]])]).toEqual([Tag.Call, 'Range'])
  expect([s.jump[each], s.a[end], s.depth[each]]).toEqual([end, each, 1])
})

it('takes a bare array name as the source', () => {
  const s = parse('For Each item In amounts', 'Next item'), [each] = all(s, Tag.Each)
  expect([s.tag[s.b[each]], text(s, s.b[each])]).toEqual([Tag.Name, 'amounts'])
})

it('matches Next through nested For and For Each blocks', () => {
  const s = parse('For i = 1 To 2', 'For Each c In a', 'For j = 1 To 2', 'Next j', 'Next c', 'Next i')
  const [i, j] = all(s, Tag.For), [c] = all(s, Tag.Each)
  expect(all(s, Tag.Next).map(id => s.a[id])).toEqual([j, c, i])
  expect(s.depth[c]).toBe(2)
})

it('links a With receiver and its members', () => {
  const s = parse('With Range("A1")', '.Value = .Value + 1', '.ClearContents', 'Call .ClearContents', 'End With')
  const [start] = all(s, Tag.With), [end] = all(s, Tag.EndWith)
  expect([s.tag[s.a[start]], s.jump[start], s.a[end], s.depth[start]]).toEqual([Tag.Call, end, start, 1])
  expect(refs(s).map(id => [s.a[id], text(s, id)])).toEqual(Array(4).fill([start, '.']))
  const target = s.a[all(s, Tag.Assign)[0]]
  expect([s.tag[target], text(s, target), s.tag[s.a[target]]]).toEqual([Tag.Member, 'Value', Tag.WithRef])
  expect(all(s, Tag.Invoke).map(id => s.tag[s.a[id]])).toEqual([Tag.Member, Tag.Member])
})

it('allows a leading dot wherever an operand is allowed', () => {
  const s = parse('With ActiveSheet', 'n = -.Cells(.Row, (.Column)).Value2 * .Scale', 'If Not .Visible Then', 'MsgBox .Name', 'End If',
    'For Each c In .Range("A1:A2")', 'Next', 'End With')
  const [start] = all(s, Tag.With)
  expect(refs(s).map(id => s.a[id])).toEqual(Array(7).fill(start))
})

it('resolves each leading dot to the nearest open With', () => {
  const s = parse('With ActiveSheet', '.A = 1', 'With .Range("A1")', '.B = 2', 'With .Font', '.C = 3', 'End With', '.D = 4', 'End With', '.E = 5', 'End With')
  const [outer, middle, inner] = all(s, Tag.With)
  // Source order is A, middle receiver, B, inner receiver, C, D, E.
  expect(refs(s).map(id => s.a[id])).toEqual([outer, outer, middle, middle, inner, middle, outer])
  expect([outer, middle, inner].map(id => s.depth[id])).toEqual([1, 2, 3])
  expect(all(s, Tag.EndWith).map(id => s.a[id])).toEqual([inner, middle, outer])
})

it('finds the outer With across other blocks', () => {
  const s = parse('With a', 'If ok Then', 'With b', 'End With', 'ElseIf .X Then', '.Y = 1', 'End If', 'End With', 'With c', '.Z = 1', 'End With')
  const [a, , c] = all(s, Tag.With)
  expect(refs(s).map(id => s.a[id])).toEqual([a, a, c])
})

it('gives every block kind its own lexical level', () => {
  const s = parse('For Each c In a', 'Select Case n', 'Case 1', 'With c', 'For Each d In b', 'Next', 'End With', 'End Select', 'Next')
  const [c, d] = all(s, Tag.Each)
  expect([c, all(s, Tag.Select)[0], all(s, Tag.With)[0], d].map(id => s.depth[id])).toEqual([1, 2, 3, 4])
})

it.each<[string, string[], Tag, number]>([
  ['Exit For leaves its For Each', ['For Each c In a', 'Exit For', 'Next'], Tag.Each, 1],
  ['Exit For crosses With, If and Select', ['For Each c In a', 'With c', 'If ok Then', 'Select Case n', 'Case 1', 'Exit For', 'End Select', 'End If', 'End With', 'Next'], Tag.Each, 1],
  ['Exit For stops at an inner For', ['For Each c In a', 'For i = 1 To 2', 'Exit For', 'Next', 'Next'], Tag.For, 1],
  ['Exit For stops at an inner For Each', ['For i = 1 To 2', 'For Each c In a', 'Exit For', 'Next', 'Next'], Tag.Each, 1],
  ['Exit For crosses Do', ['For Each c In a', 'Do While ok', 'Exit For', 'Loop', 'Next'], Tag.Each, 1],
  ['Exit Do counts both iterations', ['Do While ok', 'For Each c In a', 'With c', 'For i = 1 To 2', 'Exit Do', 'Next', 'End With', 'Next', 'Loop'], Tag.While, 2],
  ['Exit Do ignores outer iterations', ['For Each c In a', 'Do While ok', 'Exit Do', 'Loop', 'Next'], Tag.While, 0],
])('%s', (_name, lines, tag, unwind) => {
  const s = parse(...lines), [exit] = all(s, Tag.Exit)
  expect([s.tag[s.a[exit]], s.b[exit]]).toEqual([tag, unwind])
})

it('records Range only as a scalar local type', () => {
  const s = parse('Dim cell As Range'), [local] = all(s, Tag.Local)
  expect([text(s, local), s.raw(s.a[local]), s.word(s.b[local]), s.c[local]]).toEqual(['Dim', 'cell', 'range', 0])
})

it.each([
  'Sub F(ByVal c As Range)\nEnd Sub', 'Sub F(c As Range)\nEnd Sub', 'Sub F(Optional ByVal c As Range = 1)\nEnd Sub', 'Function F() As Range\nEnd Function',
])('refuses Range in the signature %j', source => {
  expect(() => new Parser().module(bytes(source))).toThrow('scalar type')
})

it.each<[string, string[]]>([
  ['MacroUnsupportedError scalar type', ['Dim c(1 To 2) As Range']],
  ['MacroUnsupportedError scalar type', ['Dim c As Worksheet']],
  ['MacroUnsupportedError scalar type', ['Dim c As Object']],
  ['MacroUnsupportedError scalar type', ['Dim c As Excel.Range']],
  ['MacroUnsupportedError scalar type', ['Dim c As New Range']],
  ['MacroUnsupportedError trailing syntax', ['Dim c As Range.Font']],
  ['MacroUnsupportedError statement', ['Set c = Range("A1")']],
  // For Each
  ['MacroSyntaxError in', ['For Each c', 'Next']],
  ['MacroSyntaxError in', ['For Each c = 1 To 2', 'Next']],
  ['MacroSyntaxError in', ['For Each c(1) In a', 'Next']],
  ['MacroSyntaxError in', ['For Each c.Value In a', 'Next']],
  ['MacroSyntaxError in', ['For Each c As Range In a', 'Next']],
  ['MacroSyntaxError =', ['For c In a', 'Next']],
  ['MacroSyntaxError identifier', ['For Each In a', 'Next']],
  ['MacroSyntaxError identifier', ['For Each .Value In a', 'Next']],
  ['MacroSyntaxError identifier', ['For Each c In', 'Next']],
  ['MacroSyntaxError identifier', ['Dim In As Long']],
  ['MacroUnsupportedError trailing syntax', ['For Each c In a Step 2', 'Next']],
  ['MacroSyntaxError parenthesis', ['For Each c In a, b', 'Next']],
  ['MacroUnsupportedError trailing syntax', ['For Each c In a', 'For Each d In b', 'Next d, c']],
  ['MacroSyntaxError Next variable', ['For Each c In a', 'Next d']],
  ['MacroSyntaxError Next variable', ['For i = 1 To 2', 'For Each c In a', 'Next i', 'Next c']],
  ['MacroSyntaxError unclosed block', ['For Each c In a']],
  ['MacroSyntaxError mismatched block', ['For Each c In a', 'Loop']],
  ['MacroSyntaxError mismatched block', ['For Each c In a', 'End With']],
  ['MacroSyntaxError mismatched block', ['For Each c In a', 'If ok Then', 'Next', 'End If']],
  ['MacroSyntaxError unmatched loop exit', ['For Each c In a', 'Exit Do', 'Next']],
  ['MacroSyntaxError unmatched loop exit', ['With a', 'Exit For', 'End With']],
  ['MacroSyntaxError identifier', ['Each c In a']],
  // With
  ['MacroSyntaxError identifier', ['With', 'End With']],
  ['MacroUnsupportedError trailing syntax', ['With New Thing', 'End With']],
  ['MacroSyntaxError parenthesis', ['With a, b', 'End With']],
  ['MacroSyntaxError unclosed block', ['With a']],
  ['MacroSyntaxError mismatched block', ['End With']],
  ['MacroSyntaxError mismatched block', ['With a', 'Next', 'End With']],
  ['MacroSyntaxError mismatched block', ['With a', 'If ok Then', 'End With', 'End If']],
  ['MacroSyntaxError mismatched block', ['If ok Then', 'With a', 'Else', 'End With', 'End If']],
  ['MacroSyntaxError misplaced Case', ['Select Case n', 'Case 1', 'With a', 'Case 2', 'End With', 'End Select']],
  ['MacroSyntaxError missing Case', ['Select Case n', 'With a', 'End With', 'End Select']],
  ['MacroUnsupportedError trailing syntax', ['With a', 'End With a']],
  ['MacroSyntaxError sub', ['Exit With']],
  // Leading dots
  ['MacroSyntaxError member outside With', ['.Value = 1']],
  ['MacroSyntaxError member outside With', ['n = .Value']],
  ['MacroSyntaxError member outside With', ['With .Range("A1")', 'End With']],
  ['MacroSyntaxError member outside With', ['With a', 'End With', '.Value = 1']],
  ['MacroSyntaxError member outside With', ['For Each c In .Cells', 'Next']],
  ['MacroSyntaxError member outside With', ['Helper .Value']],
  ['MacroSyntaxError member outside With', ['n = Range("A1") .Value']],
  ['MacroSyntaxError member outside With', ['With Range("A1") .Font', 'End With']],
  ['MacroSyntaxError identifier', ['With a', '. = 1', 'End With']],
  ['MacroSyntaxError identifier', ['With a', '..Value = 1', 'End With']],
  ['MacroSyntaxError identifier', ['With a', '.(1) = 1', 'End With']],
  ['MacroSyntaxError identifier', ['With a', 'n = .5', 'End With']],
  ['MacroUnsupportedError implicit argument', ['With a', 'Helper .Value', 'End With']],
  ['MacroUnsupportedError implicit argument', ['With a', 'Range("A1") .Value = 5', 'End With']],
  ['MacroForbiddenError saveas', ['With a', 'If False Then', '.SaveAs "x"', 'End If', 'End With']],
])('refuses with %s: %j', (expected, lines) => {
  expect(failure(...lines)).toBe(expected)
})

it('does not carry a With into the next procedure', () => {
  const source = 'Sub A()\nWith x\n.Y = 1\nEnd With\nEnd Sub\nSub B()\n.Y = 1\nEnd Sub'
  expect(() => new Parser().module(bytes(source))).toThrow('member outside With')
})

it.each([
  ['With', 'With a', 'End With'],
  ['For Each', 'For Each c In a', 'Next'],
])('bounds nested %s blocks', (_name, open, close) => {
  const nest = (n: number) => [...Array(n).fill(open), ...Array(n).fill(close)]
  expect(failure(...nest(LIMIT.depth))).toBe('accepted')
  expect(failure(...nest(LIMIT.depth + 1))).toBe('MacroLimitError block depth')
})

it('bounds long leading-dot chains and node counts', () => {
  expect(failure('With a', `n = ${'.b'.repeat(LIMIT.depth - 1)}`, 'End With')).toBe('accepted')
  expect(failure('With a', `n = ${'.b'.repeat(LIMIT.depth)}`, 'End With')).toBe('MacroLimitError expression depth')
  expect(failure('With a', ...Array(6000).fill('.b = .c'), 'End With')).toBe('MacroLimitError nodes')
})
