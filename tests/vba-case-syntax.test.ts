// Syntax fixtures only: no interpreter, binding, viewer or execution hooks.
// Assertions use statement order, existing tags, jump direction and error spans,
// never the names of the Select Case nodes.
import { describe, expect, it } from 'vitest'
import { Parser } from '../src/worker/vba/parser'
import { LIMIT, MacroError, Syntax, Tag } from '../src/worker/vba/syntax'

const bytes = (text: string) => new TextEncoder().encode(text)
const sub = (...body: string[]) => 'Sub Reconcile()\n' + body.join('\n') + '\nEnd Sub'
const parse = (text: string) => new Parser().module(bytes(text))
const select = (...clauses: string[]) => sub('Select Case n', ...clauses, 'End Select')
function chain(s: Syntax) {
  const list: number[] = []
  for (let n = s.first; n; n = s.next[n]) list.push(n)
  return list
}
function forward(s: Syntax) {
  const ids = chain(s), at = new Map(ids.map((id, i) => [id, i]))
  for (const [i, id] of ids.entries()) if (s.jump[id]) expect(at.get(s.jump[id])).toBeGreaterThan(i)
  return ids
}
function shape(s: Syntax, id: number): unknown {
  const tag = s.tag[id], value = s.word(s.token[id]) || s.raw(s.token[id])
  if (tag === Tag.Binary) return [value, shape(s, s.a[id]), shape(s, s.b[id])]
  if (tag === Tag.Unary) return [value, shape(s, s.a[id])]
  if (tag === Tag.Member) return ['.', shape(s, s.a[id]), value]
  if (tag === Tag.Call) {
    const args: unknown[] = []
    for (let arg = s.b[id]; arg; arg = s.next[arg]) args.push(shape(s, arg))
    return ['call', shape(s, s.a[id]), ...args]
  }
  return value
}
const shapes = (s: Syntax, tag: Tag) => Array.from({ length: s.nodes }, (_, i) => i + 1).filter(id => s.tag[id] === tag).map(id => shape(s, id))
function refused(source: string) {
  try { parse(source) } catch (error) { expect(error).toBeInstanceOf(MacroError); return error as MacroError }
  throw new Error('accepted invalid syntax')
}
function rejected(source: string, first: string, last = first, nth = 0) {
  const error = refused(source)
  if (!first) return error
  const open = source.split(first, nth + 1).join(first).length
  expect(open).toBeGreaterThanOrEqual(0)
  const close = source.indexOf('\n', source.indexOf(last, open))
  const from = bytes(source.slice(0, open)).length, to = bytes(source.slice(0, close < 0 ? source.length : close + 1)).length
  expect(error.module).toBe(0)
  expect(error.end).toBeGreaterThan(error.start)
  expect(error.start).toBeGreaterThanOrEqual(from)
  expect(error.end).toBeLessThanOrEqual(to)
  return error
}

describe('VBA Select Case syntax (D1)', () => {
  it.each([
    'Case 1', 'Case -1', 'Case +2', 'Case 1.5', 'Case -0.25', 'Case 0', 'Case "A"', 'Case ""', 'Case True', 'Case False',
    'Case 1, 2, 3', 'Case -1, "A", True', 'Case 1 To 5', 'Case -3 To -1', 'Case 0.5 To 1.5', 'Case 5 To 1',
    'Case Is = 1', 'Case Is <> 1', 'Case Is < 1', 'Case Is <= 1', 'Case Is > 1', 'Case Is >= 1', 'Case Is >= -2',
    'Case 1, 2 To 4, Is > 6', 'case 1 TO 5', 'Case Is=1',
  ])('accepts the clause %j', clause => {
    expect(forward(parse(select(clause)))).toHaveLength(5)
  })

  it.each(['n', 'Flag', 'n + 1', '(n)', '-n', 'Not Flag', 'Amount * Rate / 2', '"A" & "B"', 'Cells(1, 2).Value2'])('parses the selector %j with the expression parser', selector => {
    const s = parse(sub('Select Case ' + selector, 'Case 1', 'Case 2', 'Case Else', 'End Select', 'n = 1'))
    const ids = forward(s)
    expect(ids).toHaveLength(8)
    for (const id of ids.slice(1, 5)) expect(s.jump[id]).toBeGreaterThan(0)
    expect(s.a[ids[1]]).toBeGreaterThan(0)
    if (selector === '"A" & "B"') expect(shapes(s, Tag.Text)).toEqual(['"A"', '"B"'])
  })

  it('links every clause forward and keeps selectors as expressions', () => {
    const s = parse(sub('Select Case n + 1', 'Case 1', 'Case 2, 3', 'Case Else', 'End Select', 'n = 1'))
    const ids = forward(s)
    expect(ids).toHaveLength(8)
    for (const id of ids.slice(1, 5)) expect(s.jump[id]).toBeGreaterThan(0)
    expect(shapes(s, Tag.Binary)).toContainEqual(['+', 'n', '1'])
    expect(s.word(s.token[ids[1]])).toBe('select')
    expect(shapes(s, Tag.Text)).toEqual([])
  })

  it('keeps block boundaries around nested selections, loops and conditionals', () => {
    const at = (ids: number[], s: Syntax, tag: Tag) => ids.findIndex(id => s.tag[id] === tag)
    const outer = parse(sub('If n > 0 Then', 'Select Case n', 'Case 1', 'End Select', 'End If'))
    let ids = forward(outer)
    expect(ids).toHaveLength(7)
    expect(outer.jump[ids[at(ids, outer, Tag.If)]]).toBe(ids[at(ids, outer, Tag.EndIf)])

    const mixed = parse(sub('Select Case n', 'Case 1', 'For i = 1 To 3', 'Next i', 'Case 2', 'If True Then', 'ElseIf False Then', 'Else', 'End If', 'End Select'))
    ids = forward(mixed)
    expect(ids).toHaveLength(12)
    expect(mixed.jump[ids[at(ids, mixed, Tag.For)]]).toBe(ids[at(ids, mixed, Tag.Next)])

    const looped = parse(sub('For i = 1 To 3', 'Select Case i', 'Case 1', 'Select Case i', 'Case 2', 'Exit For', 'End Select', 'End Select', 'Next i'))
    ids = forward(looped)
    expect(ids).toHaveLength(11)
    expect(looped.a[ids[at(ids, looped, Tag.Exit)]]).toBe(ids[at(ids, looped, Tag.For)])

    const counted = parse(sub('Do While n > 0', 'Select Case n', 'Case 1', 'Exit Do', 'End Select', 'Loop'))
    ids = forward(counted)
    expect(ids).toHaveLength(8)
    expect(counted.a[ids[at(ids, counted, Tag.Exit)]]).toBe(ids[at(ids, counted, Tag.While)])

    const left = parse(select('Case 1', 'Exit Sub'))
    ids = forward(left)
    expect(left.a[ids[at(ids, left, Tag.Exit)]]).toBe(ids[0])
  })

  it('treats sibling clauses as breadth and nesting as depth', () => {
    const wide = Array.from({ length: 200 }, () => 'Case 1')
    expect(forward(parse(select(...wide)))).toHaveLength(204)
    const nest = (count: number) => Array.from({ length: count }, () => ['Select Case n', 'Case 1']).flat().concat(Array.from({ length: count }, () => 'End Select'))
    expect(forward(parse(sub(...nest(LIMIT.depth))))).toHaveLength(2 + 3 * LIMIT.depth)
    expect(refused(sub(...nest(LIMIT.depth + 1))).fault).toBe('Limit')
  })

  it.each([
    'Case', 'Case ,', 'Case 1,', 'Case ,1', 'Case 1,,2', 'Case 1 To', 'Case To 1', 'Case To', 'Case 1 To 2 To 3', 'Case 1, 2 To',
    'Case "a" To "z"', 'Case True To False', 'Case Is', 'Case Is =', 'Case Is 1', 'Case Is = 1 2', 'Case Is And True', 'Case Is Or False',
    'Case Is Like "a"', 'Case Is & "x"', 'Case Is + 1', 'Case Is Not 1', 'Case Is = n', 'Case Is = Abs(1)', 'Case n', 'Case Abs(1)', 'Case n + 1',
    'Case 1 + 2', 'Case 1 = 1', 'Case Empty', 'Case Null', 'Case Nothing', 'Case -"A"', 'Case --1', 'Case Not True', 'Case 1&', 'Case &H10',
    'Case 1e5', 'Case #1/2/2020#', 'Case 1.5!', 'Case Else 1', 'Case Else Is = 1', 'Case Else, 1',
  ])('rejects the malformed clause %j on its own line', clause => {
    const source = select('Case 8', clause, 'Case 9')
    const error = refused(source)
    expect(['Syntax', 'Unsupported']).toContain(error.fault)
    const start = bytes('Sub Reconcile()\nSelect Case n\nCase 8\n').length
    expect(error.start).toBeGreaterThanOrEqual(start)
    expect(error.end).toBeLessThanOrEqual(start + bytes(clause).length + 1)
  })

  it.each<[string, string, string, number]>([
    ['Case 1', 'Case 1', 'Case 1', 0], ['Case Else', 'Case Else', 'Case Else', 0], ['End Select', 'End Select', 'End Select', 0],
    ['If True Then\nCase 1\nEnd If', 'Case 1', 'Case 1', 0], ['If True Then\nEnd Select\nEnd If', 'End Select', 'End Select', 0],
    ['For i = 1 To 2\nCase 1\nNext i', 'Case 1', 'Case 1', 0], ['Do While True\nCase 1\nLoop', 'Case 1', 'Case 1', 0],
    ['Select Case n\nEnd Select', 'Select Case n', 'End Select', 0], ['Select Case n\nCase Else\nEnd Select', 'Select Case n', 'End Select', 0],
    ['Select Case n\nCase 1\nCase Else\nCase 2\nEnd Select', 'Case Else', 'End Select', 0],
    ['Select Case n\nCase 1\nCase Else\nCase Else\nEnd Select', 'Case Else', 'End Select', 1],
    ['Select Case n\nCase 1\nEnd If', 'End If', 'End If', 0], ['Select Case n\nCase 1\nEnd Select\nEnd Select', 'End Select', 'End Select', 1],
    ['For i = 1 To 2\nSelect Case i\nCase 1\nNext i', 'Next i', 'Next i', 0], ['Select Case n\nCase 1\nFor i = 1 To 2\nEnd Select', 'End Select', 'End Select', 0],
    ['Do While True\nSelect Case n\nCase 1\nLoop', 'Loop', 'Loop', 0], ['Select Case n\nCase 1\nDo While True\nEnd Select', 'End Select', 'End Select', 0],
    ['Select Case n\nCase 1\nSelect Case n\nCase 2\nEnd Select\nEnd If', 'End If', 'End If', 0],
    ['Select Case n\nCase 1\nExit Select\nEnd Select', 'Exit Select', 'Exit Select', 0], ['Select Case n\nCase 1\nExit For\nEnd Select', 'Exit For', 'Exit For', 0],
    ['Select n\nCase 1\nEnd Select', 'Select n', 'Select n', 0], ['Select Case\nCase 1\nEnd Select', 'Select Case', 'Select Case', 0],
    ['Select Case n n\nCase 1\nEnd Select', 'Select Case n n', 'Select Case n n', 0], ['Select Case Case\nEnd Select', 'Select Case Case', 'Select Case Case', 0],
    ['Select Case (n\nCase 1\nEnd Select', 'Select Case (n', 'Select Case (n', 0], ['Select Case n +\nCase 1\nEnd Select', 'Select Case n +', 'Select Case n +', 0],
    ['Select Case Shell("x")\nCase 1\nEnd Select', 'Select Case Shell', 'Select Case Shell', 0],
  ])('rejects the misplaced or mismatched block %j', (body, first, last, nth) => {
    const source = sub(body)
    const error = rejected(source, first, last, nth)
    expect(['Syntax', 'Unsupported', 'Forbidden']).toContain(error.fault)
    if (body.includes('Shell')) expect(error.fault).toBe('Forbidden')
  })

  it('reports the offending module and a module-local UTF-8 byte span', () => {
    const parser = new Parser()
    parser.module(bytes(sub('Rem 費用', 'n = "記録"', 'Select Case n', 'Case 1, 2', 'End Select')))
    const source = sub('Rem 費用', 'n = "記録"', 'Select Case n', 'Case 1 To', 'End Select')
    let error: MacroError | undefined
    try { parser.module(bytes(source)) } catch (caught) { expect(caught).toBeInstanceOf(MacroError); error = caught as MacroError }
    const open = bytes(source.slice(0, source.indexOf('Case 1 To'))).length
    const close = bytes(source.slice(0, source.indexOf('End Select'))).length
    expect(error!.module).toBe(1)
    expect(error!.end).toBeGreaterThan(error!.start)
    expect(error!.start).toBeGreaterThanOrEqual(open)
    expect(error!.end).toBeLessThanOrEqual(close)
    expect(error!.name).toMatch(/^Macro(Syntax|Unsupported)Error$/)
  })
})
