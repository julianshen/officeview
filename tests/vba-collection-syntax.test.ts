import { expect, it } from 'vitest'
import { Parser } from '../src/worker/vba/parser'
import { MacroError, Tag, type Syntax } from '../src/worker/vba/syntax'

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
const text = (s: Syntax, id: number) => s.raw(s.token[id])
// A call as [receiver, member, ...argument tokens].
const call = (s: Syntax, id: number) => {
  const member = s.a[id], out = [text(s, s.a[member]), text(s, member)]
  expect([s.tag[id], s.tag[member], s.tag[s.a[member]]]).toEqual([Tag.Call, Tag.Member, Tag.Name])
  for (let a = s.b[id]; a; a = s.next[a]) out.push(text(s, a))
  return out
}

it.each([
  ['Dim q As Collection', 0], ['Dim q As New Collection', 1], ['dim q as NEW collection', 1],
])('declares a local: %s', (body, created) => {
  const { s, id } = first(body)
  expect([s.tag[id], s.raw(s.a[id]), s.word(s.b[id]), s.c[id], s.flags[id]]).toEqual([Tag.Local, 'q', 'collection', 0, created])
})

it('leaves the flags of other locals clear', () => {
  for (const type of ['Long', 'Range', 'Variant', 'Date']) {
    const { s, id } = first(`Dim q As ${type}`)
    expect(s.flags[id]).toBe(0)
  }
})

it.each([
  ['Dim q(1 To 2) As Collection', 'Collection'], ['Dim q() As Collection', 'Collection'], ['Dim q() As New Collection', 'New'],
  ['Dim q As New Range', 'New'], ['Dim q As New Long', 'New'], ['Dim q As New', 'New'], ['Dim q As New New Collection', 'New'],
  ['Dim q As Dictionary', 'Dictionary'], ['Dim q As Object', 'Object'], ['Dim q As VBA.Collection', 'VBA'],
])('refuses the local type in %s', (body, span) => {
  expect(refusal(sub(body))).toEqual({ name: 'MacroUnsupportedError scalar type', text: span })
})

it.each([
  'Sub Main(q As Collection)\nEnd Sub', 'Sub Main(ByVal q As Collection)\nEnd Sub', 'Sub Main(q As New Collection)\nEnd Sub',
  'Sub Main(Optional ByVal q As Collection)\nEnd Sub', 'Function Main() As Collection\nEnd Function',
])('keeps collections local: %s', source => {
  expect(refusal(source).name).toBe('MacroUnsupportedError scalar type')
})

it.each([['Set q = New Collection', 1], ['Set q = Nothing', 0], ['SET q=new COLLECTION', 1]])('parses %s', (body, created) => {
  const { s, id } = first(body)
  expect([s.tag[id], s.word(s.token[id]), s.raw(s.a[id]), s.b[id], s.c[id], s.flags[id]]).toEqual([Tag.CollectionSet, 'set', 'q', 0, 0, created])
  expect(s.tag[s.next[id]]).toBe(Tag.End)
})

it.each([
  'Set q = r', 'Set q = New Dictionary', 'Set q = New', 'Set q = Collection', 'Set q = CreateThing("x")', 'Set q = (Nothing)',
  'Set q = (New Collection)', 'Set q = Empty', 'Set q =', 'Set q', 'Set', 'Set q(1) = Nothing', 'Set q.Item = Nothing', 'Set a.b = New Collection',
  'Set c = Range("A1")',
])('refuses the object assignment %s', body => {
  expect(refusal(sub(body))).toEqual({ name: 'MacroUnsupportedError statement', text: 'Set' })
})

it.each([
  ['Set q = New Collection()', 'MacroUnsupportedError trailing syntax'],
  ['Set q = New Collection.Count', 'MacroUnsupportedError trailing syntax'],
  ['Set q = Nothing, r = Nothing', 'MacroUnsupportedError trailing syntax'],
  ['Set 1 = Nothing', 'MacroSyntaxError identifier'],
  ['Set New = Nothing', 'MacroSyntaxError identifier'],
  ['Set Workbook_Open = Nothing', 'MacroForbiddenError event procedure'],
  ['Set q = CreateObject("x")', 'MacroForbiddenError createobject'],
  ['q = New Collection', 'MacroSyntaxError identifier'],
  ['q = Nothing', 'MacroSyntaxError identifier'],
  ['Helper(Nothing)', 'MacroSyntaxError identifier'],
  ['Dim New As Long', 'MacroSyntaxError identifier'],
  ['Dim Nothing As Long', 'MacroSyntaxError identifier'],
  ['x = q.New', 'MacroSyntaxError identifier'],
  ['If q Is Nothing Then\nEnd If', 'MacroSyntaxError then'],
])('refuses %s', (body, expected) => {
  expect(failure(body)).toBe(expected)
})

it.each([
  ['q.Add 1', ['q', 'Add', '1']], ['q.Add x, "k"', ['q', 'Add', 'x', '"k"']], ['q.ADD\t"a"', ['q', 'ADD', '"a"']],
  ['q.Add -1', ['q', 'Add', '-']], ['q.Add Not ok', ['q', 'Add', 'Not']], ['q.Add a + b * 2, k & "x"', ['q', 'Add', '+', '&']],
  ['q.Add x = 1', ['q', 'Add', '=']], ['q.Add Helper(1, 2), "k"', ['q', 'Add', '(', '"k"']], ['q.Add Cells(1, 2).Value', ['q', 'Add', 'Value']],
  ['q.Add (a + b) * 2, "k"', ['q', 'Add', '*', '"k"']], ['q.Add #1/2/2020#', ['q', 'Add', '#1/2/2020#']],
  ['q.Remove 1', ['q', 'Remove', '1']], ['q.Remove "k"', ['q', 'Remove', '"k"']], ['q.remove q.Count', ['q', 'remove', 'Count']],
  ['q.Add(1)', ['q', 'Add', '1']], ['q.Remove(1)', ['q', 'Remove', '1']],
  ['Call q.Add(1)', ['q', 'Add', '1']], ['Call q.Add(x, "k")', ['q', 'Add', 'x', '"k"']], ['Call q.Remove("k")', ['q', 'Remove', '"k"']],
])('parses the call %s', (body, expected) => {
  const { s, id } = first(body)
  expect(s.tag[id]).toBe(Tag.Invoke)
  expect(call(s, s.a[id])).toEqual(expected)
  expect(s.tag[s.next[id]]).toBe(Tag.End)
})

it('marks only parenthesized names as values', () => {
  for (const [body, flags] of [['q.Add x, k', [0, 0]], ['q.Add (x), k', [1, 0]], ['q.Add x, (k)', [0, 1]], ['q.Add (x)', [1]], ['q.Add(x)', [1]], ['q.Remove (x)', [1]]] as const) {
    const { s, id } = first(body), found = []
    for (let a = s.b[s.a[id]]; a; a = s.next[a]) found.push(s.flags[a])
    expect(found).toEqual(flags)
  }
})

it('takes a leading-dot member as an argument only inside With', () => {
  const s = parse(sub('With Range("A1")\nq.Add .Value, "k"\nEnd With'))
  const start = s.next[s.first], add = s.a[s.next[start]], item = s.b[add]
  expect(call(s, add)).toEqual(['q', 'Add', 'Value', '"k"'])
  expect([s.tag[item], s.tag[s.a[item]], s.a[s.a[item]]]).toEqual([Tag.Member, Tag.WithRef, start])
  expect(failure('q.Add .Value')).toBe('MacroSyntaxError member outside With')
})

it.each([
  ['q.Add 1, "k", 1', 'MacroUnsupportedError Collection arguments'],
  ['q.Remove 1, 2', 'MacroUnsupportedError Collection arguments'],
  ['q.Add 1,', 'MacroSyntaxError identifier'],
  ['q.Add , "k"', 'MacroSyntaxError argument'],
  ['q.Add 1, , 2', 'MacroSyntaxError argument'],
  ['q.Add (1, "k")', 'MacroSyntaxError group'],
  ['q.Add(1, "k")', 'MacroSyntaxError argument list without Call'],
  ['q.Add(1), "k"', 'MacroSyntaxError parenthesis'],
  ['q.Add 1 2', 'MacroUnsupportedError trailing syntax'],
  ['q.Add 1)', 'MacroUnsupportedError trailing syntax'],
  ['Call q.Add 1', 'MacroUnsupportedError trailing syntax'],
  ['Call q.Add (1), "k"', 'MacroSyntaxError parenthesis'],
  // Whitespace separates the member from its arguments and nothing else.
  ['q.Add"a"', 'MacroUnsupportedError trailing syntax'],
  ['q .Add 1', 'MacroSyntaxError member outside With'],
  ['With r\nq .Add 1\nEnd With', 'MacroUnsupportedError implicit argument'],
  ['q. Add 1', 'MacroUnsupportedError trailing syntax'],
  // Every other implicit call is still refused.
  ['Helper 1', 'MacroUnsupportedError trailing syntax'],
  ['Add 1', 'MacroUnsupportedError trailing syntax'],
  ['q.Item 1', 'MacroUnsupportedError trailing syntax'],
  ['q.Count 1', 'MacroUnsupportedError trailing syntax'],
  ['q.Clear 1', 'MacroUnsupportedError trailing syntax'],
  ['a.q.Add 1', 'MacroUnsupportedError trailing syntax'],
  ['q(1).Add 1', 'MacroUnsupportedError trailing syntax'],
  ['q.Add.Add 1', 'MacroUnsupportedError trailing syntax'],
  ['With q\n.Add 1\nEnd With', 'MacroUnsupportedError trailing syntax'],
  ['New.Add 1', 'MacroSyntaxError identifier'],
])('refuses the call %s', (body, expected) => {
  expect(failure(body)).toBe(expected)
})

it('leaves other uses of the member names to the binder', () => {
  const bare = first('q.Add')
  expect([bare.s.tag[bare.id], bare.s.tag[bare.s.a[bare.id]]]).toEqual([Tag.Invoke, Tag.Member])
  const set = first('q.Add = 1')
  expect([set.s.tag[set.id], set.s.tag[set.s.a[set.id]]]).toEqual([Tag.Assign, Tag.Member])
})

it('reads through the existing expressions', () => {
  const count = first('n = q.Count')
  expect(count.s.tag[count.s.b[count.id]]).toBe(Tag.Member)
  const item = first('v = q.Item("k")')
  expect(call(item.s, item.s.b[item.id])).toEqual(['q', 'Item', '"k"'])
  const short = first('v = q(2)'), node = short.s.b[short.id]
  expect([short.s.tag[node], short.s.tag[short.s.a[node]]]).toEqual([Tag.Call, Tag.Name])
  const each = first('For Each v In q\nq.Remove 1\nNext v')
  expect([each.s.tag[each.id], text(each.s, each.s.a[each.id]), text(each.s, each.s.b[each.id])]).toEqual([Tag.Each, 'v', 'q'])
  expect(each.s.tag[each.s.jump[each.id]]).toBe(Tag.Next)
})

it('keeps Collection, Add and Remove usable as names', () => {
  expect(failure('Dim Collection As Long\nDim Add As Long\nDim Remove As Long\nCollection = Add + Remove')).toBe('accepted')
})
