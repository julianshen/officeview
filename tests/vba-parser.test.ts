// Syntax fixtures only. This suite has no interpreter, viewer or execution hooks.
import { describe, expect, it, vi } from 'vitest'
import { Parser } from '../src/worker/vba/parser'
import { LIMIT, MacroError, Syntax, Tag, Token } from '../src/worker/vba/syntax'

const bytes = (text: string) => new TextEncoder().encode(text)
const parse = (text: string) => new Parser().module(bytes(text))
const sub = (body: string) => 'Sub Reconcile()\n' + body + '\nEnd Sub'
function fault(source: string | Uint8Array) {
  try { new Parser().module(typeof source === 'string' ? bytes(source) : source) }
  catch (error) { expect(error).toBeInstanceOf(MacroError); return error as MacroError }
  throw new Error('accepted invalid syntax')
}
function statements(s: Syntax) {
  const list = []
  for (let n = s.first; n; n = s.next[n]) list.push(n)
  return list
}
function shape(s: Syntax, id: number): unknown {
  const tag = s.tag[id], value = s.word(s.token[id]) || s.raw(s.token[id])
  if (tag === Tag.Binary) return [value, shape(s, s.a[id]), shape(s, s.b[id])]
  if (tag === Tag.Unary) return [value, shape(s, s.a[id])]
  if (tag === Tag.Member) return ['.', shape(s, s.a[id]), value]
  if (tag === Tag.Call) {
    const args = []
    for (let arg = s.b[id]; arg; arg = s.next[arg]) args.push(shape(s, arg))
    return ['call', shape(s, s.a[id]), ...args]
  }
  return value
}

describe('VBA parser', () => {
  it('preserves token identity, escapes and UTF-8 spans across modules without resolving symbols', () => {
    const p = new Parser()
    p.module(bytes('Attribute VB_Name = "Totals"\r\nOption Explicit\r\nPrivate Sub Helper()\r\nEnd Sub'))
    const source = sub('Rem Shell\r\n  MsgBox "費用 ""2026""" \' Declare')
    const s = p.module(bytes(source))
    const [first, , second, msg] = statements(s)
    expect(s.flags[first]).toBe(1)
    expect(s.flags[second]).toBe(0)
    expect(shape(s, s.a[msg])).toEqual(['call', 'msgbox', '"費用 ""2026"""'])
    const token = s.token[s.b[s.a[msg]]]
    expect(s.type[token]).toBe(Token.Text)
    expect(s.mod[token]).toBe(1)
    expect(s.start[token] - s.base[1]).toBe(bytes(source.slice(0, source.indexOf('"'))).length)
    expect(s.end[token] - s.start[token]).toBe(bytes('"費用 ""2026"""').length)
  })

  it('parses typed parameters, nested calls, precedence, grouping and return assignments', () => {
    const s = parse('Public Function Tax(ByVal x As Double, ByVal y As Long) As Double\nTax = -x + Abs(y * (3 - 1)) / 2\nEnd Function')
    const [fn, assignment, end] = statements(s)
    expect(s.word(s.a[fn])).toBe('tax')
    expect(s.word(s.c[fn])).toBe('double')
    expect(s.word(s.b[s.next[s.b[fn]]])).toBe('long')
    expect(s.jump[fn]).toBe(end)
    expect(shape(s, s.b[assignment])).toEqual(['+', ['-', 'x'], ['/', ['call', 'abs', ['*', 'y', ['-', '3', '1']]], '2']])
  })

  it('parses a rectangular object-model write, method call, counted loop and conditional jumps', () => {
    const s = parse(sub([
      'Dim i As Long', 'For i = 5 To 1 Step -1', 'If Not i = 2 And True Then',
      'Worksheets("Costs").Cells(i, 2).Value2 = Mid("abc", 1, Len("a"))',
      'ElseIf i < 3 Then', 'Range("A1:B2").ClearContents', 'Else', 'Exit Sub',
      'End If', 'Next i', 'Do While False', 'Call Helper()', 'Loop',
    ].join('\n')))
    const ids = statements(s)
    expect(ids.map(i => Tag[s.tag[i]])).toEqual(['Procedure', 'Local', 'For', 'If', 'Assign', 'ElseIf', 'Invoke', 'Else', 'Exit', 'EndIf', 'Next', 'While', 'Invoke', 'Loop', 'End'])
    expect(shape(s, s.a[ids[3]])).toEqual(['and', ['not', ['=', 'i', '2']], 'true'])
    expect(shape(s, s.a[ids[4]])).toEqual(['.', ['call', ['.', ['call', 'worksheets', '"Costs"'], 'cells'], 'i', '2'], 'value2'])
    expect(shape(s, s.b[ids[4]])).toEqual(['call', 'mid', '"abc"', '1', ['call', 'len', '"a"']])
    for (const [from, to] of [[2, 10], [3, 5], [5, 7], [7, 9], [11, 13]]) expect(s.jump[ids[from]]).toBe(ids[to])
  })

  it.each(['sHeLl', 'CreateObject', 'GetObject', 'Declare', 'Open', 'SendKeys', 'GetSetting', 'Application.Run', 'Environ', 'ExecuteExcel4Macro', 'FollowHyperlink', 'RefreshAll', 'SaveAs'])('refuses %s inside dead branches', (name) => {
    const error = fault(sub('If False Then\n' + name + ' "test"\nEnd If'))
    expect(error.name).toBe('MacroForbiddenError')
    expect(error.end).toBeGreaterThan(error.start)
  })
  it.each(['Auto_Open', 'Workbook_Open', 'Document_Open', 'Worksheet_Change'])('rejects event %s', name => {
    expect(fault('Sub ' + name + '()\nEnd Sub').fault).toBe('Forbidden')
  })

  it('rejects malformed blocks, declarations, statements and calls', () => {
    for (const body of ['Else', 'If True Then', 'If True Then\nElse\nElse\nEnd If', 'Dim x As Object',
      'x = (1,2)', 'x = (1', 'x = f(,1)', 'x = f(1,)', 'x = 2 +', 'x = 1: x = 2', 'x = "unclosed',
      'For x = 1 To 5\nNext y', 'Do While True\nNext', 'Exit Function', 'Exit For', 'Exit Do', 'a = f()()', 'x = ()', 'x = 2 3']) {
      expect(['Unsupported', 'Syntax']).toContain(fault(sub(body)).fault)
    }
    expect(fault('Function F(x As Object) As Long\nEnd Function').name).toBe('MacroUnsupportedError')
    expect(fault('Sub X()').fault).toBe('Syntax')
    expect(fault(sub('On Error Resume Later')).name).toMatch(/^Macro(Syntax|Unsupported)Error$/)
  })

  it('rejects invalid encoding, NUL and over-budget input before publication', () => {
    expect(fault(new Uint8Array([39, 255])).feature).toBe('UTF-8')
    expect(fault(new Uint8Array([39, 0])).feature).toBe('NUL')
    expect(fault(new Uint8Array(LIMIT.source + 1)).feature).toBe('source')
    expect(fault(sub('x = "' + 'a'.repeat(LIMIT.string + 1) + '"')).feature).toBe('string')
    expect(fault(sub('If True Then\n'.repeat(65))).feature).toBe('block depth')
    expect(fault(sub('x = ' + '('.repeat(65) + '1' + ')'.repeat(65))).feature).toBe('operator depth')
    expect(fault(sub('x = 1' + '+1'.repeat(1000))).feature).toBe('expression depth')
    expect(fault(sub('x = 1\n'.repeat(7000))).feature).toBe('nodes')
    expect(fault(sub('x = 1\n'.repeat(13000))).feature).toBe('tokens')
    expect(() => new Parser(new Syntax(0)).module(bytes(sub('')))).toThrow(MacroError)
  })

  it('checks the deadline while building the tree after lexing completes', () => {
    const s = new Syntax(10)
    const clock = vi.spyOn(performance, 'now').mockImplementation(() => s.nodes >= 2 ? 11 : 1)
    try {
      expect(() => new Parser(s).module(bytes(sub('x = 1 + 2')))).toThrow('work budget')
      expect(s.nodes).toBe(2)
    } finally { clock.mockRestore() }
  })

  it('bounds mutations and never exposes a native exception', () => {
    const data = bytes(sub('Dim x As Long\nx = 5 * Abs(2)'))
    for (let i = 0; i < data.length; i++) {
      const copy = data.slice()
      copy[i] = [40, 41, 44, 34, 10, 0xff][i % 6]
      try { new Parser().module(copy) } catch (error) { expect(error).toBeInstanceOf(MacroError) }
    }
  })
})
