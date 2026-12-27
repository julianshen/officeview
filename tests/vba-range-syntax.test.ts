import { describe, expect, it } from 'vitest'
import { Parser } from '../src/worker/vba/parser'
import { Program } from '../src/worker/vba/program'
import { InputOp, type RangeInputs } from '../src/worker/vba/rangeInputs'
import { MacroError, ParamMode, Tag, type Syntax } from '../src/worker/vba/syntax'

// Parsing and binding only. Nothing here interprets a procedure, and a
// binder that asks for snapshot contents fails the test.
const unread = (): never => { throw new Error('snapshot read while binding') }
const inputs: RangeInputs = { rows: unread, cols: unread, value: unread }

const parse = (source: string) => new Parser().module(new TextEncoder().encode(source))
const outcome = (run: () => void) => {
  try { run() } catch (error) {
    if (error instanceof MacroError) return `${error.fault} ${error.feature}`
    throw error
  }
  return 'accepted'
}
const syntax = (source: string) => outcome(() => { parse(source) })
const bind = (source: string, name = 'F', supplied: RangeInputs | undefined = inputs) => {
  const s = parse(source), program = new Program(s, true, undefined, supplied)
  program.bind(0, name)
  return { s, program }
}
const bound = (source: string, name?: string) => outcome(() => { bind(source, name) })
const fn = (...lines: string[]) =>
  `Function F(ByVal n As Long, ByVal x As Range) As Double\nDim c As Range\nDim v As Variant\n${lines.join('\n')}\nEnd Function`
const reads = (s: Syntax, program: Program) => {
  const out: [string, number, number][] = []
  for (let id = 1; id <= s.nodes; id++)
    if (s.tag[id] === Tag.Member && program.input[id]) out.push([InputOp[s.flags[id]], program.input[id] - 1, program.count[id]])
  return out
}

describe('signatures', () => {
  it.each(['Function', 'Public Function', 'PUBLIC FUNCTION'])('accepts a ByVal Range in a %s', head => {
    const s = parse(`${head} F(ByVal n As Long, ByVal x As Range) As Double\nEnd Function`)
    const param = s.next[s.b[s.first]]
    expect([s.tag[param], s.word(s.b[param]), s.flags[param], s.c[param]]).toEqual([Tag.Parameter, 'range', ParamMode.ByVal, 0])
  })

  it.each([
    'Sub F(ByVal x As Range)\nEnd Sub',
    'Private Function F(ByVal x As Range) As Double\nEnd Function',
    'Function F(x As Range) As Double\nEnd Function',
    'Function F(ByRef x As Range) As Double\nEnd Function',
    'Function F(Optional ByVal x As Range) As Double\nEnd Function',
    'Function F(Optional ByVal x As Range = 1) As Double\nEnd Function',
    'Function F(ByVal x As Range) As Range\nEnd Function',
    'Function F(ByVal x As Excel.Range) As Double\nEnd Function',
    'Function F(ByVal x As Worksheet) As Double\nEnd Function',
  ])('refuses %j', source => {
    expect(syntax(source)).toBe('Unsupported scalar type')
  })

  it('refuses an array of ranges', () => {
    expect(syntax('Function F(ByVal x() As Range) As Double\nEnd Function')).toBe('Unsupported array parameter')
  })
})

describe('bound reads', () => {
  it.each<[string, string, number]>([
    ['F = x.Rows.Count', 'Rows', 0],
    ['F = x.Columns.Count', 'Columns', 0],
    ['F = x.Count', 'Count', 0],
    ['F = x.Value', 'Single', 0],
    ['F = X.VALUE2', 'Single', 0],
    ['v = x.Value2', 'Single', 0],
    ['F = x.Cells(n, 1).Value', 'Cell', 2],
    ['F = x.Cells(n + 1, x.Columns.Count).Value2', 'Cell', 2],
  ])('binds %s', (line, op, count) => {
    const { s, program } = bind(fn(line))
    // Position 1 counts the scalar argument before the range.
    expect(reads(s, program)).toContainEqual([op, 1, count])
  })

  it('binds each cell to its own loop and range', () => {
    const { s, program } = bind([
      'Function F(ByVal x As Range, ByVal n As Long, ByVal y As Range) As Double',
      'Dim a As Range', 'Dim b As Range',
      'For Each a In x', 'For Each b In y', 'F = F + a.Value2 * b.Value', 'Next b', 'Next a',
      'For Each a In y', 'F = F + a.Value', 'Next', 'End Function',
    ].join('\n'))
    expect(reads(s, program)).toEqual([['Current', 0, 0], ['Current', 2, 0], ['Current', 2, 0]])
  })

  it('binds several roots in one program', () => {
    const { s, program } = bind([
      'Function F(ByVal x As Range) As Double', 'F = Twice(x.Count)', 'End Function',
      'Function G(ByVal n As Long, ByVal y As Range) As Double', 'G = Twice(y.Count)', 'End Function',
      'Function Twice(ByVal n As Long) As Long', 'Twice = n * 2', 'End Function',
    ].join('\n'))
    program.bind(0, 'G')
    program.bind(0, 'F')
    expect(reads(s, program)).toEqual([['Count', 0, 0], ['Count', 1, 0]])
  })

  it('passes values read from a range to helpers and collections', () => {
    expect(bound('Function F(ByVal x As Range) As Double\nDim c As Range\nDim q As New Collection\nFor Each c In x\n' +
      'q.Add c.Value2\nF = F + H(c.Value)\nNext\nEnd Function\nPrivate Function H(ByVal n As Double) As Double\nH = n\nEnd Function')).toBe('accepted')
  })
})

describe('binding refusals', () => {
  it.each<[string, string[]]>([
    ['Unsupported range value', ['F = x']],
    ['Unsupported range value', ['F = x + 1']],
    ['Unsupported range value', ['F = Abs(x)']],
    ['Unsupported range value', ['For Each c In x', 'F = c', 'Next']],
    ['Unsupported range value', ['x = 1']],
    ['Unsupported range value', ['For Each c In x', 'c = 1', 'Next']],
    ['Unsupported unbound member', ['x.Value = 1']],
    ['Unsupported unbound member', ['x.Value2 = x.Value2']],
    ['Unsupported unbound member', ['For Each c In x', 'c.Value = 1', 'Next']],
    ['Unsupported unbound member', ['x.Cells(1, 1).Value = 1']],
    ['Unsupported unbound member', ['x.ClearContents']],
    ['Unsupported unbound member', ['x.Value2']],
    // Default members, partial reads and other properties
    ['Unsupported unbound member', ['F = x(1, 1)']],
    ['Unsupported unbound member', ['F = x.Cells(1, 1)']],
    ['Unsupported unbound member', ['F = x.Cells(1).Value2']],
    ['Unsupported unbound member', ['F = x.Cells(1, 1, 1).Value2']],
    ['Unsupported unbound member', ['F = x.Cells.Count']],
    ['Unsupported unbound member', ['F = x.Rows(1).Count']],
    ['Unsupported unbound member', ['F = x.Rows']],
    ['Unsupported unbound member', ['F = x.Value2(1, 1)']],
    ['Unsupported unbound member', ['F = x.Row']],
    ['Unsupported unbound member', ['F = x.Offset(1, 0).Value']],
    ['Unsupported unbound member', ['F = (x).Value2']],
    ['Unsupported unbound member', ['F = n.Value2']],
    // A cell exists only inside its loop
    ['Unsupported unbound member', ['F = c.Value2']],
    ['Unsupported unbound member', ['For Each c In x', 'Next', 'F = c.Value2']],
    ['Unsupported unbound member', ['For Each c In x', 'F = c.Count', 'Next']],
    ['Unsupported unbound member', ['For Each c In x', 'F = c.Cells(1, 1).Value2', 'Next']],
    ['Unsupported For Each source', ['For Each v In x', 'Next']],
    ['Unsupported For Each source', ['For Each c In (x)', 'Next']],
    ['Unsupported For Each source', ['For Each c In x.Cells', 'Next']],
    ['Unsupported For Each source', ['For Each c In Range("A1:A2")', 'Next']],
    ['Unsupported For Each variable', ['For Each x In x', 'Next']],
    ['Unsupported For Each variable', ['For Each c In x', 'For Each c In x', 'Next', 'Next']],
    ['Unsupported With receiver', ['With x', 'F = .Count', 'End With']],
    ['Unsupported With receiver', ['With x.Cells(1, 1)', 'F = .Value2', 'End With']],
    // The workbook stays out of reach
    ['Unsupported unbound member', ['F = Range("A1").Value2']],
    ['Unsupported unbound member', ['F = ActiveSheet.Cells(1, 1).Value2']],
    ['Unsupported unbound member', ['F = x.Worksheet.Name']],
    ['Forbidden MsgBox context', ['MsgBox "a"']],
    // Range parameters come only from the formula
    ['Unsupported range argument', ['F = F(1, x)']],
    ['Unsupported range argument', ['F = F(1, 2)']],
  ])('reports %s for %j', (expected, lines) => {
    expect(bound(fn(...lines))).toBe(expected)
    expect(bound(fn('If False Then', ...lines, 'End If'))).toBe(expected)
  })

  it('refuses a Range parameter in every called function', () => {
    const helper = 'Function H(ByVal n As Long, ByVal y As Range) As Double\nH = y.Count\nEnd Function'
    expect(bound(`${fn('F = H(1, x)')}\n${helper}`)).toBe('Unsupported range argument')
    expect(bound(`Function F(ByVal n As Long) As Double\nF = H(n, n)\nEnd Function\n${helper}`)).toBe('Unsupported range argument')
    expect(bound(`Function F(ByVal n As Long) As Double\nF = n\nEnd Function\n${helper}`)).toBe('accepted')
  })

  it('needs snapshots, so a direct run has no Range parameter', () => {
    const s = parse(fn('F = x.Count'))
    expect(outcome(() => { new Program(s, true).bind(0, 'F') })).toBe('Unsupported range parameter')
  })

  it('keeps Range variables out of functions without a Range parameter', () => {
    const local = 'Function G(ByVal n As Long) As Double\nDim c As Range\nG = n\nEnd Function'
    expect(bound(local, 'G')).toBe('Unsupported range variable')
    expect(bound(`${fn('F = G(1)')}\n${local}`)).toBe('Unsupported range variable')
  })
})
