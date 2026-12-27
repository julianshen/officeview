import { describe, expect, it } from 'vitest'
import { ErrOp, errorNumber, ErrState, OnError, ResumeAt } from '../src/worker/vba/errors'
import { Parser } from '../src/worker/vba/parser'
import { Program, type Adapter } from '../src/worker/vba/program'
import { type Fault, MacroError, Syntax, Tag } from '../src/worker/vba/syntax'

const parse = (source: string) => new Parser().module(new TextEncoder().encode(source))
const sub = (body: string) => `Sub Main()\n${body}\nEnd Sub`
const adapter: Adapter = { reserves: () => false, bind: () => 0, transfer: () => 0 }
const bind = (body: string) => {
  const s = parse(sub(body)), program = new Program(s, false, adapter)
  program.bind(0, 'main')
  return { s, program }
}
const refusal = (run: () => unknown) => {
  try { run() } catch (error) {
    if (error instanceof MacroError) return `${error.fault} ${error.feature}`
    throw error
  }
  return 'accepted'
}
const all = (s: Syntax, tag: Tag) => {
  const ids: number[] = []
  for (let i = s.first; i; i = s.next[i]) if (s.tag[i] === tag) ids.push(i)
  return ids
}

describe('statements', () => {
  it('links On Error and Resume to labels in either direction, ignoring case', () => {
    const s = parse(sub([
      'On Error GoTo 0', 'On Error Resume Next', 'on error goto FAILED', 'Again:', 'Exit Sub',
      "Failed: ' handler", 'Resume', 'Resume Next', 'Resume again',
    ].join('\n')))
    const [again, failed] = all(s, Tag.Label)
    expect(all(s, Tag.OnError).map(i => [s.flags[i], s.jump[i]])).toEqual([[OnError.Off, 0], [OnError.Next, 0], [OnError.Label, failed]])
    expect(all(s, Tag.Resume).map(i => [s.flags[i], s.jump[i]])).toEqual([[ResumeAt.Retry, 0], [ResumeAt.Next, 0], [ResumeAt.Label, again]])
  })

  it('accepts the statements inside blocks', () => {
    const s = parse(sub('For i = 1 To 2\nOn Error GoTo Bad\nIf True Then\nResume Done\nEnd If\nNext i\nDone:\nExit Sub\nBad:\nResume Next'))
    expect(all(s, Tag.Label)).toHaveLength(2)
  })

  it('keeps labels local to a procedure', () => {
    const text = 'On Error GoTo Bad\nBad:'
    const s = parse(sub(text) + '\n' + sub(text).replace('Main', 'Other'))
    expect(all(s, Tag.OnError).map(i => s.jump[i])).toEqual(all(s, Tag.Label))
    expect(refusal(() => parse(sub('On Error GoTo Bad') + '\nSub Other()\nBad:\nEnd Sub'))).toBe('Syntax undefined label')
  })

  it.each([
    ['On Error GoTo Missing', 'Syntax undefined label'],
    ['Resume Missing', 'Syntax undefined label'],
    ['Bad:\nBAD:', 'Syntax duplicate label'],
    ['If True Then\nBad:\nEnd If', 'Unsupported label in block'],
    ['On Error GoTo -1', 'Unsupported line number'],
    ['On Error GoTo 10', 'Unsupported line number'],
    ['Resume 10', 'Unsupported line number'],
    ['On x GoTo Bad', 'Unsupported statement'],
    ['GoTo Bad\nBad:', 'Unsupported statement'],
    ['On Error Resume', 'Syntax next'],
    ['On Error', 'Syntax goto'],
    ['Bad: x = 1', 'Unsupported trailing syntax'],
    ['Else: x = 1', 'Unsupported statement separator'],
    ['x = 1: y = 2', 'Unsupported character'],
    ['Call F(a:=1)', 'Unsupported named argument'],
    ['Bad :', 'Unsupported character'],
    ['Resume = 1', 'Syntax identifier'],
    ['Close:', 'Forbidden close'],
  ])('refuses %j', (body, expected) => {
    expect(refusal(() => parse(sub(body)))).toBe(expected)
  })
})

describe('Err', () => {
  it('binds the three members without the workbook adapter', () => {
    const { s, program } = bind('Dim n As Long\nDim d As String\nn = Err.Number\nd = err.description\nErr.Clear\nCall Err.Clear()')
    const ops = Array.from(program.err.subarray(1, s.nodes + 1)).filter(Boolean)
    expect(ops).toEqual([ErrOp.Number, ErrOp.Description, ErrOp.Clear, ErrOp.Clear])
  })
  it('binds in a worksheet function', () => {
    const s = parse('Function F() As Long\nOn Error Resume Next\nF = Err.Number\nEnd Function')
    expect(refusal(() => new Program(s, true).bind(0, 'f'))).toBe('accepted')
  })
  it.each([
    ['Dim n As Long\nn = Err.Source', 'Unsupported Err member'],
    ['Dim n As Long\nn = Err.Clear', 'Unsupported Err member'],
    ['Err.Number = 5', 'Unsupported Err member'],
    ['Err.Raise', 'Unsupported Err member'],
    ['Call Err.Raise(5)', 'Unsupported member'],
    ['Dim n As Long\nn = Err', 'Unsupported member'],
    ['Dim Err As Long', 'Unsupported ambiguous declaration'],
    // Dead branches are bound too.
    ['If False Then\nErr.Raise\nEnd If', 'Unsupported Err member'],
  ])('refuses %j', (body, expected) => {
    expect(refusal(() => bind(body))).toBe(expected)
  })

  it('refuses to report an error from before a call returned', () => {
    const err = new ErrState(new Syntax())
    err.returned()
    expect([err.number(0), err.description(0)]).toEqual([0, ''])
    err.set(11)
    expect([err.number(0), err.description(0)]).toEqual([11, 'Division by zero'])
    err.returned()
    expect(refusal(() => err.number(0))).toBe('Unsupported Err after call')
    err.set(1004)
    expect(refusal(() => err.description(0))).toBe('Unsupported Err.Description')
    err.set(0)
    expect(err.number(0)).toBe(0)
  })
})

describe('trappable errors', () => {
  const number = (fault: Fault, feature: string, worksheet = false, zero = false) =>
    errorNumber(new MacroError(fault, feature, 0, 0, 0), worksheet, zero)
  it('maps the closed list', () => {
    expect(number('Runtime', 'overflow')).toBe(6)
    expect(number('Runtime', 'division by zero')).toBe(11)
    expect(number('Runtime', 'division by zero', false, true)).toBe(6)
    expect(number('Runtime', 'array subscript')).toBe(9)
    expect(number('Runtime', 'unallocated array')).toBe(9)
    expect(number('Runtime', 'lookup not found', true)).toBe(1004)
    expect(number('Runtime', 'division by zero', true)).toBe(1004)
  })
  it('never traps another fault, feature or exception', () => {
    for (const fault of ['Syntax', 'Limit', 'Unsupported', 'Forbidden', 'Protection'] as const)
      for (const feature of ['overflow', 'division by zero', 'array subscript', 'lookup not found'])
        for (const worksheet of [false, true]) expect(number(fault, feature, worksheet)).toBe(0)
    for (const feature of ['array shape', 'ReDim Preserve', 'search result', 'Resume without error', 'collection key'])
      expect(number('Runtime', feature)).toBe(0)
    expect(number('Runtime', 'overflow', true)).toBe(0)
    expect(errorNumber(new RangeError('overflow'), false, false)).toBe(0)
  })
})
