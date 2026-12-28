import { describe, expect, it } from 'vitest'
import { Excel } from '../src/worker/vba/excel'
import { Parser } from '../src/worker/vba/parser'
import { Program } from '../src/worker/vba/program'
import { Scalars } from '../src/worker/vba/scalars'
import { MacroError, Tag } from '../src/worker/vba/syntax'
import { Wire } from '../src/worker/vba/wire'

// Bind against the real adapter with one empty sheet. No interpreter or
// worksheet operations run, even for the accepted cases.
const parse = (source: string) => new Parser().module(new TextEncoder().encode(source))
const sub = (body: string) => `Sub Main()\nDim r As Range\n${body}\nEnd Sub`
function bind(body: string, helpers = '') {
  const s = parse(sub(body) + helpers), wire = new Wire(new Uint8Array(64))
  wire.write(1)
  wire.write(0)
  wire.string('Data')
  wire.write(0)
  wire.finish()
  const program = new Program(s, false, new Excel(s, new Scalars(s), new Wire(wire.bytes, true)))
  program.bind(0, 'Main')
  return { s, program }
}
function refusal(run: () => unknown) {
  try { run() } catch (error) {
    if (error instanceof MacroError) return `${error.fault} ${error.feature}`
    throw error
  }
  return 'accepted'
}

describe('Range locals', () => {
  it('binds a rectangle, both tests and release to the same local without loading a scalar', () => {
    const { s, program } = bind('Set R = Cells(2, 1)\nIf r Is Nothing Then\nElseIf Not R Is Nothing Then\nSet r = Nothing\nEnd If')
    const local = s.next[s.first], set = s.next[local], check = s.next[set], negated = s.next[check], clear = s.next[negated]
    expect([s.tag[set], s.tag[s.b[set]], s.tag[clear], s.b[clear]]).toEqual([Tag.Set, Tag.Call, Tag.Set, 0])
    expect(program.member[s.b[set]]).toBeGreaterThan(0)
    expect(program.count[s.b[set]]).toBe(2)
    expect(program.begin[clear]).toBe(0)
    const yes = s.a[check], no = s.a[negated]
    expect([s.tag[yes], s.flags[yes], s.tag[no], s.flags[no]]).toEqual([Tag.IsNothing, 0, Tag.IsNothing, 1])
    for (const id of [local, set, yes, no, clear]) expect(program.slot[id]).toBe(1)
    for (const id of [yes, no]) expect(program.count[id]).toBe(0)
  })

  it.each([
    'Set r = Range("A1")\nSet r = r.Offset(1, 0).Resize(2, 1)\nr.Value2 = 3',
    'Set r = Worksheets("Data").Cells(1, 1).End(xlDown)\nWith r\nSet r = .CurrentRegion\nEnd With',
    'With ActiveSheet\nSet r = .UsedRange\nEnd With\nSet r = r',
    'Set r = Range("A1:A2").Find("x", Range("A1"), xlValues, xlWhole, xlByRows, xlNext, False, False, False)',
    'Dim cell As Range\nFor Each cell In r\nSet r = cell\nNext cell',
    'Dim dest As Range\nSet dest = r\ndest.Value = r.Value2\nMsgBox WorksheetFunction.Sum(r)',
    'Dim c As Range\nr.AutoFilter 1, "x"\nFor Each c In r.SpecialCells(xlCellTypeVisible)\nc.Value = 0\nNext',
    'Dim q As Collection\nSet q = New Collection\nSet q = Nothing\nSet r = Nothing',
  ])('binds %s', body => {
    expect(refusal(() => bind(body))).toBe('accepted')
  })

  it.each([
    ['Dim n As Long\nSet n = r', 'range target'],
    ['Dim q As Collection\nSet q = r', 'range target'],
    ['Dim q As Collection\nSet q = Collection', 'range target'],
    ['Dim q As Collection\nSet q = CreateThing("x")', 'range target'],
    ['Dim q As Collection\nIf q Is Nothing Then\nEnd If', 'range test'],
    ['Dim q As Collection\nSet r = q', 'range source'],
    ['Set r = New Collection', 'collection target'],
    ['Set r = ActiveSheet', 'range source'],
    ['Set r = Range("A1").Value', 'range source'],
    ['Set r = r.Find("x")', 'range source'],
    ['Set r = Cells(1, Unknown())', 'member'],
    ['Set r = Range(r)', 'range source'],
    ['Set r = r.SpecialCells(xlCellTypeVisible)', 'range source'],
    ['For Each r In Range("A1")\nSet r = Nothing\nNext', 'range target'],
    ['For Each r In Range("A1")\nNext\nr.ClearContents', 'member'],
    ['Set r = Nothing\nFor Each r In Range("A1")\nNext', 'range target'],
    ['Dim c As Range\nFor Each c In r.SpecialCells(xlCellTypeVisible)\nSet r = c\nNext', 'range source'],
    ['MsgBox r', 'range value'],
    ['MsgBox WorksheetFunction.Index(r, r)', 'range value'],
    ['MsgBox WorksheetFunction.Sum((r))', 'member'],
    ['r = 1', 'range value'],
    ['r.Font.Color = 2', 'member'],
  ])('rejects %s even in a dead branch', (body, feature) => {
    expect(refusal(() => bind(`If False Then\n${body}\nEnd If`))).toBe('Unsupported ' + feature)
  })

  it.each(['ByVal', 'ByRef'])('prevents %s forwarding as a Variant', mode => {
    expect(refusal(() => bind('Call Take(r)', `\nPrivate Sub Take(${mode} x As Variant)\nEnd Sub`))).toMatch(/^Unsupported /)
  })

  it.each(['Set r = data', 'Set data = Nothing', 'If r Is Nothing Then\nEnd If', 'If data Is Nothing Then\nEnd If'])(
    'keeps formula snapshots read only for %s', body => {
      const unread = (): never => { throw new Error('unexpected snapshot access') }
      const s = parse(`Function F(ByVal data As Range) As Long\nDim r As Range\n${body}\nEnd Function`)
      const program = new Program(s, true, undefined, { rows: unread, cols: unread, value: unread })
      expect(refusal(() => program.bind(0, 'F'))).toMatch(/^Unsupported range (target|test)$/)
    })

  it.each(['If r Is r Then\nEnd If', 'If r Is Nothing And True Then\nEnd If', 'MsgBox r Is Nothing', 'Do While r Is Nothing\nLoop'])(
    'restricts the test syntax in %s', body => {
      expect(refusal(() => parse(sub(body)))).not.toBe('accepted')
    })
})
