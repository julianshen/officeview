// Static-only forbidden-name policy. Parser.module lexes the whole source
// before parsing, so a forbidden word fails there — in dead code and in
// unused modules alike — before binding or interpretation. This suite
// imports no interpreter and executes nothing.
import { describe, expect, it } from 'vitest'
import { Parser } from '../src/worker/vba/parser'
import { MacroError } from '../src/worker/vba/syntax'

// Every name in the lexer forbidden set (src/worker/vba/lexer.ts).
const forbidden = [
  'shell', 'createobject', 'getobject', 'declare', 'sendkeys', 'environ', 'environb',
  'open', 'close', 'kill', 'filecopy', 'getattr', 'setattr', 'filelen', 'filedatetime',
  'chdir', 'chdrive', 'curdir', 'mkdir', 'rmdir', 'dir', 'freefile', 'input', 'print',
  'write', 'put', 'get', 'reset', 'save', 'saveas', 'savecopyas', 'printout', 'workbooks',
  'getsetting', 'getallsettings', 'savesetting', 'deletesetting', 'ddeinitiate', 'ddeexecute',
  'ddepoke', 'dderequest', 'ddeterminate', 'ddeappreturncode', 'refresh', 'refreshall',
  'followhyperlink', 'callbyname', 'execute', 'executeexcel4macro', 'evaluate', 'run',
  'clipboard', 'sendmail', 'vbproject', 'vbe', 'activexobject', 'addressof',
] as const

const bytes = (text: string) => new TextEncoder().encode(text)
// Deterministic mixed case, distinct from both lower and upper forms.
const mixed = (name: string) => name.split('').map((c, i) => i % 2 ? c.toUpperCase() : c.toLowerCase()).join('')
const uses = (name: string) => [
  'Private Sub Helper()',
  'Dim unused As Long',
  `unused = ${mixed(name)}("test")`,
  'End Sub',
].join('\n')
const deadHelper = (name: string) => 'Sub Main()\nEnd Sub\n' + uses(name)
function fault(source: string, parser = new Parser()) {
  try { parser.module(bytes(source)) }
  catch (error) { expect(error).toBeInstanceOf(MacroError); return error as MacroError }
  throw new Error('accepted forbidden name')
}

describe('forbidden VBA names (static lexer policy)', () => {
  it.each(forbidden)('rejects mixed-case %s in a dead helper, before interpretation', name => {
    const error = fault(deadHelper(name))
    expect(error.fault).toBe('Forbidden')
    expect(error.name).toBe('MacroForbiddenError')
    expect(error.feature).toBe(name)
    expect(error.module).toBe(0)
    expect(deadHelper(name).slice(error.start, error.end)).toBe(mixed(name))
  })

  it.each(forbidden)('rejects mixed-case %s in an unused second module', name => {
    const parser = new Parser()
    parser.module(bytes('Sub Main()\nEnd Sub'))
    const error = fault(uses(name), parser)
    expect(error.fault).toBe('Forbidden')
    expect(error.feature).toBe(name)
    expect(error.module).toBe(1)
    expect(uses(name).slice(error.start, error.end)).toBe(mixed(name))
  })

  it.each(forbidden)('allows %s inside comments and strings only', name => {
    const s = new Parser().module(bytes([
      'Sub Main()',
      `' ${mixed(name)} mentioned in a comment`,
      'Dim label As String',
      `label = "${mixed(name)} in a string"`,
      'End Sub',
    ].join('\n')))
    expect(s.modules).toBe(1)
  })

  it('allows longer identifiers that merely contain a forbidden name', () => {
    expect(() => new Parser().module(bytes([
      'Sub Main()',
      'Dim shellfish As Long',
      'Dim opener As Long',
      'Dim runner As Long',
      'shellfish = opener + runner',
      'End Sub',
    ].join('\n')))).not.toThrow()
  })
})
