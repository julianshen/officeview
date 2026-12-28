import { expect, it } from 'vitest'
import { Parser } from '../src/worker/vba/parser'
import { Program } from '../src/worker/vba/program'
import { MacroError } from '../src/worker/vba/syntax'

// Bind without evaluating any VBA. Unreachable statements have to satisfy
// the same signature, type and array ownership rules as the rest of the body.
function bind(statement: string) {
  const source = [
    'Function Normalize() As String', 'Dim fields() As String', 'Dim v As Variant',
    'If False Then', statement, 'End If', 'End Function',
  ].join('\n')
  const syntax = new Parser().module(new TextEncoder().encode(source))
  try {
    new Program(syntax, true).bind(0, 'Normalize')
    return 'bound'
  } catch (error) {
    if (error instanceof MacroError) return error.fault + ' ' + error.feature
    throw error
  }
}

it('accepts a local split, indexed updates and a join in a pure function', () => {
  expect(bind([
    'fields = Split("a:b", ":", 2)', 'fields(0) = UCase(Replace(fields(0), "a", "ab"))',
    'If InStr(1, fields(0), "B") > 0 Then', 'fields(1) = LCase(fields(1))',
    'End If', 'Normalize = Join(fields, "/")',
  ].join('\n'))).toBe('bound')
})

it.each(['UCase', 'LCase', 'InStr', 'Replace', 'Split', 'Join'])('rejects a local shadowing %s', name => {
  expect(bind('Dim ' + name + ' As String')).toBe('Unsupported ambiguous declaration')
})

it.each([
  ['Normalize = InStr(1, "a", "a", 1)', 'built-in signature'],
  ['Normalize = Replace("a", "a", "b", 1, 1, 0)', 'built-in signature'],
  ['fields = Split("ab", "a", 1, 1)', 'built-in signature'],
  ['v = Split("a")', 'Split target'],
  ['Dim fixed(0 To 1) As String\nfixed = Split("a")', 'Split target'],
  ['Dim amounts() As Long\namounts = Split("1 2")', 'Split target'],
  ['Normalize = Join((fields))', 'Join source'],
  ['Normalize = Join(v)', 'Join source'],
  ['For Each v In fields\nfields = Split("a b")\nNext v', 'array in use'],
])('rejects unsupported text operations even in dead code (%s)', (source, reason) => {
  expect(bind(source)).toBe('Unsupported ' + reason)
})
