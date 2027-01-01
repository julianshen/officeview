// Synthetic D3 Variant and Optional parameter checks for invocation inside
// scripts/test-macro-worker.mjs.
export async function variantChecks(check, sub) {
  // Explicit As Variant locals start Empty and retype cleanly across all
  // supported scalars, including exact Currency and worksheet cell writes.
  await check(sub(
    'Dim v As Variant\n' +
    'If Not IsEmpty(v) Then\nMsgBox "bad-init"\nEnd If\n' +
    'v = 7\n' +
    'If IsEmpty(v) Or v + 3 <> 10 Then\nMsgBox "bad-long"\nEnd If\n' +
    'v = 1.5\n' +
    'If v * 2 <> 3 Then\nMsgBox "bad-double"\nEnd If\n' +
    'v = "hi"\n' +
    'If v & "!" <> "hi!" Then\nMsgBox "bad-string"\nEnd If\n' +
    'v = True\n' +
    'If Not v Then\nMsgBox "bad-bool"\nEnd If\n' +
    'v = 12.3456@\n' +
    'If v + 0.0044@ <> 12.35@ Or Round(v, 2) <> 12.35@ Or Abs(-1.25@) <> 1.25@ Then\nMsgBox "bad-cur"\nEnd If\n' +
    'Cells(1, 1).Value = v\n' +
    'v = "done"\n' +
    'Cells(1, 2).Value = v\n' +
    'MsgBox "retyped"',
  ), { messages: ['retyped'], value: null, changes: [[0, 0, 0, 12.35], [0, 0, 1, 'done']], currency: ['A1'] })

  // Reading an empty vs populated worksheet cell into a Variant local.
  await check(sub(
    'Dim a As Variant\nDim b As Variant\n' +
    'a = Range("A1").Value\nb = Range("B1").Value\n' +
    'If IsEmpty(a) And Not IsEmpty(b) And CCur(b) = 19.95@ Then\nMsgBox "cells"\nEnd If',
  ), { messages: ['cells'], value: null }, { workbook: [['Data', [[1, 2, 0, 19.95]]]] })

  // Pure UDF returning As Variant with distinct runtime types (including Currency).
  const polyUdf =
    'Function Main(ByVal mode As Long) As Variant\n' +
    'Select Case mode\n' +
    'Case 1\nMain = 42\n' +
    'Case 2\nMain = 2.5\n' +
    'Case 3\nMain = "ok"\n' +
    'Case 4\nMain = True\n' +
    'Case 5\nMain = 19.95@\n' +
    'End Select\n' +
    'End Function'
  for (const [mode, expected] of [[1, 42], [2, 2.5], [3, 'ok'], [4, true], [5, 19.95]]) {
    await check(polyUdf, { messages: [], value: expected }, { pure: true, args: [mode] })
  }

  // An unassigned Variant function result stays Empty until set.
  await check(
    'Function Main() As Boolean\nMain = IsEmpty(Blank())\nEnd Function\n' +
    'Private Function Blank() As Variant\nEnd Function',
    { messages: [], value: true },
    { pure: true },
  )

  // Trailing Optional ByVal As Variant without default: omission (IsMissing) vs
  // explicit 0, False, "", 0@, and an explicit Empty Variant value.
  const describeHelper =
    'Private Function Describe(Optional ByVal x As Variant) As String\n' +
    'If IsMissing(x) Then\n' +
    'Describe = "missing"\n' +
    'ElseIf IsEmpty(x) Then\n' +
    'Describe = "empty"\n' +
    'Else\n' +
    'Describe = "present"\n' +
    'End If\n' +
    'End Function'
  await check(sub(
    'Dim e As Variant\n' +
    'MsgBox Describe() & "," & Describe(0) & "," & Describe(False) & "," & Describe("") & "," & Describe(0@) & "," & Describe(e) & "," & Describe(Empty) & "," & Describe()',
  ) + '\n' + describeHelper, { messages: ['missing,present,present,present,present,empty,empty,missing'], value: null })

  // Top-level UDF with trailing Optional ByVal As Variant: omitted vs explicit 0, False, "".
  const optUdf =
    'Function Main(ByVal a As Long, Optional ByVal x As Variant) As String\n' +
    'If IsMissing(x) Then\nMain = "missing"\nElse\nMain = "present"\nEnd If\n' +
    'End Function'
  for (const [args, expected] of [[[1], 'missing'], [[1, 0], 'present'], [[1, false], 'present'], [[1, ''], 'present']]) {
    await check(optUdf, { messages: [], value: expected }, { pure: true, args })
  }

  // Optional scalar literal defaults (including signed numbers and Variant defaults).
  const defaultsHelper =
    'Private Function Defaults(Optional ByVal a As Long = -2, Optional ByVal b As Double = +1.5, ' +
    'Optional ByVal c As Currency = -0.25@, Optional ByVal d As Boolean = True, Optional ByVal e As String = "std") As String\n' +
    'If a = -2 And b = 1.5 And c = -0.25@ And d And e = "std" Then\nDefaults = "all-default"\n' +
    'ElseIf a = 4 And b = 1.5 And c = -0.25@ And d And e = "std" Then\nDefaults = "partial"\n' +
    'ElseIf a = 4 And b = -3.5 And c = 2.5@ And Not d And e = "custom" Then\nDefaults = "override"\n' +
    'Else\nDefaults = "unexpected"\nEnd If\n' +
    'End Function'
  await check(sub(
    'MsgBox Defaults() & "," & Defaults(4) & "," & Defaults(4, -3.5, 2.5@, False, "custom") & "," & Defaults()',
  ) + '\n' + defaultsHelper, { messages: ['all-default,partial,override,all-default'], value: null })

  // Variant Optional with explicit default: omitted receives default and is never IsMissing.
  const variantDefaults =
    'Function Main(Optional ByVal v As Variant = -10@, Optional ByVal w As Variant = "none") As String\n' +
    'If IsMissing(v) Or IsMissing(w) Or IsEmpty(v) Or IsEmpty(w) Then\nMain = "bad"\n' +
    'ElseIf v = -10@ And w = "none" Then\nMain = "default"\n' +
    'ElseIf CCur(v) = 5@ And w = "set" Then\nMain = "override"\n' +
    'Else\nMain = "other"\nEnd If\n' +
    'End Function'
  await check(variantDefaults, { messages: [], value: 'default' }, { pure: true })
  await check(variantDefaults, { messages: [], value: 'override' }, { pure: true, args: [5, 'set'] })
  await check(
    'Function Main(ByVal base As Currency, Optional ByVal rate As Currency = 0.1@, Optional ByVal bonus As Long = -5) As Currency\n' +
    'Main = base + Round(base * rate, 2) + bonus\n' +
    'End Function',
    { messages: [], value: 105 },
    { pure: true, args: [100] },
  )
  await check(
    'Function Main(ByVal base As Currency, Optional ByVal rate As Currency = 0.1@, Optional ByVal bonus As Long = -5) As Currency\n' +
    'Main = base + Round(base * rate, 2) + bonus\n' +
    'End Function',
    { messages: [], value: 130 },
    { pure: true, args: [100, 0.2, 10] },
  )

  // Nested calls: ByVal Variant retyping in a callee never mutates caller's slot,
  // and inner Optional/Select Case work cleanly across call frames.
  const nestedProgram =
    'Function Main(Optional ByVal outer As Variant) As Currency\n' +
    'Dim keep As Variant\n' +
    'keep = 12.5@\n' +
    'Dim innerRes As Variant\n' +
    'innerRes = Inner(keep)\n' +
    'If IsMissing(outer) Then\nMain = keep + innerRes\nElse\nMain = keep + Inner(keep, outer)\nEnd If\n' +
    'End Function\n' +
    'Private Function Inner(ByVal v As Variant, Optional ByVal extra As Variant) As Currency\n' +
    'Dim base As Currency\n' +
    'Select Case v\nCase 12.5@\nbase = 2.5@\nCase Else\nbase = 0@\nEnd Select\n' +
    'v = "mutated-local"\n' +
    'If IsMissing(extra) Then\nInner = base\nElse\nInner = base + CCur(extra)\nEnd If\n' +
    'End Function'
  await check(nestedProgram, { messages: [], value: 15 }, { pure: true, args: [] })
  await check(nestedProgram, { messages: [], value: 18.25 }, { pure: true, args: [3.25] })

  // Missing is private to one argument slot. A write replaces it. Empty is
  // an ordinary supplied value, and can clear a cell in a confirmed action.
  await check(sub('Dim v As Variant\nv = 3@\nv = Empty\nIf IsEmpty(v) Then\nCells(1,1).Value = v\nEnd If'),
    { messages: [], value: null, changes: [[0, 0, 0, null]] }, { workbook: [['Data', [[1, 1, 0, 9]]]] })
  await check('Function Main(Optional ByVal v As Variant) As Boolean\nIf IsMissing(v) Then\nv = Empty\nEnd If\nMain = IsEmpty(v) And Not IsMissing(v)\nEnd Function',
    { messages: [], value: true }, { pure: true })
  await check('Function Main() As Variant\nEnd Function', 'MacroUnsupportedError (empty function result', { pure: true })
  await check('Function Main(Optional ByVal v As Variant) As Variant\nMain = Echo(v)\nEnd Function\n' +
    'Private Function Echo(ByVal x As Variant) As Variant\nEcho = x\nEnd Function',
    'MacroUnsupportedError (missing argument', { pure: true })
  await check('Function Main(Optional ByVal v As Variant) As Boolean\nMain = IsEmpty(v)\nEnd Function',
    'MacroUnsupportedError (missing argument', { pure: true })
  for (const [declaration, expression] of [
    ['ByVal v As Variant', 'v'], ['Optional ByVal v As Long = 0', 'v'],
    ['Optional ByVal v As Variant', 'v + 1'], ['Optional ByVal v As Variant', 'other'],
    ['Optional ByVal v As Variant', 'Empty'], ['Optional ByVal v As Variant', '(v)'],
  ]) {
    await check('Function Main(' + declaration + ') As Boolean\nDim other As Variant\nMain = IsMissing(' + expression + ')\nEnd Function',
      'MacroUnsupportedError (IsMissing parameter', { pure: true, args: [0] })
  }
  for (const [declaration, reason] of [
    ['Long = "bad"', 'MacroUnsupportedError (Optional default type'],
    ['Currency = 922337203685477.5808@', 'MacroRuntimeError (overflow'],
    ['Variant = 99999999999999999999@', 'MacroRuntimeError (overflow'],
    ['Currency = 1000000000000000.0', 'MacroRuntimeError (overflow'],
    ['Double = 9007199254740993', 'MacroUnsupportedError (numeric precision'],
  ]) {
    await check('Function Main(Optional ByVal v As ' + declaration + ') As Variant\nMain = v\nEnd Function',
      reason, { pure: true, args: [1] })
  }
  await check(sub('Dim i As Variant\ni = 2\nFor i = 1 To 3\nNext i'), 'MacroUnsupportedError (For counter type')
  await check(sub('If False Then\nCall Helper()\nEnd If') + '\nPrivate Sub Helper(Optional ByVal x As Variant)\nShell "inert"\nEnd Sub',
    'MacroForbiddenError')
  await check('Function Main(Optional ByVal v As Variant) As Variant\nIf IsMissing(v) Then\nMain = 1\nElse\nMain = Cells(1,1).Value\nEnd If\nEnd Function',
    'MacroUnsupportedError (unbound member', { pure: true })

  await check('Function Main(Optional ByVal n As Long = -2147483648) As Long\nMain = n + 1\nEnd Function',
    { messages: [], value: -2147483647 }, { pure: true })
  await check('Function Main(Optional ByVal n As Long = -2147483649) As Long\nMain = n\nEnd Function',
    'MacroUnsupportedError (Optional default type', { pure: true })
  await check('Function Main(Optional ByVal s As String = "a""(b)") As Variant\nMain = s\nEnd Function',
    { messages: [], value: 'a"(b)' }, { pure: true })

  // No implicit Empty coercion in arithmetic, concatenation, branching, comparison,
  // Select Case, built-ins, MsgBox, or typed assignment.
  for (const body of [
    'Dim v As Variant\nDim n As Long\nn = v',
    'Dim v As Variant\nDim c As Currency\nc = v',
    'Dim v As Variant\nDim s As String\ns = v',
    'Dim v As Variant\nv = v + 1',
    'Dim v As Variant\nv = v & "a"',
    'Dim v As Variant\nIf v Then\nMsgBox "no"\nEnd If',
    'Dim v As Variant\nIf v = 0 Then\nMsgBox "no"\nEnd If',
    'Dim v As Variant\nIf v = "" Then\nMsgBox "no"\nEnd If',
    'Dim v As Variant\nIf v = False Then\nMsgBox "no"\nEnd If',
    'Dim v As Variant\nSelect Case v\nCase 0\nEnd Select',
    'Dim v As Variant\nDim c As Currency\nc = CCur(v)',
    'Dim v As Variant\nMsgBox v',
  ]) {
    await check(sub(body), 'MacroUnsupportedError')
  }

  // No implicit coercion of an omitted (Missing) Optional Variant.
  for (const use of ['Dim n As Long\nn = x', 'Dim n As Long\nn = x + 1', 'If x = 0 Then\nMsgBox "no"\nEnd If', 'If x Then\nMsgBox "no"\nEnd If']) {
    await check(sub('Call UseMissing()') + '\nPrivate Sub UseMissing(Optional ByVal x As Variant)\n' + use + '\nEnd Sub', 'MacroUnsupportedError (missing argument')
  }

  // Lossy Currency inside a Variant still fails numeric precision on export.
  await check(
    'Function Main() As Variant\nMain = 922337203685477.5807@\nEnd Function',
    'MacroUnsupportedError (numeric precision',
    { pure: true },
  )
  await check(
    sub('Dim v As Variant\nv = 922337203685477.5807@\nCells(1, 1).Value = v'),
    'MacroUnsupportedError (numeric precision',
  )

  // Unsupported declarations and call forms: public Sub with Optional param,
  // typed Optional without default, ByRef, ParamArray, named args, wrong default type, arity.
  await check('Sub Main(Optional ByVal x As Long = 1)\nEnd Sub', 'MacroUnsupportedError (entry point')
  for (const [source, reason] of [
    [sub('Call Helper()') + '\nPrivate Sub Helper(Optional ByVal x As Long)\nEnd Sub', 'typed Optional without default'],
    [sub('Call Helper(1)') + '\nPrivate Sub Helper(Optional ByRef x As Variant)\nEnd Sub', 'ByRef parameter'],
    [sub('Call Helper(1)') + '\nPrivate Sub Helper(ByRef x As Variant)\nEnd Sub', 'ByRef argument'],
    [sub('Call Helper(1)') + '\nPrivate Sub Helper(ParamArray items() As Variant)\nEnd Sub', 'ByRef parameter'],
    [sub('Call Helper(x:=1)') + '\nPrivate Sub Helper(Optional ByVal x As Long = 0)\nEnd Sub', 'named argument'],
    [sub('Call Helper()') + '\nPrivate Sub Helper(Optional ByVal x As Long = "bad")\nEnd Sub', 'Optional default type'],
    [sub('Call Helper()') + '\nPrivate Sub Helper(ByVal a As Long, Optional ByVal b As Long = 2)\nEnd Sub', 'call signature'],
    [sub('Call Helper(1, 2, 3)') + '\nPrivate Sub Helper(ByVal a As Long, Optional ByVal b As Long = 2)\nEnd Sub', 'call signature'],
  ]) {
    await check(source, 'MacroUnsupportedError (' + reason)
  }
  await check(
    'Function Main(ByVal a As Long, Optional ByVal b As Long = 2) As Long\nMain = a + b\nEnd Function',
    'MacroUnsupportedError (argument count',
    { pure: true, args: [] },
  )
  await check(
    'Function Main(ByVal a As Long, Optional ByVal b As Long = 2) As Long\nMain = a + b\nEnd Function',
    'MacroUnsupportedError (argument count',
    { pure: true, args: [1, 2, 3] },
  )

  // Syntax refusals: argument holes, implicit types, and non-trailing Optional.
  for (const source of [
    sub('Call Helper(, 2)') + '\nPrivate Sub Helper(Optional ByVal a As Long = 1, Optional ByVal b As Long = 2)\nEnd Sub',
    sub('Call Helper(1, , 3)') + '\nPrivate Sub Helper(ByVal a As Long, Optional ByVal b As Long = 2, Optional ByVal c As Long = 3)\nEnd Sub',
    sub('Dim x\nx = 1'),
    sub('Call Helper(1)') + '\nPrivate Sub Helper(ByVal x)\nEnd Sub',
    sub('Dim n As Long\nn = Helper(1)') + '\nPrivate Function Helper(ByVal x As Long)\nHelper = x\nEnd Function',
    sub('Call Helper(1, 2)') + '\nPrivate Sub Helper(Optional ByVal a As Long = 1, ByVal b As Long)\nEnd Sub',
  ]) {
    await check(source, 'MacroSyntaxError')
  }

  // Limits and runtime overflow through Variant, followed by clean recovery.
  const tooManyParams = Array.from({ length: 65 }, (_, i) => 'Optional ByVal p' + i + ' As Long = 1').join(', ')
  await check(sub('Call Helper()') + '\nPrivate Sub Helper(' + tooManyParams + ')\nEnd Sub', 'MacroLimitError')
  await check(
    'Function Main(ByVal n As Long, Optional ByVal acc As Variant = 0@) As Variant\n' +
    'If n <= 0 Then\nMain = acc\nElse\nMain = Main(n - 1, acc + 1@)\nEnd If\n' +
    'End Function',
    'MacroLimitError',
    { pure: true, args: [40] },
  )
  await check(sub(
    'Dim i As Long\nDim v As Variant\nFor i = 1 To 50000\nv = i\nv = 1@\nIf IsEmpty(v) Then\nMsgBox "no"\nEnd If\nNext i',
  ), 'MacroLimitError')
  await check(sub(
    'Dim v As Variant\nv = "x"\nDo While True\nv = v & v\nLoop',
  ), 'MacroLimitError')
  await check(sub(
    'Cells(1, 1).Value = 1@\nMsgBox "discard"\nDim v As Variant\nv = 922337203685477.5807@\nv = v + 0.0001@',
  ), 'MacroRuntimeError')
  await check(
    'Function Main(Optional ByVal x As Variant = 2.5@) As Variant\nMain = Round(x, 0)\nEnd Function',
    { messages: [], value: 2 },
    { pure: true, args: [] },
  )
}
