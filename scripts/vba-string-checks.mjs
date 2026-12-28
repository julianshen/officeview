// Synthetic VBA string checks for scripts/test-macro-worker.mjs.
export async function stringChecks(check, sub) {
  const pure = { pure: true }
  const fn = (body, type = 'String', params = '') => 'Function Main(' + params + ') As ' + type + '\n' + body + '\nEnd Function'
  const result = value => ({ messages: [], value })
  const array = 'Dim parts() As String\n'
  const staged = 'Cells(1, 1).Value = 7\nMsgBox "discard"\nOn Error Resume Next\n'

  // Case conversion is ASCII only. InStr uses one-based UTF-16
  // positions, with no normalization, wildcard expansion or case folding.
  for (const [expr, expected] of [
    ['uCaSe("azAZ09-._[x]")', 'AZAZ09-._[X]'], ['lCaSe("azAZ09-._[X]")', 'azaz09-._[x]'],
    ['UCase("") & LCase("")', ''], ['UCase(Trim(LCase(" Item-No ")))', 'ITEM-NO'],
    ['InStr("aAbA", "A")', 2], ['InStr(3, "aAbA", "A")', 4], ['InStr("ABC", "a")', 0],
    ['InStr("ABC", "*")', 0], ['InStr("A?*.", "?*.")', 2], ['InStr("台😀北", "北")', 4],
    ['InStr("é", "e\u0301")', 0], ['InStr("", "")', 0], ['InStr("", "x")', 0],
    ['InStr(2, "ab", "")', 2], ['InStr(3, "ab", "")', 0], ['InStr(2147483647, "ab", "a")', 0],
    ['InStr(CInt(2), "aaaa", "aa")', 2], ['InStr("x", "x") + 32767', 32768],
    // Replace returns only the suffix beginning at start. Substitutions are
    // literal, non-overlapping, and never rescan the replacement text.
    ['Replace("aAa", "a", "aa")', 'aaAaa'], ['Replace("aaaaa", "aa", "x")', 'xxa'],
    ['Replace("a.b.", ".", "$&")', 'a$&b$&'], ['Replace("台😀北😀", "😀", "")', '台北'],
    ['Replace("ababa", "a", "x", 2)', 'bxbx'], ['Replace("ababa", "a", "x", 2, 1)', 'bxba'],
    ['Replace("ababa", "a", "x", 2, 0)', 'baba'], ['Replace("ababa", "a", "x", 2, -1)', 'bxbx'],
    ['Replace("abc", "", "x", 2)', 'bc'], ['Replace("abc", "z", "x", 2)', 'bc'],
    ['Replace("abc", "a", "x", 4)', ''], ['Replace("", "a", "x")', ''],
  ]) await check(fn('Main = ' + expr, typeof expected === 'number' ? 'Long' : 'String'), result(expected), pure)

  // Default delimiter is one space. Keep leading, consecutive and trailing
  // empty fields and leave the final field unsplit when a limit is supplied.
  for (const [args, expected] of [
    ['" red  blue "', '|red||blue|'], ['"a::b::::c::", "::", -1', 'a|b||c|'],
    ['"a::b::c", "::", 2', 'a|b::c'], ['"a:b:c", ":", 1', 'a:b:c'],
    ['"a:b", ":", 2147483647', 'a|b'], ['"abc", ""', 'abc'], ['"abc", ","', 'abc'],
    ['"aAbA", "A"', 'a|b|'], ['"a😀北😀", "😀"', 'a|北|'], ['"aaaaa", "aa"', '||a'],
  ]) await check(fn(array + 'parts = sPlIt(' + args + ')\nMain = jOiN(parts, "|")'), result(expected), pure)

  await check(fn('Dim labels(-2 To 0) As String\nlabels(-2) = "A"\nlabels(0) = "B"\n' +
    'Main = Join(labels) & "/" & Join(labels, "")'), result('A  B/AB'), pure)
  await check(fn(array + 'ReDim parts(1 To 2, 1 To 2)\nparts = Split("blue red")\n' +
    'If LBound(parts) = 0 And UBound(parts) = 1 Then\nparts(0) = UCase(parts(0))\nEnd If\n' +
    'ReDim Preserve parts(0 To 2)\nparts(2) = "green"\nparts = Split(Join(parts), " ", 2)\n' +
    'Main = Join(parts, "::")'), result('BLUE::red green'), pure)

  // Grow and shrink a sibling allocation underneath an active iterator.
  await check(fn(array + `Dim other() As String
Dim item As Variant
parts = Split("first")
other = Split("a b c")
For Each item In other
parts = Split("x y z")
Main = Main & item & parts(2)
parts = Split("reset")
Next item
Erase parts
parts = Split(Join(other))
Main = Main & Join(parts, "-")`), result('azbzcza-b-c'), pure)

  // Split arguments and Join's delimiter must each run exactly once in order.
  await check(fn(array + `Dim n As Long
parts = Split(Pick(n), Pick(n))
Main = Join(parts, Pick(n))`) + `
Private Function Pick(ByRef n As Long) As String
n = n + 1
Select Case n
Case 1
Pick = "red:blue"
Case 2
Pick = ":"
Case 3
Pick = "-"
End Select
End Function`, result('red-blue'), pure)

  // A failed RHS leaves the old array intact. Join on an erased array is
  // trappable as error 9 and must leave the receiving string untouched.
  await check(sub(array + `Dim label As String
parts = Split("old data")
On Error Resume Next
parts = Split(parts(2))
Cells(1, 1).Value = Err.Number
label = Join(parts)
Erase parts
Err.Clear
label = Join(parts)
Cells(1, 2).Value = Err.Number
Cells(1, 3).Value = label`), { messages: [], value: null, changes: [[0, 0, 0, 9], [0, 0, 1, 9], [0, 0, 2, 'old data']] })
  await check(sub(array + `Dim item As Variant
Dim x As Double
parts = Split("a b")
On Error GoTo Handle
For Each item In parts
x = 1 / 0
Next item
Exit Sub
Handle:
parts = Split("new")
Resume Next`), 'MacroUnsupportedError (change during For Each')

  // Binding checks every branch, including unreachable calls and attempts
  // to pass array values outside the two permitted built-in forms.
  const dead = body => sub(array + 'If False Then\n' + body + '\nEnd If')
  for (const body of [
    'MsgBox UCase()', 'MsgBox LCase("a", "b")', 'MsgBox InStr("a")', 'MsgBox InStr(1, "a", "b", 0)',
    'MsgBox Replace("a", "b")', 'MsgBox Replace("a", "b", "c", 1, -1, 0)',
    'parts = Split()', 'parts = Split("a", "b", -1, 0)', 'MsgBox Join()', 'MsgBox Join(parts, ",", 0)',
    'Call UCase("a")',
  ]) await check(dead(body), 'MacroUnsupportedError (built-in signature')
  for (const body of [
    'Dim x As String\nx = Split("a")', 'Dim x() As Variant\nx = Split("a")',
    'Dim x(0 To 1) As String\nx = Split("a")', 'parts(0) = Split("a")', 'MsgBox UCase(Split("a"))',
  ]) await check(dead(body), 'MacroUnsupportedError (Split target')
  for (const body of [
    'Dim x As String\nMsgBox Join(x)', 'Dim x() As Long\nMsgBox Join(x)', 'Dim x() As Variant\nMsgBox Join(x)',
    'Dim x(1 To 2, 1 To 2) As String\nMsgBox Join(x)', 'MsgBox Join((parts))', 'MsgBox Join(parts(0))',
    'MsgBox Join(Split("a b"))',
  ]) await check(dead(body), 'MacroUnsupportedError (Join source')
  await check(dead('Dim item As Variant\nFor Each item In parts\nparts = Split("x")\nNext item'), 'MacroUnsupportedError (array in use')
  await check(dead('Dim uCase As String'), 'MacroUnsupportedError (ambiguous declaration')
  await check(sub('') + '\nPrivate Sub Split()\nEnd Sub', 'MacroUnsupportedError (ambiguous procedure')
  await check(dead('MsgBox Replace("a", "b", "c", , 1)'), 'MacroSyntaxError (argument')
  await check(dead('MsgBox InStr(start:=1, "a", "b")'), 'MacroUnsupportedError (named argument')
  await check(dead('MsgBox LCase$("A")'), 'MacroUnsupportedError (character')
  await check(dead('MsgBox Split("a")(0)'), 'MacroUnsupportedError (indirect call')
  await check(dead('parts = Split(CreateObject("x"))'), 'MacroForbiddenError (createobject')
  await check(fn(array + 'If False Then\nparts = Split(Cells(1, 1).Value)\nEnd If'), 'MacroUnsupportedError (unbound member', pure)

  // Unmodeled argument errors and resource limits cannot be suppressed.
  for (const [body, error] of [
    ['MsgBox UCase("é")', 'MacroUnsupportedError (case mapping'],
    ['MsgBox LCase("İ")', 'MacroUnsupportedError (case mapping'],
    ['parts = Split("")', 'MacroUnsupportedError (empty Split'],
    ['parts = Split("a", ",", 0)', 'MacroUnsupportedError (empty Split'],
    ['ReDim parts(1 To 2, 1 To 1)\nMsgBox Join(parts)', 'MacroRuntimeError (array rank'],
    ['MsgBox Replace("😀", "a", "b", 2)', 'MacroLimitError (string bytes'],
  ]) await check(sub(array + staged + body), error)
  for (const body of [
    'MsgBox UCase(123)', 'MsgBox LCase(True)', 'Cells(1, 2).Value = InStr(Empty, "a")', 'Cells(1, 2).Value = InStr("a", 1)',
    'MsgBox Replace("a", False, "x")', 'MsgBox Replace("a", "x", 2)', 'parts = Split(1)', 'parts = Split("a", 1)',
    'parts = Split("a")\nMsgBox Join(parts, 1)',
  ]) await check(sub(array + staged + body), 'MacroUnsupportedError (expected string')
  for (const body of [
    'MsgBox InStr(1.0, "a", "b")', 'MsgBox Replace("a", "b", "c", "1")',
    'MsgBox Replace("a", "a", "c", 1, True)', 'parts = Split("a", " ", 1@)',
  ]) await check(sub(array + staged + body), 'MacroUnsupportedError (string index type')
  for (const body of [
    'MsgBox InStr(0, "a", "b")', 'MsgBox Replace("a", "b", "c", -1)',
    'MsgBox Replace("a", "a", "c", 1, -2)', 'parts = Split("a", ",", -2)',
  ]) await check(sub(array + staged + body), 'MacroRuntimeError (string argument')

  // Both string-producing operations must enforce the byte cap before
  // publishing a result. An astral character occupies four UTF-8 bytes.
  for (const body of [
    'Main = Len(Replace("xx", "x", chunk))',
    array + 'parts = Split("a b")\nparts(0) = chunk\nparts(1) = chunk\nMain = Len(Join(parts, ""))',
  ]) {
    const source = fn(body, 'Long', 'ByVal chunk As String')
    await check(source, result(32768), { pure: true, args: ['a'.repeat(16384)] })
    await check(source, result(16384), { pure: true, args: ['😀'.repeat(4096)] })
    for (const chunk of ['a'.repeat(16385), '😀'.repeat(4096) + 'x'])
      await check(source, 'MacroLimitError (string bytes', { pure: true, args: [chunk] })
  }
  const fields = fn(array + 'parts = Split(raw, ",")\nMain = UBound(parts)', 'Long', 'ByVal raw As String')
  await check(fields, result(4095), { pure: true, args: [','.repeat(4095)] })
  await check(fields, 'MacroLimitError (array elements', { pure: true, args: [','.repeat(4096)] })
  // Explicit limits stop enumeration even if the unsplit tail contains
  // thousands of delimiters. Repeated assignments reclaim array storage.
  await check(fn(array + 'Dim i As Long\nFor i = 1 To 3\nparts = Split(raw, ",", 3072)\nNext i\n' +
    'Main = Len(parts(3071))', 'Long', 'ByVal raw As String'), result(1025), { pure: true, args: [','.repeat(4096)] })
  await check(sub(array + 'Dim sibling(1 To 4095) As Long\n' + staged + 'parts = Split("a b")'), 'MacroLimitError (array elements')
  await check(fn('Dim a(1 To 4096) As Long\nMain = Middle()') + `
Private Function Middle() As String
Dim b(1 To 4096) As Long
Middle = Leaf()
End Function
Private Function Leaf() As String
Dim parts() As String
parts = Split("x")
Leaf = Join(parts)
End Function`, 'MacroLimitError (array storage', pure)

  // Repeated near-matches must spend work on the shared prefix, even if
  // there is no match and the result would be small.
  for (const body of [
    'MsgBox InStr(raw, pattern)', 'MsgBox Len(Replace(raw, pattern, ""))', 'parts = Split(raw, pattern)',
  ]) await check(sub(array + staged + 'Dim raw As String\nDim pattern As String\n' +
    'raw = Cells(2, 1).Value\npattern = Cells(2, 2).Value\n' + body), 'MacroLimitError (work budget', {
    workbook: [['Data', [[2, 1, 0, 'x'.repeat(4096)], [2, 2, 0, 'x'.repeat(1023) + 'z']]]],
  })

  // Clean inventory imports, retaining any slashes in the final description.
  await check(sub(array + `Dim row As Long
For row = 1 To 2
parts = Split(Cells(row, 1).Value, "/", 3)
parts(0) = UCase(Replace(Trim(parts(0)), "-", ""))
parts(1) = LCase(Trim(parts(1)))
parts(2) = Trim(parts(2))
Cells(row, 2).Value = Join(parts, "|")
Cells(row, 3).Value = InStr(parts(2), "/")
Next row`), {
    messages: [], value: null,
    changes: [[0, 0, 1, 'AB12|west|Blue/XL'], [0, 0, 2, 5], [0, 1, 1, 'CD34|east|Pack'], [0, 1, 2, 0]],
  }, { workbook: [['Data', [[1, 1, 0, ' ab-12 / West / Blue/XL '], [2, 1, 0, 'cd-34/EAST/Pack']]]] })
}
