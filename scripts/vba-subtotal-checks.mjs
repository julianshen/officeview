import assert from 'node:assert/strict'
import { createHash } from 'node:crypto'
import { readFileSync, writeFileSync } from 'node:fs'

const bytes = readFileSync(new URL('./vba-subtotal-cases.json', import.meta.url))
const spec = JSON.parse(bytes)
const digest = data => createHash('sha256').update(data).digest('hex')

export function recordSubtotals(values, worker, browser, formulas) {
  const path = process.env.OV_VBA_SUBTOTAL_OBSERVATIONS
  if (!path) return
  const data = { browser, workerSha256: digest(worker), manifestSha256: digest(bytes), values, formulas }
  writeFileSync(path, JSON.stringify(data, null, 2) + '\n', { flag: 'wx' })
}
const cells = spec.rows.flatMap((row, i) => row.flatMap((v, j) => v == null ? [] : [[i + 1, j + 1, 0, v]]))
const book = { workbook: [['Data', cells], ['Out', []]] }
const range = 'Range("B2:B9")'
const filter = 'Range("A1:B9").AutoFilter 1, "Keep"'
const call = (n, source = range) => 'WorksheetFunction.Subtotal(' + n + ', ' + source + ')'
const total = call(109)
const edit = (value, sheet = 1) => ({ messages: [], value: null, changes: [[sheet, 0, 3, value]] })
const filtered = { filter: [0, 0, 0, 8, 1, 2, 5] }
const output = 'Worksheets("Out").Range("D1").Value2 = '
const table = 'ActiveSheet.ListObjects("Sales")'
const column = table + '.ListColumns("Amount").DataBodyRange'

export async function subtotalChecks(check, sub) {
  const run = (body, expected, b = book) => check(sub(body), expected, b)
  const observed = []
  for (const [i, code] of spec.codes.entries()) {
    await run(filter + '\n' + output + call(code), reply => {
      assert.deepEqual(reply, { ...edit(spec.expected[i]), ...filtered })
      observed.push(reply.changes[0][3])
    })
    await run('Dim n As Double\n' + filter + '\nn = Application.' + call(code) +
      '\nActiveSheet.ShowAllData\nRange("D1").Value = n', edit(spec.expected[i], 0))
  }
  for (const code of [3,103]) {
    await run(output + call(code), edit(7))
    const count = output + call(code)
    await run('Range("B4").ClearContents\n' + filter + '\n' + count,
      { ...filtered, ...edit(4), changes: [[0,3,1,null],[1,0,3,4]] })
    await run('Range("B9").Value2 = False\n' + filter + '\n' + count,
      { ...filtered, ...edit(6), changes: [[0,8,1,false],[1,0,3,6]] })
    await run('Range("B9").Value2 = "7"\n' + filter + '\n' + count, 'MacroUnsupportedError (summary text')
    await run('On Error Resume Next\nMsgBox "discard"\n' + filter + '\n' + count,
      'MacroUnsupportedError (subtotal input', { workbook: [['Data',[...cells,[9,2,1,1]]],['Out',[]]] })
    await run(filter + '\n' + count, { ...filtered, ...edit(5) },
      { workbook: [['Data', cells.map(x => x[0] === 7 && x[1] === 2 ? [7,2,0,''] : x)],['Out',[]]] })
  }
  await run(output + total, edit(105))
  await run(filter + '\nActiveSheet.ShowAllData\n' + output + total, edit(105))
  await run(filter + '\nRange("A1:B9").AutoFilter 1, "Drop"\n' + output + total,
    { ...edit(95.25), filter: [0, 0, 0, 8, 1, 1, 3, 4, 6, 7, 8] })
  await run('Dim d As Range\nSet d = ' + range + '\n' + filter + '\n' + output + call(9, 'd'),
    { ...edit(9.75), ...filtered })
  await run(filter + '\n' + output + call(2, 'Worksheets("Data").Range("B2:B9")'),
    { ...edit(3), ...filtered })
  const tab = { ...book, tableRows: [0], tables: [[0, 'Sales', 1, 1, 9, 2, spec.rows[0]]],
    workbook: [['Data', cells.map(([r,c,f,v]) => [r,c,r === 1 ? 1 : f,v])], ['Out', []]] }
  await run(table + '.Range.AutoFilter 1, "Keep"\n' + output + call(9, column), { ...edit(9.75), ...filtered }, tab)
  await run('Range("B4").Value2 = 10\n' + filter + '\n' + output + total,
    { ...filtered, messages: [], value: null, changes: [[0,3,1,10],[1,0,3,22.75]] })
  const none = filter.replace('Keep', 'None')
  for (const code of [2,3,4,5,9,103]) await run(none + '\n' + output + call(code),
    { ...edit(0), filter: [0,0,0,8,1,1,2,3,4,5,6,7,8] })
  await run(none + '\n' + output + call(1), 'MacroRuntimeError (division by zero')
  await run('Dim n As Double\nOn Error Resume Next\n' + none + '\nn = ' + call(101) + '\n' + output + 'Err.Number',
    { ...edit(1004), filter: [0,0,0,8,1,1,2,3,4,5,6,7,8] })
  for (const bad of [0,6,7,8,10,11,100,106,110,209,'1.0','"9"','1 + 8','n'])
    await run('Dim n As Long\nIf False Then\n' + output + call(bad) + '\nEnd If','MacroUnsupportedError')
  for (const bad of ['9','9, 2','9, ' + range + ', ' + range,'9, ' + range + '.Value2','9, Range("B2").Resize(8,1)'])
    await run(output + 'WorksheetFunction.Subtotal(' + bad + ')','MacroUnsupportedError')
  for (const ref of ['B1:B9','B2:B8','C2:C9','A2:B9','B2'])
    await run(filter + '\n' + output + call(9, 'Range("' + ref + '")'), 'MacroUnsupportedError (subtotal range')
  for (const bad of ['Range("B3").Value2','WorksheetFunction.Sum(' + range + ')','WorksheetFunction.Count(' + range + ')'])
    await run(filter + '\n' + output + bad,'MacroUnsupportedError (filtered sheet')
  await run(filter + '\nRange("D1").Value = ' + total, 'MacroUnsupportedError (filtered sheet')
  const late = 'On Error Resume Next\nRange("D1").Value = 1\nMsgBox "discard"\n' + filter + '\n' + output + total
  for (const [state,v,reason] of [[1,7,'subtotal input'],[2,null,'unavailable cell'],[4,7,'summary date'],[16,'7','summary text']]) {
    const bad = r => ({ workbook: [['Data', cells.map(x => x[0] === r && x[1] === 2 ? [r,2,state,v] : x)], ['Out', []]] })
    await run(late,'MacroUnsupportedError (' + reason, bad(8))
    await run(filter + '\n' + output + total, { ...edit(9.75), ...filtered }, bad(6))
  }
  await run('Range("B9").Value = "7"\n' + filter + '\n' + output + total,'MacroUnsupportedError (summary text')
  await run(output + call(9,'Range("B1:B1024")'),edit(105))
  await run(output + call(9,'Range("B1:B1025")'),'MacroLimitError (range elements')
  await run(output + total,'MacroRuntimeError (overflow',{workbook:[['Data',[[2,2,0,1e308],[3,2,0,1e308]]],['Out',[]]]})
  return observed
}

// Formula-only requests. Hidden and nonnumeric positions have no payload.
export async function subtotalChainChecks(check) {
  const num = n => [0, n], ref = n => [1, n], ignored = [18], op = code => [21, code]
  const pack = column => [...column, [8, column.length, 1]]
  const chain = spec.codes.map(code => {
    const data = spec.rows.slice(1).map(([, value], i) => {
      if (spec.hidden.includes(i + 2) || value === null) return ignored
      if (code === 3 || code === 103) return num(1)
      return typeof value === 'number' ? num(value) : ignored
    })
    return [...pack(data), op(code)]
  })
  const outputs = spec.codes.map((_, i) => [ref(i), num(2), [5]])
  let results
  await check('', reply => {
    assert.deepEqual(reply, [...spec.expected, ...spec.doubled])
    results = reply
  }, { chain: [...chain, ...outputs], batch: Array.from({ length: chain.length + outputs.length }, (_, i) => i) })
  const run = (ops, expected) => check('', expected, { dependent: true, chain: [ops] })
  for (const code of [2,3,4,5,9,103]) await run([...pack([ignored, ignored]), op(code)], [0])
  await check('', [0,1], { dependent: true, chain: [[num(0)], [...pack([ignored, ref(0)]),op(103)]] })
  await check('', 'MacroUnsupportedError (subtotal input', { dependent: true,
    chain: [[...pack([num(1)]),op(3)], [...pack([ref(0)]),op(103)]] })
  await run([...pack([ignored]), op(101)], 'MacroRuntimeError (division by zero')
  await run([...pack([num(1e308),num(1e308)]), op(9)], 'MacroRuntimeError (overflow')
  await run([...pack([num(-9), num(-3)]), op(4)], [-3])
  await run([...pack([num(11), num(2)]), op(105)], [2])
  for (const code of [0,6,10,106,111,4294967295])
    await run([...pack([num(1)]),op(code)],'MacroUnsupportedError (subtotal code')
  await run([op(1)], 'MacroUnsupportedError (chain operands')
  for (const operands of [[num(1)], [[11,'x']], pack([[11,'x']]), [num(1),num(2),[8,1,2]]])
    await run([...operands,op(9)], 'MacroUnsupportedError (subtotal operands')
  const subtotal = i => [...pack([ref(i), ignored, num(2)]), op(109)]
  await check('', [6,8], { dependent: true, chain: [[num(2),num(3),[5]], subtotal(0)] })
  await check('', 'MacroRuntimeError (division by zero', { dependent: true,
    chain: [[num(1),num(0),[6]], subtotal(0)] })
  // Reject both direct and transitive nesting before the first division runs.
  const bad = [[num(1),num(0),[6]], subtotal(0)]
  for (const tail of [[subtotal(1)], [[ref(1),num(2),[5]], subtotal(2)]])
    await check('', 'MacroUnsupportedError (subtotal input', { dependent: true, chain: [...bad, ...tail] })
  await check('Function Id() As Double\nEnd Function', 'MacroUnsupportedError (subtotal mode', { chain: [chain[0]] })
  await run([...pack(Array(1024).fill(num(1))), op(109)], [1024])
  await run([...pack(Array(1025).fill(ignored)), op(109)], 'MacroLimitError (range elements')
  const repeated = n => Array.from({ length: n }, (_, i) => [...pack([num(2)]),op(9),...(i ? [[3]] : [])]).flat()
  await run(repeated(32),[64])
  await run(repeated(33),'MacroLimitError (chain calls')
  return results
}
