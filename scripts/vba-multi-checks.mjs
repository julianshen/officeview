import assert from 'node:assert/strict'
import { createHash } from 'node:crypto'
import { readFileSync, writeFileSync } from 'node:fs'

const excel = JSON.parse(readFileSync(new URL('../validation/vba-native/2026-12-29/multi-excel.json', import.meta.url)))
// Materialized prices for procedures. Calculated cells remain unavailable
// to procedures and are tested in the separately confirmed viewer run.
const rows = [
  ['Status','Price','Quantity','Total','Shipping','Credits','Code'],
  ['Unpaid',12.5,2,25,3,2,'x'], ['Paid',999,9,8991,111,900,'hidden'],
  ['Unpaid',-2,3,-6,null,0,false], ['Unpaid',0,4,0,1.5,-1,null],
]
const cells = rows.flatMap((row, r) => row.flatMap((value, c) => value === null ? [] : [[r+1,c+1,r ? 0 : 1,value]]))
const book = { workbook: [['Data',cells],['Out',[]]], tableRows: [0], tables: [[0,'Orders',1,1,5,7,rows[0]]] }
const layouts = [[[3],[4]], [[3,4]], [[3],[5]], [[3,4],[4]], [[3],[4],[6]], [[4],[4]]]
const table = 'ActiveSheet.ListObjects("Orders")'
const filter = table + '.Range.AutoFilter 1, "Unpaid"\n'
const field = ([a,b]) => b ? 'Range("D2:E5")' : table + '.ListColumns("' + rows[0][a] + '").DataBodyRange'
const put = 'Worksheets("Out").Range("A1").Value2 = '
const total = (args, code = 109) => 'WorksheetFunction.Subtotal(' + code + ',' + args + ')'
const answer = n => ({ messages: [], value: null, filter: [0,0,0,4,6,2], changes: [[1,0,0,n]] })
const num = n => [0,n], pack = (h,w) => [8,h,w], op = (argc, code = 109) => [22,code,argc]

export async function multiChecks(check, sub) {
  const procedure = [], formulas = []
  const run = (body, expected, options = book) => check(sub(body), expected, options)
  for (const [i, fields] of layouts.entries()) {
    const chain = []
    for (const [j, code] of excel.codes.entries()) {
      await run(filter + put + total(fields.map(field).join(','), code), reply => {
        assert.deepEqual(reply, answer(excel.results[i * 12 + j]))
        procedure.push(reply.changes[0][3])
      })
      const ops = []
      for (const columns of fields) {
        for (const r of [1,2,3,4]) for (const col of columns) {
          const v = rows[r][col]
          ops.push(r === 2 || v === null ? [18] : code === 3 || code === 103 ? num(1) : typeof v === 'number' ? num(v) : [18])
        }
        ops.push(pack(4,columns.length))
      }
      chain.push([...ops,op(fields.length,code)])
    }
    await check('', reply => {
      assert.deepEqual(reply, excel.results.slice(i * 12, i * 12 + 12))
      formulas.push(...reply)
    }, { chain, batch: chain.map((_, j) => j) })
  }
  const a = 'Range("D2:D5")', b = 'Range("E2:E5")'
  await run(filter + put + total(Array(29).fill(a).join(',')), answer(29 * 19))
  await run('Dim d As Range\nSet d = ' + a + '\n' + filter + put + total('d,' + b), answer(23.5))
  await run(put + total(a + ',' + b), { messages: [], value: null, changes: [[1,0,0,9125.5]] })
  for (const args of [Array(30).fill(a).join(','), a + ',1', a + ',Range("E2").Resize(4,1)'])
    await run('If False Then\n' + put + total(args) + '\nEnd If', 'MacroUnsupportedError')
  const pending = 'On Error Resume Next\nMsgBox "discard"\nRange("B2").Value2 = 4\n' + filter + put
  for (const last of ['Range("D2:H5")','Range("D2:E4")','Worksheets("Out").Range("D2:D5")'])
    await run(pending + total(a + ',' + last), 'MacroUnsupportedError (subtotal range')
  for (const [state, reason] of [[1,'subtotal input'],[2,'unavailable cell'],[4,'summary date']]) {
    const changed = cells.map(([r,c,f,v]) => r === 5 && c === 5 ? [r,c,state,state === 2 ? null : 7] : [r,c,f,v])
    await run(pending + total(a + ',' + b), 'MacroUnsupportedError (' + reason, { ...book, workbook: [['Data',changed],['Out',[]]] })
  }

  const test = (ops, expected) => check('', expected, { chain: [ops], dependent: true })
  const one = [num(2),pack(1,1)]
  await test([...Array(29).fill(one).flat(), op(29)], [58])
  for (const count of [0,30,4294967295]) await test([...one,op(count)],'MacroUnsupportedError (subtotal arguments')
  await test([...one,op(2)],'MacroUnsupportedError (chain operands')
  for (const bad of [[num(1)],[[11,'x'],pack(1,1)],[num(1),num(2),pack(2,1)]])
    await test([...one,...bad,op(2)],'MacroUnsupportedError (subtotal operands')
  await test([...one,num(1),[18],pack(1,2),op(2,106)], 'MacroUnsupportedError (subtotal code')
  await test([[18],[18],pack(1,2),[18],pack(1,1),op(2,101)],'MacroRuntimeError (division by zero')
  await test([num(1e308),pack(1,1),num(1e308),pack(1,1),op(2)],'MacroRuntimeError (overflow')
  await check('Function Id() As Double\nEnd Function','MacroUnsupportedError (subtotal mode',{chain:[[...one,op(1)]]})
  // Reject a nested subtotal at the far end of a rectangle before even
  // evaluating the earlier division by zero.
  await check('', 'MacroUnsupportedError (subtotal input', { dependent: true, chain: [
    [num(1),num(0),[6]], [[1,0],pack(1,1),[21,9]], [[1,1],num(2),[5]],
    [...one,[1,2],num(1),pack(1,2),op(2)],
  ] })
  return { procedure, formulas }
}

export function recordMulti(observations, worker, browser) {
  const path = process.env.OV_VBA_MULTI_OBSERVATIONS
  if (path) writeFileSync(path, JSON.stringify({
    browser, workerSha256: createHash('sha256').update(worker).digest('hex'), ...observations,
  }, null, 2) + '\n', { flag: 'wx' })
}
