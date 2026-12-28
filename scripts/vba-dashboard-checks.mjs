import assert from 'node:assert/strict'
import { createHash } from 'node:crypto'
import { readFileSync, writeFileSync } from 'node:fs'

const manifest = readFileSync(new URL('./vba-dashboard-cases.json', import.meta.url))
const { rows, cases, codes } = JSON.parse(manifest)
const digest = data => createHash('sha256').update(data).digest('hex')
const cells = rows.flatMap((row, i) => row.flatMap((v, j) => v == null ? [] : [[i + 1, j + 1, 0, v]]))
const book = { workbook: [['Data', cells], ['Dashboard', []]] }
const num = n => [0,n], ref = n => [1,n], ignored = [18]

export async function dashboardChecks(check, sub) {
  const observations = []
  for (const { sheet, fields, visible } of cases) {
    const calls = fields.map(([field, first, op, second]) =>
      'Range("A1:E8").AutoFilter ' + field + ', "' + first + '"' +
      (op ? ', Operator:=xl' + op + ', Criteria2:="' + second + '"' : ''))
    let selected
    await check(sub(calls.join('\n')), reply => {
      const hidden = rows.slice(1).map((_, i) => i + 1).filter(i => !visible.includes(i + 1))
      assert.deepEqual(reply, { messages: [], value: null, filter: [0,0,0,7,4,...hidden] })
      selected = rows.slice(1).map((_, i) => i + 2).filter(r => !reply.filter.slice(5).includes(r - 1))
    }, book)
    const prices = selected.map(r => rows[r - 1][2])
    const sum = prices.reduce((a, b) => a + b)
    const column = rows.slice(1).map((row, i) => selected.includes(i + 2) ? num(row[2]) : ignored)
    const chain = codes.map(code => [...column, [8,column.length,1], [21,code]])
    chain.push([ref(1),num(2),[5]])
    await check('', results => {
      assert.deepEqual(results, [sum, sum, prices.length, Math.max(...prices), Math.min(...prices), sum * 2])
      observations.push({ sheet, visible: selected, results })
    }, { chain, batch: chain.map((_, i) => i) })
  }
  return observations
}

export function recordDashboard(cases, worker, browser) {
  const path = process.env.OV_VBA_DASHBOARD_OBSERVATIONS
  if (path) writeFileSync(path, JSON.stringify({
    browser, workerSha256: digest(worker), manifestSha256: digest(manifest), cases,
  }, null, 2) + '\n', { flag: 'wx' })
}
