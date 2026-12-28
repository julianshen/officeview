// Only the synthetic click harness calls these procedures. Record the replies
// before comparison so the evidence never substitutes an expected answer.
import assert from 'node:assert/strict'
import { readFileSync, writeFileSync } from 'node:fs'
import { createHash } from 'node:crypto'

const hash = bytes => createHash('sha256').update(bytes).digest('hex')
const bytes = readFileSync(new URL('./vba-edge-cases.json', import.meta.url))
const cases = JSON.parse(bytes)
const cells = cases.rows.flatMap((row, i) => row.flatMap((v, j) => v === null ? [] : [[i + 1, j + 1, 0, v]]))
const book = { workbook: [['Data', cells]] }
const target = 'Range("A1:F7")'

export async function edgeChecks(check, sub) {
  const results = []
  for (const { id, keys, order } of cases.sorts) {
    const options = keys.map((k, i) => 'Key' + (i + 1) + ':=Range("' + String.fromCharCode(64 + Math.abs(k)) +
      '2"), Order' + (i + 1) + ':=xl' + (k < 0 ? 'Descending' : 'Ascending'))
    const source = sub(target + '.Sort ' + options.join(', ') + ', Header:=xlYes')
    await check(source, ({ changes, ...rest }) => {
      assert.deepEqual(rest, { messages: [], value: null })
      const rows = structuredClone(cases.rows)
      for (const [sheet, row, col, value] of changes ?? []) {
        assert.ok(sheet === 0 && row >= 1 && row <= 6 && col >= 0 && col < 6)
        rows[row][col] = value
      }
      results.push({ id, values: rows.slice(1).map(row => row[0]) })
      assert.deepEqual(rows, [cases.rows[0], ...order.map(i => cases.rows[i])], id)
    }, book)
  }
  for (const { id, fields, mask } of cases.filters) {
    const body = fields.map(([field, first, next]) => target + '.AutoFilter ' + field + ', ' + JSON.stringify(first) +
      (next === undefined ? '' : ', Operator:=xlOr, Criteria2:=' + JSON.stringify(next))).join('\n')
    await check(sub(body), ({ filter, ...rest }) => {
      assert.deepEqual(rest, { messages: [], value: null })
      assert.deepEqual(filter.slice(0, 5), [0, 0, 0, 6, 5])
      const hidden = filter.slice(5)
      assert.deepEqual(hidden, [1, 2, 3, 4, 5, 6].filter(i => !(mask & cases.rows[i][5])), id)
      const visible = cases.rows.slice(1).reduce((n, row, i) => n + (hidden.includes(i + 1) ? 0 : row[5]), 0)
      results.push({ id, values: [visible] })
    }, book)
  }
  for (const { id, formula, expected, fn, value } of [...cases.lookups, ...cases.rounding, ...cases.conversions]) {
    const expr = fn ? fn + '(' + value + ')' : 'WorksheetFunction.' +
      formula.replace(/\$([A-F])\$2:\$\1\$7/g, (_, col) => 'Range("' + col + '2:' + col + '7")')
    await check(sub('Range("H1").Value2 = ' + expr), reply => {
      assert.deepEqual(reply, { messages: [], value: null, changes: [[0, 0, 7, expected]] }, id)
      results.push({ id, values: [reply.changes[0][3]] })
    }, book)
  }
  return results
}

export function recordEdges(results, worker, browser) {
  const path = process.env.OV_VBA_EDGE_OBSERVATIONS
  if (!path) return
  const report = { browser, manifestSha256: hash(bytes), workerSha256: hash(worker), results }
  writeFileSync(path, JSON.stringify(report, null, 2) + '\n', { flag: 'wx' })
}
