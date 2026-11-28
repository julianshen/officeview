import { expect, test } from 'bun:test'
import { readFileSync } from 'node:fs'
import { oracleInputs, ORACLE_PATH, projectEntry, type OracleEntry } from '../../scripts/large-open-speed/capture-projection-oracle'

// Frozen output of today's `visible-only` projection, per part (see the capture script). Part B
// must leave every hash, diagnostic and refusal unchanged; regenerate only when the owner says so.
const oracle = JSON.parse(readFileSync(ORACLE_PATH, 'utf8')) as Record<string, OracleEntry>
const inputs = await oracleInputs()

test('every oracle entry has an input and every input an oracle entry', () => {
  expect(inputs.map((i) => i.id)).toEqual(Object.keys(oracle).sort((a, b) => (a < b ? -1 : a > b ? 1 : 0)))
  expect(inputs.length).toBeGreaterThan(0)
})

for (const input of inputs) {
  test(`projection oracle ${input.id}`, async () => {
    const expected = oracle[input.id]
    expect(expected, `no oracle entry for ${input.id}`).toBeDefined()
    const actual = await projectEntry(input)
    expect(actual.refused).toBe(expected.refused)
    expect(Object.keys(actual.parts)).toEqual(Object.keys(expected.parts))
    for (const path of Object.keys(expected.parts)) expect(actual.parts[path], `${input.id}: ${path}`).toBe(expected.parts[path])
    expect(actual.diagnostics).toEqual(expected.diagnostics)
  }, 120000)
}
