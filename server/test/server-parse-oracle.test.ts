/**
 * The server's open parse (`OfficePackage.load`, `projectPackage` under `visible-only`, `parseXlsx` with `cached` and
 * `shareCellStyles`) and `computeMetrics` for every corpus XLSX and sheet fixture, against the oracle frozen before
 * large-open-speed Part D (`fixtures/server-parse-oracle.json`; see `scripts/large-open-speed/capture-server-parse-oracle.ts`).
 * Part D feeds the parse a converted tree; it must not change what the parse or the metrics produce.
 */
import { describe, expect, test } from 'bun:test'
import { readFileSync } from 'node:fs'
import { parseOracleInputs } from '../../scripts/large-open-speed/capture-parse-oracle'
import { captureServerEntry, SERVER_PARSE_ORACLE_PATH, type ServerParseOracleEntry } from '../../scripts/large-open-speed/capture-server-parse-oracle'

const frozen = JSON.parse(readFileSync(SERVER_PARSE_ORACLE_PATH, 'utf8')) as Record<string, ServerParseOracleEntry>
const inputs = await parseOracleInputs()

describe('server parse oracle', () => {
  test('every oracle entry has an input and every input an oracle entry', () => {
    expect(inputs.map((i) => i.id)).toEqual(Object.keys(frozen).sort((a, b) => (a < b ? -1 : a > b ? 1 : 0)))
    expect(inputs.length).toBeGreaterThan(0)
  })

  for (const input of inputs) {
    // oneMillionSort parses a million rows.
    test(`server open parse + metrics oracle ${input.id}`, async () => {
      const expected = frozen[input.id]
      expect(expected, `no oracle entry for ${input.id}`).toBeDefined()
      expect(await captureServerEntry(input)).toEqual(expected)
    }, input.id === 'fixture:oneMillionSort' ? 180_000 : 120_000)
  }
})
