/**
 * The server's open parse (`OfficePackage.load`, `projectPackage` under `visible-only`, `parseXlsx` with `cached` and
 * `shareCellStyles`) and `computeMetrics` for every corpus XLSX and sheet fixture and some hand-built refusals, against the oracle frozen before
 * large-open-speed Part D (`fixtures/server-parse-oracle.json`; see `scripts/large-open-speed/capture-server-parse-oracle.ts`).
 * Part D feeds the parse a converted tree; it must not change what the parse or the metrics produce.
 */
import { describe, expect, test } from 'bun:test'
import { readFileSync } from 'node:fs'
import { captureServerEntry, SERVER_PARSE_ORACLE_PATH, serverParseOracleInputs, type ServerParseOracleEntry } from '../../scripts/large-open-speed/capture-server-parse-oracle'

const frozen = JSON.parse(readFileSync(SERVER_PARSE_ORACLE_PATH, 'utf8')) as Record<string, ServerParseOracleEntry>
const inputs = await serverParseOracleInputs()

describe('server parse oracle', () => {
  test('every oracle entry has an input and every input an oracle entry', () => {
    expect(inputs.map((i) => i.id)).toEqual(Object.keys(frozen).sort((a, b) => (a < b ? -1 : a > b ? 1 : 0)))
    expect(inputs.length).toBeGreaterThan(0)
  })

  // The hand-built inputs pin the refusal step and message; an accepted entity-text sheet pins the decoding baseline.
  test('the hand-built refusals are frozen at the step that rejects them', () => {
    const step = (id: string): string | undefined => frozen[id]?.refused?.split(':')[0]
    expect(step('refusal:zip-unreadable')).toBe('zip load')
    expect(step('refusal:projection-unclosed-tag')).toBe('projection')
    expect(step('refusal:projection-invalid-char-ref')).toBe('projection')
    expect(step('refusal:projection-doctype')).toBe('projection')
    expect(step('refusal:parse-no-workbook')).toBe('parse')
    expect(frozen['accepted:entity-text']?.refused).toBeUndefined()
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
