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

// The numeric-reference input is frozen from an unseeded capture. The per-input test above compares the seeded capture
// (the server's setting) with that entry; these tests prove the input really takes the seeded path.
import { spyOn } from 'bun:test'
import JSZip from 'jszip'

const NUMERIC_REF_ID = 'accepted:numeric-ref-text'
const SEEDED_PARTS = ['xl/worksheets/sheet1.xml', 'xl/sharedStrings.xml']

/** How many times each part's text was read between the projection and the end of the parse. */
async function textReads(seedXml: boolean): Promise<{ reads: Record<string, number>; entry: ServerParseOracleEntry }> {
  const input = inputs.find((i) => i.id === NUMERIC_REF_ID)!
  let spy: { mock: { calls: unknown[][] } } | undefined
  const entry = await captureServerEntry(input, seedXml, (pkg) => { spy = spyOn(pkg, 'text') })
  const reads: Record<string, number> = Object.fromEntries(SEEDED_PARTS.map((p) => [p, 0]))
  for (const [p] of spy!.mock.calls) if (typeof p === 'string' && p in reads) reads[p]++
  return { reads, entry }
}

describe('server parse oracle numeric-reference input', () => {
  test('holds plain numeric references in a cell and in the shared strings, and no `&amp;#`', async () => {
    const input = inputs.find((i) => i.id === NUMERIC_REF_ID)!
    const zip = await JSZip.loadAsync(await input.bytes())
    const sheet = await zip.file('xl/worksheets/sheet1.xml')!.async('string')
    const strings = await zip.file('xl/sharedStrings.xml')!.async('string')
    expect(sheet).toContain('a&#10;b&#x1F600;c')
    expect(strings).toContain('&#65;&#x42;')
    expect(sheet + strings).not.toContain('&amp;#')
    expect(frozen[NUMERIC_REF_ID]?.refused).toBeUndefined()
  })

  test('the seeded parse reads no text of its worksheet or shared strings, and equals the frozen entry', async () => {
    const { reads, entry } = await textReads(true)
    expect(reads).toEqual({ 'xl/worksheets/sheet1.xml': 0, 'xl/sharedStrings.xml': 0 })
    expect(entry).toEqual(frozen[NUMERIC_REF_ID])
  })

  test('the unseeded parse reads both parts, so the zero above is the seed and not a broken spy', async () => {
    const { reads, entry } = await textReads(false)
    expect(reads).toEqual({ 'xl/worksheets/sheet1.xml': 1, 'xl/sharedStrings.xml': 1 })
    expect(entry).toEqual(frozen[NUMERIC_REF_ID])
  })
})
