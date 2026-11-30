/**
 * Freezes what the server's open parse produces, as hashes: `server/test/fixtures/server-parse-oracle.json`, checked by
 * `server/test/server-parse-oracle.test.ts`. Large-open-speed Part D feeds that parse a converted tree so it does not
 * re-read a large sheet's XML on a protected open; it must not change what the parse or the metrics produce.
 *
 * The parse is the one `server/src/render.ts` runs on a tiles open: `OfficePackage.load`, `projectPackage` under
 * `visible-only`, then `parseXlsx` with `valuePolicy: 'cached'` and `shareCellStyles`.
 *
 * Run from the repo root at a commit whose server open is the reference:
 *   bun scripts/large-open-speed/capture-server-parse-oracle.ts [outFile]
 *
 * Entry shape: `{ [inputId]: { cached, metrics, refused? } }`. `cached` is `hashDocument` of the parsed document and
 * `metrics` is `canonicalHash(computeMetrics(sheet))` per sheet. A load, projection or parse that throws is
 * `refused: '<step>: <message>'` with step `zip load`, `projection` or `parse`, so a change of step is visible.
 */
import { writeFileSync } from 'node:fs'
import { fileURLToPath } from 'node:url'
import { OfficePackage } from '../../src/core/zip'
import { parseXlsx } from '../../src/xlsx/parse'
import { computeMetrics } from '../../src/xlsx/render'
import { projectPackage } from '../../server/src/policy'
import { canonicalHash, hashDocument, parseOracleInputs, type ParseOracleInput } from './capture-parse-oracle'

export interface ServerParseOracleEntry { cached: string; metrics: string[]; refused?: string }

export const SERVER_PARSE_ORACLE_PATH = fileURLToPath(new URL('../../server/test/fixtures/server-parse-oracle.json', import.meta.url))

const refusal = (step: string, error: unknown): ServerParseOracleEntry => ({
  cached: '',
  metrics: [],
  refused: `${step}: ${error instanceof Error ? error.message : String(error)}`,
})

/** Opens `input` as the server does and hashes the parsed document and each sheet's metrics. */
export async function captureServerEntry(input: ParseOracleInput): Promise<ServerParseOracleEntry> {
  const bytes = await input.bytes()
  let original: OfficePackage
  try {
    original = await OfficePackage.load(bytes)
  } catch (error) {
    return refusal('zip load', error)
  }
  let projected: Awaited<ReturnType<typeof projectPackage>>
  try {
    projected = await projectPackage(original, 'xlsx', 'visible-only')
  } catch (error) {
    return refusal('projection', error)
  }
  try {
    const doc = await parseXlsx(projected.pkg, { valuePolicy: 'cached', shareCellStyles: true })
    return { cached: hashDocument(doc), metrics: doc.sheets.map((s) => canonicalHash(computeMetrics(s))) }
  } catch (error) {
    return refusal('parse', error)
  }
}

export const serializeServerOracle = (oracle: Record<string, ServerParseOracleEntry>): string => {
  const sorted: Record<string, ServerParseOracleEntry> = {}
  for (const id of Object.keys(oracle).sort()) sorted[id] = oracle[id]
  return `${JSON.stringify(sorted, null, 1)}\n`
}

if (import.meta.main) {
  const oracle: Record<string, ServerParseOracleEntry> = {}
  for (const input of await parseOracleInputs()) oracle[input.id] = await captureServerEntry(input)
  const outPath = process.argv[2] ?? SERVER_PARSE_ORACLE_PATH
  writeFileSync(outPath, serializeServerOracle(oracle))
  const refused = Object.values(oracle).filter((e) => e.refused !== undefined).length
  console.log(`[server-parse-oracle] ${Object.keys(oracle).length} inputs (${refused} refused) -> ${outPath}`)
}
