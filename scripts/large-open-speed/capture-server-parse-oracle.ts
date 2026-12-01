/**
 * Freezes what the server's open parse produces, as hashes: `server/test/fixtures/server-parse-oracle.json`, checked by
 * `server/test/server-parse-oracle.test.ts`. Large-open-speed Part D feeds that parse a converted tree so it does not
 * re-read a large sheet's XML on a protected open; it must not change what the parse or the metrics produce.
 *
 * The parse is the one `server/src/render.ts` runs on a tiles open: `OfficePackage.load`, `projectPackage` under
 * `visible-only`, then `parseXlsx` with `valuePolicy: 'cached'` and `shareCellStyles`.
 *
 * The capture runs the open unseeded (`seedXml: false`), the reference that reads and parses every part's text. Run from
 * the repo root:
 *   bun scripts/large-open-speed/capture-server-parse-oracle.ts [outFile]
 *
 * Entry shape: `{ [inputId]: { cached, metrics, refused? } }`. `cached` is `hashDocument` of the parsed document and
 * `metrics` is `canonicalHash(computeMetrics(sheet))` per sheet. A load, projection or parse that throws is
 * `refused: '<step>: <message>'` with step `zip load`, `projection` or `parse`, so a change of step is visible.
 */
import { writeFileSync } from 'node:fs'
import { fileURLToPath } from 'node:url'
import JSZip from 'jszip'
import { OfficePackage } from '../../src/core/zip'
import { parseXlsx } from '../../src/xlsx/parse'
import { computeMetrics } from '../../src/xlsx/render'
import { projectPackage } from '../../server/src/policy'
import { FIXTURE_ZIP_DATE, patchSheetXml, patchXlsx } from '../../server/test/sheet-fixtures'
import { buildXlsx } from '../../src/testdata/ooxml-builders'
import { canonicalHash, hashDocument, parseOracleInputs, type ParseOracleInput } from './capture-parse-oracle'

export interface ServerParseOracleEntry { cached: string; metrics: string[]; refused?: string }

export const SERVER_PARSE_ORACLE_PATH = fileURLToPath(new URL('../../server/test/fixtures/server-parse-oracle.json', import.meta.url))

const byId = <T extends { id: string }>(a: T, b: T): number => (a.id < b.id ? -1 : a.id > b.id ? 1 : 0)

const baseXlsx = (): Promise<Uint8Array> => buildXlsx([{ name: 'S', rows: [{ r: 1, cells: [{ ref: 'A1', v: 1 }] }] }])

/** A one-sheet workbook whose worksheet part is replaced by `xml`. */
const withSheetXml = (xml: string) => async (): Promise<Uint8Array> => patchXlsx(await baseXlsx(), (zip) => patchSheetXml(zip, 0, () => xml))

const SHEET_NS = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'
const sheetWith = (body: string, head = ''): string => `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n${head}<worksheet xmlns="${SHEET_NS}">${body}</worksheet>`
const sheetData = (cellXml: string): string => `<sheetData><row r="1">${cellXml}</row></sheetData>`

/**
 * Small hand-built inputs, in memory, that pin the refusal step and message of a rejected open, plus one accepted sheet
 * whose text holds entity forms. A later change that moves a rejection from one step to another, or changes how the
 * entities decode, changes the frozen entry.
 */
export function serverOracleInputs(): ParseOracleInput[] {
  const inputs: ParseOracleInput[] = [
    { id: 'refusal:zip-unreadable', bytes: async () => new TextEncoder().encode('this is not a zip archive') },
    { id: 'refusal:projection-unclosed-tag', bytes: withSheetXml(sheetWith(`${sheetData('<c r="A1"><v>1</v></c>')}<unclosed>`)) },
    { id: 'refusal:projection-invalid-char-ref', bytes: withSheetXml(sheetWith(sheetData('<c r="A1" t="inlineStr"><is><t>a&#x0;b</t></is></c>'))) },
    { id: 'refusal:projection-doctype', bytes: withSheetXml(sheetWith(sheetData('<c r="A1"><v>1</v></c>'), '<!DOCTYPE worksheet [<!ENTITY e "x">]>')) },
    {
      id: 'refusal:parse-no-workbook',
      bytes: async () => {
        const zip = new JSZip()
        zip.file('[Content_Types].xml', `<?xml version="1.0" encoding="UTF-8"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="xml" ContentType="application/xml"/></Types>`, { date: new Date(Date.UTC(2026, 0, 1)) })
        zip.file('xl/worksheets/sheet1.xml', sheetWith(sheetData('<c r="A1"><v>1</v></c>')), { date: new Date(Date.UTC(2026, 0, 1)) })
        return zip.generateAsync({ type: 'uint8array', compression: 'DEFLATE' })
      },
    },
    { id: 'accepted:entity-text', bytes: withSheetXml(sheetWith(sheetData('<c r="A1" t="inlineStr"><is><t>a &amp;#65; b&#10;c</t></is></c>'))) },
    // Plain, strict numeric references only (no `&amp;#`), in a cell and in the shared strings: the converter accepts both parts.
    {
      id: 'accepted:numeric-ref-text',
      bytes: async () => patchXlsx(await baseXlsx(), async (zip) => {
        await patchSheetXml(zip, 0, () => sheetWith(sheetData('<c r="A1" t="inlineStr"><is><t>a&#10;b&#x1F600;c</t></is></c><c r="B1" t="s"><v>0</v></c>')))
        zip.file('xl/sharedStrings.xml', `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<sst xmlns="${SHEET_NS}" count="1" uniqueCount="1"><si><t>&#65;&#x42;</t></si></sst>`, { date: FIXTURE_ZIP_DATE })
      }),
    },
  ]
  return inputs.sort(byId)
}

/** Every input the server oracle covers: the shared corpus inputs and the hand-built ones, sorted by id. */
export async function serverParseOracleInputs(): Promise<ParseOracleInput[]> {
  return [...await parseOracleInputs(), ...serverOracleInputs()].sort(byId)
}

const refusal = (step: string, error: unknown): ServerParseOracleEntry => ({
  cached: '',
  metrics: [],
  refused: `${step}: ${error instanceof Error ? error.message : String(error)}`,
})

/**
 * Opens `input` as the server does and hashes the parsed document and each sheet's metrics. `seedXml` is the server's
 * tiles-open setting: the converted trees are seeded into the projected package. `false` is the reference open that
 * reads and parses every part's text, and is what the frozen entries are captured with. `onProjected` sees the projected
 * package before the parse, so a test can watch which parts the parse reads.
 */
export async function captureServerEntry(input: ParseOracleInput, seedXml = true, onProjected?: (pkg: OfficePackage) => void): Promise<ServerParseOracleEntry> {
  const bytes = await input.bytes()
  let original: OfficePackage
  try {
    original = await OfficePackage.load(bytes)
  } catch (error) {
    return refusal('zip load', error)
  }
  let projected: Awaited<ReturnType<typeof projectPackage>>
  try {
    projected = await projectPackage(original, 'xlsx', 'visible-only', { seedXml })
  } catch (error) {
    return refusal('projection', error)
  }
  onProjected?.(projected.pkg)
  let doc: Awaited<ReturnType<typeof parseXlsx>>
  try {
    doc = await parseXlsx(projected.pkg, { valuePolicy: 'cached', shareCellStyles: true })
  } catch (error) {
    return refusal('parse', error)
  }
  return { cached: hashDocument(doc), metrics: doc.sheets.map((s) => canonicalHash(computeMetrics(s))) }
}

export const serializeServerOracle = (oracle: Record<string, ServerParseOracleEntry>): string => {
  const sorted: Record<string, ServerParseOracleEntry> = {}
  for (const id of Object.keys(oracle).sort()) sorted[id] = oracle[id]
  return `${JSON.stringify(sorted, null, 1)}\n`
}

if (import.meta.main) {
  const oracle: Record<string, ServerParseOracleEntry> = {}
  for (const input of await serverParseOracleInputs()) oracle[input.id] = await captureServerEntry(input, false)
  const outPath = process.argv[2] ?? SERVER_PARSE_ORACLE_PATH
  writeFileSync(outPath, serializeServerOracle(oracle))
  const refused = Object.values(oracle).filter((e) => e.refused !== undefined).length
  console.log(`[server-parse-oracle] ${Object.keys(oracle).length} inputs (${refused} refused) -> ${outPath}`)
}
