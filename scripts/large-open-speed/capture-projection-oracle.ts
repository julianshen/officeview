/**
 * Freezes the `visible-only` projection (`projectPackage`) as a per-part oracle:
 * `server/test/fixtures/projection-oracle.json`. Large-open-speed Part B changes how the
 * hidden-content strip works but never what it emits, so `server/test/projection-oracle.test.ts`
 * re-projects every input and compares it to this file, unchanged, after each task.
 *
 * Run from the repo root at a commit whose projection is the reference:
 *   bun scripts/large-open-speed/capture-projection-oracle.ts
 *
 * Entry shape: `{ [fileId]: { refused?: string; parts: { [path]: sha256hex }; diagnostics: string[] } }`.
 * `fileId` is the corpus file name, `hidden:<fixture id>`, or `hidden-aug:<fixture id>` (the comment
 * fixtures with their comment part added). A diagnostic is `code|part|element|attr|value`, unset
 * fields as empty strings. Hashes cover each output part's uncompressed bytes.
 */
import { createHash } from 'node:crypto'
import { readFileSync, writeFileSync } from 'node:fs'
import { fileURLToPath } from 'node:url'
import { OfficePackage } from '../../src/core/zip'
import { projectPackage, type PolicyDiagnostic } from '../../server/src/policy'
import { augmentedFixtures } from '../../server/test/fixtures'
import { hiddenFixtures } from '../stream-s0/hidden-fixtures'

export interface OracleEntry { refused?: string; parts: Record<string, string>; diagnostics: string[] }
export interface OracleInput { id: string; kind: 'docx' | 'xlsx' | 'pptx'; bytes: () => Uint8Array }

const repoRoot = fileURLToPath(new URL('../../', import.meta.url))
export const ORACLE_PATH = fileURLToPath(new URL('../../server/test/fixtures/projection-oracle.json', import.meta.url))

// The shared corpus enumerator resolves its roots from cwd at import time.
const listCorpus = await (async () => {
  const saved = process.cwd()
  process.chdir(repoRoot)
  try { return (await import('../stream-s0/corpus')).listCorpus } finally { process.chdir(saved) }
})()

/** Every input the oracle covers: each corpus file, each hidden fixture, and the augmented comment fixtures. */
export async function oracleInputs(): Promise<OracleInput[]> {
  const out: OracleInput[] = listCorpus().map((f) => ({ id: f.name, kind: f.kind, bytes: () => readFileSync(f.path) }))
  for (const f of await hiddenFixtures()) out.push({ id: `hidden:${f.id}`, kind: f.kind, bytes: () => f.withHidden })
  // The plain comment fixtures carry no comment part; the augmented ones exercise the comment strip.
  for (const f of await augmentedFixtures()) {
    if (f.id === 'xlsx-comment' || f.id === 'docx-comment') out.push({ id: `hidden-aug:${f.id}`, kind: f.kind, bytes: () => f.withHidden })
  }
  return out.sort((a, b) => (a.id < b.id ? -1 : a.id > b.id ? 1 : 0))
}

export const formatDiagnostic = (d: PolicyDiagnostic): string => `${d.code}|${d.part}|${d.element}|${d.attr ?? ''}|${d.value ?? ''}`

export async function projectEntry(input: OracleInput): Promise<OracleEntry> {
  let original: OfficePackage
  try {
    original = await OfficePackage.load(input.bytes())
  } catch (error) {
    // Malformed fuzzer input (the corpus's poi-crash-*): admission rejects it before projection ever runs.
    return { refused: `zip load: ${error instanceof Error ? error.message : String(error)}`, parts: {}, diagnostics: [] }
  }
  let projected: Awaited<ReturnType<typeof projectPackage>>
  try {
    projected = await projectPackage(original, input.kind, 'visible-only')
  } catch (error) {
    return { refused: error instanceof Error ? error.message : String(error), parts: {}, diagnostics: [] }
  }
  const parts: Record<string, string> = {}
  for (const path of [...projected.pkg.paths()].sort()) {
    const bytes = await projected.pkg.bytes(path)
    if (!bytes) throw new Error(`projected part vanished: ${path}`)
    parts[path] = createHash('sha256').update(bytes).digest('hex')
  }
  return { parts, diagnostics: projected.diagnostics.map(formatDiagnostic) }
}

export const serializeOracle = (oracle: Record<string, OracleEntry>): string => {
  const sorted: Record<string, OracleEntry> = {}
  for (const id of Object.keys(oracle).sort()) {
    const e = oracle[id]
    const parts: Record<string, string> = {}
    for (const p of Object.keys(e.parts).sort()) parts[p] = e.parts[p]
    sorted[id] = e.refused === undefined ? { parts, diagnostics: e.diagnostics } : { refused: e.refused, parts, diagnostics: e.diagnostics }
  }
  return `${JSON.stringify(sorted, null, 1)}\n`
}

if (import.meta.main) {
  const oracle: Record<string, OracleEntry> = {}
  for (const input of await oracleInputs()) oracle[input.id] = await projectEntry(input)
  const outPath = process.argv[2] ?? ORACLE_PATH
  writeFileSync(outPath, serializeOracle(oracle))
  const refused = Object.values(oracle).filter((e) => e.refused !== undefined).length
  console.log(`[oracle] ${Object.keys(oracle).length} inputs (${refused} refused) -> ${outPath}`)
}
