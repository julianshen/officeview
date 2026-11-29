/**
 * Freezes the `visible-only` projection of the million-row fixture (`oneMillionSort`) as a per-part oracle:
 * `server/test/fixtures/projection-oracle-million.json`, checked by `server/test/projection-oracle-million.test.ts`.
 * The main oracle (`capture-projection-oracle.ts`) leaves this fixture out because it is slow to build and project.
 *
 * The committed file was captured at 8af8530f, the commit before large-open-speed Part B, and the same capture at
 * Part B's merge (0859064d) gave an identical file. To re-capture with another checkout's code:
 *   bun scripts/large-open-speed/capture-million-oracle.ts [repoRoot] [outFile]
 * (both default to this checkout and the committed path).
 *
 * Shape: `{ input: sha256 of the fixture's bytes, parts: { [path]: sha256 of uncompressed bytes }, diagnostics }`,
 * a diagnostic formatted as in the main oracle: `code|part|element|attr|value`.
 */
import { createHash } from 'node:crypto'
import { writeFileSync } from 'node:fs'
import { resolve } from 'node:path'
import { fileURLToPath } from 'node:url'

export const MILLION_ORACLE_PATH = fileURLToPath(new URL('../../server/test/fixtures/projection-oracle-million.json', import.meta.url))
const thisRoot = fileURLToPath(new URL('../../', import.meta.url))

interface Diagnostic { code: string; part: string; element: string; attr?: string; value?: string }
export interface MillionOracle { input: string; parts: Record<string, string>; diagnostics: string[] }

const sha256 = (b: Uint8Array): string => createHash('sha256').update(b).digest('hex')

/** Builds the fixture and projects it with the code under `root` (a checkout's top directory). */
export async function captureMillion(root: string = thisRoot): Promise<MillionOracle> {
  const { OfficePackage } = await import(`${root}/src/core/zip.ts`)
  const { projectPackage } = await import(`${root}/server/src/policy.ts`)
  const { oneMillionSort } = await import(`${root}/server/test/sheet-fixtures.ts`)
  const bytes: Uint8Array = await oneMillionSort()
  const projected = await projectPackage(await OfficePackage.load(bytes), 'xlsx', 'visible-only')
  const parts: Record<string, string> = {}
  for (const path of [...projected.pkg.paths()].sort()) {
    const b: Uint8Array | undefined = await projected.pkg.bytes(path)
    if (!b) throw new Error(`projected part vanished: ${path}`)
    parts[path] = sha256(b)
  }
  const diagnostics = (projected.diagnostics as Diagnostic[]).map((d) => `${d.code}|${d.part}|${d.element}|${d.attr ?? ''}|${d.value ?? ''}`)
  return { input: sha256(bytes), parts, diagnostics }
}

if (import.meta.main) {
  const [root = thisRoot, out = MILLION_ORACLE_PATH] = process.argv.slice(2)
  const oracle = await captureMillion(resolve(root))
  writeFileSync(out, `${JSON.stringify(oracle, null, 1)}\n`)
  console.log(`[million-oracle] ${Object.keys(oracle.parts).length} parts -> ${out}`)
}
