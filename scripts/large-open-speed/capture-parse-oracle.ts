/**
 * Freezes `parseXlsx` (under `valuePolicy: 'cached'` and under the default policy) and `computeMetrics` as hashes:
 * `server/test/fixtures/parse-oracle.json`, checked by `server/test/parse-oracle.test.ts`. Large-open-speed Part C
 * skips discarded work in the parse and the metrics pass but never changes what they produce, so the test re-parses
 * every input and compares it to this file, unchanged, after each task.
 *
 * Run from the repo root at a commit whose parse is the reference:
 *   bun scripts/large-open-speed/capture-parse-oracle.ts [outFile]
 *
 * Entry shape: `{ [inputId]: { cached, engine, metrics, refused? } }`. `cached` and `engine` are `canonicalHash` of the
 * `XlsxDocument` from each policy; `metrics` is `canonicalHash(computeMetrics(sheet))` per sheet of the `cached`
 * document. `inputId` is the corpus file name, `fixture:<name>` (a zero-argument `Promise<Uint8Array>` export of
 * `server/test/sheet-fixtures.ts`) or `hidden:<id>` (an XLSX `withHidden` of `scripts/stream-s0/hidden-fixtures.ts`).
 * A package that does not load is `refused: 'zip load: <message>'`; a parse that throws is `refused: <message>`.
 */
import { createHash } from 'node:crypto'
import { readFileSync, writeFileSync } from 'node:fs'
import { fileURLToPath } from 'node:url'
import { OfficePackage } from '../../src/core/zip'
import { parseXlsx } from '../../src/xlsx/parse'
import { computeMetrics } from '../../src/xlsx/render'
import { hiddenFixtures } from '../stream-s0/hidden-fixtures'

export interface ParseOracleEntry { cached: string; engine: string; metrics: string[]; refused?: string }
export interface ParseOracleInput { id: string; bytes: () => Promise<Uint8Array> }

const repoRoot = fileURLToPath(new URL('../../', import.meta.url))
const SHEET_FIXTURES_PATH = fileURLToPath(new URL('../../server/test/sheet-fixtures.ts', import.meta.url))
export const PARSE_ORACLE_PATH = fileURLToPath(new URL('../../server/test/fixtures/parse-oracle.json', import.meta.url))

// The shared corpus enumerator resolves its roots from cwd at import time.
const listCorpus = await (async () => {
  const saved = process.cwd()
  process.chdir(repoRoot)
  try { return (await import('../stream-s0/corpus')).listCorpus } finally { process.chdir(saved) }
})()

/**
 * Properties of the parse output that are the host's, not the parse's, and so differ between two runs of the same code:
 * `semantics.epochNowMs` is `Date.now()` at parse time, and `semantics.timeZone` is the host's zone. Both are left out
 * of every hash (ruling R1); nothing else is.
 */
const HOST_KEYS: ReadonlySet<string> = new Set(['epochNowMs', 'timeZone'])
const hashOf = (value: unknown): string => canonicalHash(value, { omitKeys: HOST_KEYS })

const FLUSH_AT = 1 << 16

/**
 * SHA-256 of a deterministic serialization of `value`, streamed so a million-row document is never one string.
 *
 * Plain-object keys are sorted; arrays keep their order. `Map` and `Set` are tagged and keep insertion order, which
 * is behaviour. An `undefined` property differs from an absent one. `NaN`, `-0` and the infinities are tagged. Typed
 * arrays hash as their bytes. A function, symbol or cycle throws; a repeated, non-cyclic reference is serialized each
 * time, so sharing an object does not change the hash. `omitKeys` drops those property names from every plain object.
 */
export function canonicalHash(value: unknown, options: { omitKeys?: ReadonlySet<string> } = {}): string {
  const omit = options.omitKeys
  const hash = createHash('sha256')
  let pending = ''
  const emit = (s: string): void => {
    pending += s
    if (pending.length >= FLUSH_AT) { hash.update(pending); pending = '' }
  }
  const emitString = (s: string): void => emit(`s${s.length}:${s}`)
  const path = new Set<object>()
  const walk = (v: unknown): void => {
    switch (typeof v) {
      case 'undefined': emit('u;'); return
      case 'boolean': emit(v ? 'T;' : 'F;'); return
      case 'string': emitString(v); emit(';'); return
      case 'bigint': emit(`B${v};`); return
      case 'number':
        if (Number.isNaN(v)) emit('NaN;')
        else if (Object.is(v, -0)) emit('-0;')
        else if (v === Infinity) emit('+Inf;')
        else if (v === -Infinity) emit('-Inf;')
        else emit(`n${v};`)
        return
      case 'function': throw new Error('canonicalHash: function')
      case 'symbol': throw new Error('canonicalHash: symbol')
    }
    if (v === null) { emit('N;'); return }
    const obj = v as object
    if (path.has(obj)) throw new Error('canonicalHash: cycle')
    if (ArrayBuffer.isView(obj)) {
      const view = obj as ArrayBufferView
      emit(`Y${obj.constructor.name}:${view.byteLength}:`)
      if (pending) { hash.update(pending); pending = '' }
      hash.update(new Uint8Array(view.buffer, view.byteOffset, view.byteLength))
      emit(';')
      return
    }
    path.add(obj)
    if (Array.isArray(obj)) {
      emit(`A${obj.length}[`)
      for (let i = 0; i < obj.length; i++) {
        if (i in obj) walk(obj[i])
        else emit('h;')
      }
      emit(']')
    } else if (obj instanceof Map) {
      emit(`M${obj.size}{`)
      for (const [k, val] of obj) { walk(k); walk(val) }
      emit('}')
    } else if (obj instanceof Set) {
      emit(`S${obj.size}{`)
      for (const k of obj) walk(k)
      emit('}')
    } else if (obj instanceof Date) {
      emit(`D${obj.getTime()};`)
    } else {
      const keys = Object.keys(obj).filter((k) => !omit?.has(k)).sort()
      emit(`O${keys.length}{`)
      for (const k of keys) { emitString(k); walk((obj as Record<string, unknown>)[k]) }
      emit('}')
    }
    path.delete(obj)
  }
  walk(value)
  hash.update(pending)
  return hash.digest('hex')
}

const byId = <T extends { id: string }>(a: T, b: T): number => (a.id < b.id ? -1 : a.id > b.id ? 1 : 0)

/** Every input the oracle covers: each corpus XLSX, each zero-argument sheet fixture, and each XLSX hidden fixture. */
export async function parseOracleInputs(): Promise<ParseOracleInput[]> {
  const out: ParseOracleInput[] = listCorpus()
    .filter((f) => f.kind === 'xlsx')
    .map((f) => ({ id: f.name, bytes: async () => readFileSync(f.path) }))
  const sheetFixtures = (await import('../../server/test/sheet-fixtures')) as unknown as Record<string, () => Promise<Uint8Array>>
  const names = [...readFileSync(SHEET_FIXTURES_PATH, 'utf8').matchAll(/^export async function (\w+)\(\): Promise<Uint8Array>/gm)].map((m) => m[1])
  for (const name of names) {
    if (typeof sheetFixtures[name] !== 'function') throw new Error(`sheet-fixtures has no export ${name}`)
    out.push({ id: `fixture:${name}`, bytes: sheetFixtures[name] })
  }
  for (const f of await hiddenFixtures()) {
    if (f.kind === 'xlsx') out.push({ id: `hidden:${f.id}`, bytes: async () => f.withHidden })
  }
  return out.sort(byId)
}

/** Parses `input` twice, each from a freshly loaded package so no cache is shared, and hashes what comes out. */
export async function captureEntry(input: ParseOracleInput): Promise<ParseOracleEntry> {
  const bytes = await input.bytes()
  const load = async (): Promise<OfficePackage> => OfficePackage.load(bytes)
  let first: OfficePackage
  try {
    first = await load()
  } catch (error) {
    // Malformed fuzzer input (the corpus's poi-crash-*): admission rejects it before the parse ever runs.
    return { cached: '', engine: '', metrics: [], refused: `zip load: ${error instanceof Error ? error.message : String(error)}` }
  }
  try {
    const doc = await parseXlsx(first, { valuePolicy: 'cached' })
    const cached = hashOf(doc)
    const metrics = doc.sheets.map((s) => hashOf(computeMetrics(s)))
    const engine = hashOf(await parseXlsx(await load()))
    return { cached, engine, metrics }
  } catch (error) {
    return { cached: '', engine: '', metrics: [], refused: error instanceof Error ? error.message : String(error) }
  }
}

export const serializeOracle = (oracle: Record<string, ParseOracleEntry>): string => {
  const sorted: Record<string, ParseOracleEntry> = {}
  for (const id of Object.keys(oracle).sort()) sorted[id] = oracle[id]
  return `${JSON.stringify(sorted, null, 1)}\n`
}

if (import.meta.main) {
  const oracle: Record<string, ParseOracleEntry> = {}
  for (const input of await parseOracleInputs()) oracle[input.id] = await captureEntry(input)
  const outPath = process.argv[2] ?? PARSE_ORACLE_PATH
  writeFileSync(outPath, serializeOracle(oracle))
  const refused = Object.values(oracle).filter((e) => e.refused !== undefined).length
  console.log(`[parse-oracle] ${Object.keys(oracle).length} inputs (${refused} refused) -> ${outPath}`)
}
