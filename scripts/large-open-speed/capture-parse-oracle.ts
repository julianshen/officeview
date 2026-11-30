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

const ANY_SURROGATE = /[\uD800-\uDFFF]/

/** True when `s` holds a high surrogate not followed by a low one, or a low surrogate not preceded by a high one. */
function hasLoneSurrogate(s: string): boolean {
  if (!ANY_SURROGATE.test(s)) return false
  for (let i = 0; i < s.length; i++) {
    const c = s.charCodeAt(i)
    if (c >= 0xd800 && c <= 0xdbff) {
      const next = i + 1 < s.length ? s.charCodeAt(i + 1) : 0
      if (next < 0xdc00 || next > 0xdfff) return true
      i++
    } else if (c >= 0xdc00 && c <= 0xdfff) return true
  }
  return false
}

const FLUSH_AT = 1 << 16

/**
 * SHA-256 of a deterministic serialization of `value`, streamed so a million-row document is never one string.
 *
 * Plain-object keys are sorted; arrays keep their order. `Map` and `Set` are tagged and keep insertion order, which
 * is behaviour. An `undefined` property differs from an absent one. `NaN`, `-0` and the infinities are tagged. Typed
 * arrays hash as their bytes. A function, symbol or cycle throws; a repeated, non-cyclic reference is serialized each
 * time, so sharing an object does not change the hash. A string hashes by UTF-16 code unit, so two strings that differ
 * only in a lone surrogate differ; a string key does likewise. An own symbol key throws, as a symbol value does.
 * `substitute(obj)` may return a replacement that is serialized in place of `obj` (undefined keeps `obj`).
 */
export function canonicalHash(value: unknown, options: { substitute?: (obj: object) => unknown } = {}): string {
  const substitute = options.substitute
  const hash = createHash('sha256')
  let pending = ''
  const emit = (s: string): void => {
    pending += s
    if (pending.length >= FLUSH_AT) { hash.update(pending); pending = '' }
  }
  // A well-formed string is exactly its UTF-8; a string with a lone surrogate is spelled out by code unit under its own
  // tag, so no two distinct strings share bytes and the hash input never holds a lone surrogate.
  const emitString = (s: string): void => {
    if (!hasLoneSurrogate(s)) { emit(`s${s.length}:${s}`); return }
    let units = ''
    for (let i = 0; i < s.length; i++) units += `${s.charCodeAt(i).toString(16)},`
    emit(`S${s.length}:${units}`)
  }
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
    const replacement = substitute?.(obj)
    if (replacement !== undefined) { walk(replacement); return }
    if (path.has(obj)) throw new Error('canonicalHash: cycle')
    if (ArrayBuffer.isView(obj)) {
      const view = obj as ArrayBufferView
      emit(`Y${obj.constructor.name}:${view.byteLength}:`)
      if (pending) { hash.update(pending); pending = '' }
      hash.update(new Uint8Array(view.buffer, view.byteOffset, view.byteLength))
      emit(';')
      return
    }
    if (Object.getOwnPropertySymbols(obj).length > 0) throw new Error('canonicalHash: symbol key')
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
      const keys = Object.keys(obj).sort()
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

/**
 * Ruling R1. Two parses of the same bytes differ in exactly two host values on the workbook and sheet `semantics`:
 * `epochNowMs` (`Date.now()` at parse) and `timeZone` (the host's zone, which a Linux CI would change). Each is replaced
 * by a fixed tag naming its expected type; a missing field or a field of another type throws. Every other field of those
 * objects, and every other object of the output, is hashed as it is.
 */
export function normalizeHostSemantics(semantics: object): object {
  const s = semantics as Record<string, unknown>
  if (typeof s.epochNowMs !== 'number' || !Number.isFinite(s.epochNowMs)) throw new Error('semantics.epochNowMs is not a finite number')
  if (typeof s.timeZone !== 'string' || s.timeZone === '') throw new Error('semantics.timeZone is not a non-empty string')
  return { ...s, epochNowMs: '<host number>', timeZone: '<host string>' }
}

/** `canonicalHash` of a parsed document with R1 applied to its workbook `semantics` and each sheet's `semantics`. */
export function hashDocument(doc: { semantics?: object; sheets: readonly { semantics?: object }[] }): string {
  const replaced = new Map<object, object>()
  for (const owner of [doc, ...doc.sheets]) {
    if (owner.semantics !== undefined && !replaced.has(owner.semantics)) replaced.set(owner.semantics, normalizeHostSemantics(owner.semantics))
  }
  return canonicalHash(doc, { substitute: (obj) => replaced.get(obj) })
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
    const cached = hashDocument(doc)
    const metrics = doc.sheets.map((s) => canonicalHash(computeMetrics(s)))
    const engine = hashDocument(await parseXlsx(await load()))
    return { cached, engine, metrics }
  } catch (error) {
    return { cached: '', engine: '', metrics: [], refused: error instanceof Error ? error.message : String(error) }
  }
}

/**
 * The parse the server's tiles open ships (`cached` with `shareCellStyles`, C3), hashed as `captureEntry` hashes the
 * `cached` one. Shared style objects hash as their structure, so it must equal the frozen `cached` entry.
 * Undefined when the package does not load or the parse refuses (the oracle records those as refused).
 */
export async function captureSharedCached(input: ParseOracleInput): Promise<{ cached: string; metrics: string[] } | undefined> {
  const bytes = await input.bytes()
  let doc: Awaited<ReturnType<typeof parseXlsx>>
  try {
    doc = await parseXlsx(await OfficePackage.load(bytes), { valuePolicy: 'cached', shareCellStyles: true })
  } catch {
    return undefined
  }
  return { cached: hashDocument(doc), metrics: doc.sheets.map((s) => canonicalHash(computeMetrics(s))) }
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
