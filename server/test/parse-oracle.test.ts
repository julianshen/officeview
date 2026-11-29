/**
 * `parseXlsx` (both value policies) and `computeMetrics` for every corpus XLSX and sheet fixture, against the oracle
 * frozen before large-open-speed Part C (`fixtures/parse-oracle.json`; see `scripts/large-open-speed/capture-parse-oracle.ts`).
 * Part C skips discarded work; it must not change what the parse or the metrics produce.
 */
import { describe, expect, test } from 'bun:test'
import { readFileSync } from 'node:fs'
import { canonicalHash, captureEntry, PARSE_ORACLE_PATH, parseOracleInputs, type ParseOracleEntry } from '../../scripts/large-open-speed/capture-parse-oracle'

describe('canonicalHash', () => {
  test('plain-object key order does not matter', () => {
    expect(canonicalHash({ a: 1, b: 2 })).toBe(canonicalHash({ b: 2, a: 1 }))
  })
  test('array order matters', () => {
    expect(canonicalHash([1, 2])).not.toBe(canonicalHash([2, 1]))
  })
  test('an undefined property differs from an absent one', () => {
    expect(canonicalHash({ a: undefined })).not.toBe(canonicalHash({}))
  })
  test('Map insertion order matters', () => {
    expect(canonicalHash(new Map([[1, 'x'], [2, 'y']]))).not.toBe(canonicalHash(new Map([[2, 'y'], [1, 'x']])))
  })
  test('Set insertion order matters', () => {
    expect(canonicalHash(new Set([1, 2]))).not.toBe(canonicalHash(new Set([2, 1])))
  })
  test('a Map, a Set and an array of the same members differ', () => {
    expect(canonicalHash(new Set([1, 2]))).not.toBe(canonicalHash([1, 2]))
    expect(canonicalHash(new Map([[1, 2]]))).not.toBe(canonicalHash([[1, 2]]))
  })
  test('NaN, -0, 0 and Infinity are distinct', () => {
    const hashes = [NaN, -0, 0, Infinity, -Infinity, 'NaN', null].map((v) => canonicalHash(v))
    expect(new Set(hashes).size).toBe(hashes.length)
  })
  test('a number differs from the string that prints the same', () => {
    expect(canonicalHash({ a: 1 })).not.toBe(canonicalHash({ a: '1' }))
  })
  test('typed arrays hash as their bytes and differ from a plain array', () => {
    expect(canonicalHash(new Uint8Array([1, 2]))).toBe(canonicalHash(new Uint8Array([1, 2])))
    expect(canonicalHash(new Uint8Array([1, 2]))).not.toBe(canonicalHash(new Uint8Array([2, 1])))
    expect(canonicalHash(new Uint8Array([1, 2]))).not.toBe(canonicalHash([1, 2]))
  })
  test('a cycle throws', () => {
    const a: Record<string, unknown> = {}
    a.self = a
    expect(() => canonicalHash(a)).toThrow()
    const m = new Map<string, unknown>()
    m.set('m', m)
    expect(() => canonicalHash(m)).toThrow()
  })
  test('a function or symbol throws', () => {
    expect(() => canonicalHash({ f: () => 1 })).toThrow()
    expect(() => canonicalHash({ s: Symbol('x') })).toThrow()
  })
  test('a shared, non-cyclic reference hashes as the structure it stands for', () => {
    const s = { x: 1 }
    expect(canonicalHash({ p: s, q: s })).toBe(canonicalHash({ p: { x: 1 }, q: { x: 1 } }))
  })
  test('omitKeys drops those property names at any depth and nothing else', () => {
    const omitKeys = new Set(['t'])
    expect(canonicalHash({ a: 1, t: 5, n: { t: 6, b: 2 } }, { omitKeys })).toBe(canonicalHash({ a: 1, n: { b: 2 } }))
    expect(canonicalHash({ a: 1, t: 5 }, { omitKeys })).not.toBe(canonicalHash({ a: 2, t: 5 }, { omitKeys }))
    expect(canonicalHash({ a: 1, t: 5 })).not.toBe(canonicalHash({ a: 1 }))
  })
  test('is a SHA-256 hex digest', () => {
    expect(canonicalHash({ a: [1, 'b', null] })).toMatch(/^[0-9a-f]{64}$/)
  })
})

const frozen = JSON.parse(readFileSync(PARSE_ORACLE_PATH, 'utf8')) as Record<string, ParseOracleEntry>
const inputs = await parseOracleInputs()

describe('parse oracle', () => {
  test('every oracle entry has an input and every input an oracle entry', () => {
    expect(inputs.map((i) => i.id)).toEqual(Object.keys(frozen).sort((a, b) => (a < b ? -1 : a > b ? 1 : 0)))
    expect(inputs.length).toBeGreaterThan(0)
  })

  for (const input of inputs) {
    // oneMillionSort parses a million rows three times.
    test(`parse + metrics oracle ${input.id}`, async () => {
      const expected = frozen[input.id]
      expect(expected, `no oracle entry for ${input.id}`).toBeDefined()
      expect(await captureEntry(input)).toEqual(expected)
    }, input.id === 'fixture:oneMillionSort' ? 180_000 : 120_000)
  }
})
