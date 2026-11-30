/**
 * `parseXlsx` (both value policies) and `computeMetrics` for every corpus XLSX and sheet fixture, against the oracle
 * frozen before large-open-speed Part C (`fixtures/parse-oracle.json`; see `scripts/large-open-speed/capture-parse-oracle.ts`).
 * Part C skips discarded work; it must not change what the parse or the metrics produce.
 */
import { describe, expect, test } from 'bun:test'
import { readFileSync } from 'node:fs'
import { canonicalHash, captureEntry, hashDocument, normalizeHostSemantics, PARSE_ORACLE_PATH, parseOracleInputs, type ParseOracleEntry } from '../../scripts/large-open-speed/capture-parse-oracle'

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
  test('strings that differ only in a lone surrogate differ', () => {
    expect(canonicalHash('\uD800')).not.toBe(canonicalHash('\uD801'))
    expect(canonicalHash({ v: '_x\uD800_' })).not.toBe(canonicalHash({ v: '_x\uD801_' }))
    expect(canonicalHash(['a\uDC00'])).not.toBe(canonicalHash(['a\uDC01']))
  })
  test('object keys that differ only in a lone surrogate differ', () => {
    expect(canonicalHash({ ['\uD800']: 1 })).not.toBe(canonicalHash({ ['\uD801']: 1 }))
    expect(canonicalHash(new Map([['\uD800', 1]]))).not.toBe(canonicalHash(new Map([['\uD801', 1]])))
  })
  test('a lone surrogate differs from the replacement character and from its spelled-out form', () => {
    expect(canonicalHash('\uD800')).not.toBe(canonicalHash('\uFFFD'))
    expect(canonicalHash('\uD800')).not.toBe(canonicalHash('d800,'))
    expect(canonicalHash('\uD83D\uDE00')).not.toBe(canonicalHash('\uD83D'))
    expect(canonicalHash('\uD83D\uDE00')).toBe(canonicalHash('\u{1F600}'))
  })
  test('surrogates are paired by position: reversed, doubled and trailing halves are lone', () => {
    const hashes = ['\uD83D\uDE00', '\uDE00\uD83D', '\uD83D\uD83D\uDE00', '\uD83D\uDE00\uDE00', 'a\uD83D', '\uDE00b'].map((v) => canonicalHash(v))
    expect(new Set(hashes).size).toBe(hashes.length)
    expect(canonicalHash('\uD83D\uDE00\uD83D\uDE00x')).toBe(canonicalHash('\u{1F600}\u{1F600}x'))
  })
  test('an own symbol key throws, enumerable or not', () => {
    expect(() => canonicalHash({ [Symbol('k')]: 1 })).toThrow('symbol')
    expect(() => canonicalHash(Object.defineProperty({}, Symbol('k'), { value: 1, enumerable: false }))).toThrow('symbol')
    const arr: unknown[] = [1]
    Object.assign(arr, { [Symbol('k')]: 1 })
    expect(() => canonicalHash(arr)).toThrow('symbol')
    expect(() => canonicalHash({ nested: { [Symbol('k')]: 1 } })).toThrow('symbol')
  })
  test('substitute replaces an object in place and nothing else', () => {
    const target = { t: 1 }
    const sub = (o: object): unknown => (o === target ? { t: 'fixed' } : undefined)
    expect(canonicalHash({ a: target }, { substitute: sub })).toBe(canonicalHash({ a: { t: 'fixed' } }))
    expect(canonicalHash({ a: { t: 1 } }, { substitute: sub })).toBe(canonicalHash({ a: { t: 1 } }))
  })
  test('is a SHA-256 hex digest', () => {
    expect(canonicalHash({ a: [1, 'b', null] })).toMatch(/^[0-9a-f]{64}$/)
  })
})

describe('host semantics (R1)', () => {
  const semantics = (over: Record<string, unknown> = {}) => ({ dateSystem: '1900', locale: 'en-US', timeZone: 'Asia/Taipei', epochNowMs: 1, ...over })
  const doc = (sem: object, extra: Record<string, unknown> = {}) => ({ sheets: [{ name: 'S', semantics: sem }], semantics: sem, ...extra })

  test('epochNowMs and timeZone on the workbook and sheet semantics do not change the hash', () => {
    expect(hashDocument(doc(semantics({ epochNowMs: 999, timeZone: 'UTC' })))).toBe(hashDocument(doc(semantics())))
  })
  test('every other semantics field is still hashed', () => {
    expect(hashDocument(doc(semantics({ dateSystem: '1904' })))).not.toBe(hashDocument(doc(semantics())))
    expect(hashDocument(doc(semantics({ locale: 'de-DE' })))).not.toBe(hashDocument(doc(semantics())))
    expect(hashDocument(doc({ ...semantics(), extra: 1 }))).not.toBe(hashDocument(doc(semantics())))
  })
  test('a missing or wrong-typed host field throws', () => {
    for (const bad of [{ epochNowMs: undefined }, { epochNowMs: '1' }, { epochNowMs: NaN }, { timeZone: undefined }, { timeZone: 5 }, { timeZone: '' }]) {
      expect(() => hashDocument(doc(semantics(bad)))).toThrow()
    }
    const noClock: Record<string, unknown> = semantics()
    delete noClock.epochNowMs
    expect(() => normalizeHostSemantics(noClock)).toThrow('epochNowMs')
  })
  test('the same names on any other object are hashed', () => {
    const a = hashDocument(doc(semantics(), { other: { timeZone: 'UTC', epochNowMs: 1 } }))
    expect(hashDocument(doc(semantics(), { other: { timeZone: 'Asia/Taipei', epochNowMs: 1 } }))).not.toBe(a)
    expect(hashDocument(doc(semantics(), { other: { timeZone: 'UTC', epochNowMs: 2 } }))).not.toBe(a)
    expect(hashDocument(doc(semantics(), { other: {} }))).not.toBe(a)
  })
  test('a sheet semantics that is not the workbook object is normalized too', () => {
    const own = { sheets: [{ semantics: semantics({ epochNowMs: 7 }) }], semantics: semantics() }
    const other = { sheets: [{ semantics: semantics({ epochNowMs: 8, timeZone: 'UTC' }) }], semantics: semantics({ epochNowMs: 9 }) }
    expect(hashDocument(own)).toBe(hashDocument(other))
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

// C3: the server's tiles open parses with shareCellStyles. Shared objects hash as their structure, so that parse must
// reproduce the frozen `cached` entry and its metrics exactly; a refused input must refuse here too.
const { captureSharedCached } = await import('../../scripts/large-open-speed/capture-parse-oracle')

describe('parse oracle, shared cell styles (C3, the tiles open)', () => {
  for (const input of inputs) {
    test(`shareCellStyles parse oracle ${input.id}`, async () => {
      const expected = frozen[input.id]
      const shared = await captureSharedCached(input)
      if (expected.refused !== undefined) {
        expect(shared).toBeUndefined()
        return
      }
      expect(shared).toEqual({ cached: expected.cached, metrics: expected.metrics })
    }, input.id === 'fixture:oneMillionSort' ? 180_000 : 120_000)
  }
})
