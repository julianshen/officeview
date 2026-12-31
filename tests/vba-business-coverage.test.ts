import { createHash } from 'node:crypto'
import { readFileSync } from 'node:fs'
import { expect, it } from 'vitest'
import { compareVba, expandedSuite, suite } from '../scripts/vba-reference'
import { verifyRecordings } from '../scripts/vba-verification'
import { BUSINESS_CASES } from './helpers/vba-business-cases'
import { buildVbaCase, caseAction } from './helpers/vba-cases'
import hashes from './helpers/vba-business-hashes.json'

it('keeps the original V6 manifest stable and adds distinct button and function workflows', () => {
  expect(suite.manifestSha256).toBe('52b6da10bc9a1074e8f1cd159a5c64303c35c09763957c8e721c318bc24fc620')
  expect(expandedSuite.cases.slice(0, 198)).toEqual(suite.cases)
  expect(expandedSuite.manifestSha256).toBe('5043fddbe8db383b1f155d761fe07577af4c4bdf0f0eca9c65e6c63725e0cf3f')
  expect(BUSINESS_CASES.map(c => c.id).sort()).toEqual(Object.keys(hashes).sort())
  expect(new Set(expandedSuite.cases.map(c => c.inputSha256)).size).toBe(300)
  for (const prefix of ['B', 'F']) {
    const ids = expandedSuite.cases.filter(c => c.workflow.startsWith(prefix)).map(c => c.workflow)
    expect(new Set(ids)).toEqual(new Set(Array.from({ length: 50 }, (_, i) => prefix + (i + 1))))
  }
  expect(new Set(BUSINESS_CASES.map(c => c.source)).size).toBe(51)
  expect(BUSINESS_CASES.filter(c => caseAction(c) === 'button')).toHaveLength(52)
  expect(BUSINESS_CASES.filter(c => caseAction(c) === 'chain')).toHaveLength(10)
  expect(BUSINESS_CASES.filter(c => caseAction(c) === 'direct')).toHaveLength(40)
})

it.each(BUSINESS_CASES)('pins the bytes and control cells of $id', async item => {
  const bytes = await buildVbaCase(item)
  expect(createHash('sha256').update(bytes).digest('hex')).toBe(hashes[item.id as keyof typeof hashes])
  expect(item.expected).toEqual({ ...item.input, D2: item.changes.D2 })
  expect(item.changes.D2).not.toEqual(item.input.D2)
})

// Fabricated viewer data exercises the comparator only. The browser has to
// observe the real sheets and digests independently for its own report.
const worker = new Uint8Array([0, 1])
function stub() {
  const viewer = JSON.parse(readFileSync('validation/vba-native/2026-12-28/viewer.json', 'utf8'))
  viewer.workerSha256 = createHash('sha256').update(worker).digest('hex')
  for (const c of BUSINESS_CASES) viewer.cases.push({
    id: c.id, inputSha256: hashes[c.id as keyof typeof hashes],
    changed: [{ sheet: 'Data', address: 'D2' }], sheets: [{ name: 'Data', values: { ...c.expected } }],
    data: Object.fromEntries(Object.entries(c.expected).map(([k, v]) => [k, String(v)])),
  })
  return viewer
}

it('keeps 100 unobserved workflows missing across both tracks', () => {
  const viewer = stub()
  const result = verifyRecordings(worker, viewer, [], undefined, true)
  expect(result.tracks.buttons).toMatchObject({ inputs: { missing: 147 }, workflows: { missing: 50 } })
  expect(result.tracks.functions).toMatchObject({ inputs: { missing: 153 }, workflows: { missing: 50 } })
  expect(() => compareVba(viewer)).toThrow('viewer count')
  expect(() => compareVba(viewer, { ...suite, platform: 'Test', locale: 'en-US', build: '0', source: 'owner-native-excel-vba', cases: [] }, true)).toThrow('manifest')
})

it('refuses a wrong typed value, a display-only difference and a missing case', () => {
  const viewer = stub()
  const check = () => verifyRecordings(worker, viewer, [], undefined, true)
  const last = viewer.cases.at(-1)
  last.sheets[0].values.F2 = '7'
  expect(check).toThrow('Unexpected business result')
  last.sheets[0].values.F2 = 7
  last.data.E2 = 'Other'
  expect(check).toThrow('Unexpected business result')
  viewer.cases.pop()
  expect(check).toThrow('viewer count')
})

it('only counts a workflow once both inputs have independent results and preserves display-only differences', () => {
  const viewer = stub()
  // Test doubles only. Never use a viewer record as an actual reference.
  const entries = viewer.cases.slice(-2).map((item: { id: string; data: Record<string, string>; sheets: unknown[] }) => {
    const c = expandedSuite.cases.find(c => c.id === item.id)!
    return { inputSha256: c.inputSha256, sourceSha256: c.sourceSha256,
      result: { id: c.id, data: { ...item.data }, sheets: item.sheets } }
  })
  const compare = (cases: unknown[]) => compareVba(viewer, {
    schema: 1, manifestSha256: expandedSuite.manifestSha256, platform: 'Test', build: '0',
    source: 'owner-native-excel-vba', locale: 'en-US', cases,
  }, true)
  expect(compare(entries.slice(0, 1)).workflows.F50).toBe('missing')
  expect(compare(entries).tracks.functions.workflows).toEqual({ exact: 1, missing: 49, different: 0 })
  entries[1].result.data.D2 = '-1.00'
  const mismatch = compare(entries)
  expect(mismatch.workflows.F50).toBe('different')
  expect(mismatch.results.at(-1)).toMatchObject({ values: 'exact', display: 'different' })
})
