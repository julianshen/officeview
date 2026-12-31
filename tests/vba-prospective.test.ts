import { createHash } from 'node:crypto'
import { readFileSync } from 'node:fs'
import { expect, it } from 'vitest'
import { compareProspective, compareVba, expandedSuite, prospectiveSuite } from '../scripts/vba-reference'
import { buildVbaCase } from './helpers/vba-cases'
import { PROSPECTIVE } from './helpers/vba-prospective'
import hashes from './helpers/vba-prospective-hashes.json'

const viewer = JSON.parse(readFileSync('validation/vba-native/2026-12-31/prospective-viewer.json', 'utf8'))
const sha = (value: Uint8Array | string) => createHash('sha256').update(value).digest('hex')

it('keeps the prospective sample and its expectations separate from development inputs', () => {
  expect(prospectiveSuite.manifestSha256).toBe('99bb37a5a7535a9b48fbac61762435f9e5a971ff5c8ceb182f0e3489daef4fea')
  expect(sha(JSON.stringify(PROSPECTIVE.map(x => [x.id, x.expected])))).toBe('38b93507f55211ae683576de57abdabba33d814cbaa7dff51eeebe40140155ac')
  const previous = new Set(expandedSuite.cases.flatMap(c => [c.workflow, c.inputSha256, c.sourceSha256]))
  expect(prospectiveSuite.cases).toHaveLength(16)
  expect(new Set(prospectiveSuite.cases.map(c => c.sourceSha256)).size).toBe(8)
  for (const c of prospectiveSuite.cases) for (const key of [c.workflow, c.inputSha256, c.sourceSha256])
    expect(previous.has(key)).toBe(false)
  expect(() => compareVba(viewer, undefined, true)).toThrow('viewer count')
})

it.each(PROSPECTIVE)('keeps the pre-run workbook bytes for $id', async c => {
  expect(sha(await buildVbaCase(c))).toEqual(hashes[c.id as keyof typeof hashes])
})

it('checks all values, display strings and exact writes while leaving owner evidence missing', () => {
  const result = compareProspective(viewer)
  expect(Object.keys(result.synthetic)).toHaveLength(8)
  for (const row of Object.values(result.synthetic)) expect(row).toMatchObject({ exact: 2, different: 0 })
  for (const track of Object.values(result.native.tracks)) {
    expect(track.inputs).toEqual({ exact: 0, different: 0, missing: 8 })
    expect(track.workflows).toEqual({ exact: 0, different: 0, missing: 4 })
  }
  expect(result.native.office).toBeNull()
})

it('detects type changes, altered control text, extra writes and a substituted manifest', () => {
  const copy = structuredClone(viewer)
  copy.cases[0].sheets[0].values.D2 = '25'
  copy.cases[1].data.E2 = 'changed'
  expect(compareProspective(copy).synthetic.B51.different).toBe(2)
  copy.cases[1].changed.push({ sheet: 'Data', address: 'E2' })
  expect(() => compareProspective(copy)).toThrow('overlay addresses')
  expect(() => compareProspective(viewer, { ...expandedSuite, platform: 'Test', build: 'Mock',
    locale: 'en-US', source: 'owner-native-excel-vba', cases: [] })).toThrow('manifest')
})
