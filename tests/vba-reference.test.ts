import { describe, expect, it } from 'vitest'
import { compareVba, suite } from '../scripts/vba-reference'
import { readFileSync } from 'node:fs'

type Row = {
  id: string; inputSha256: string; changed: { sheet: string; address: string }[]
  data: Record<string, string>; lines?: Record<string, string>
  sheets: { name: string; values: Record<string, unknown> }[]
}
const viewer: { cases: Row[] } = JSON.parse(readFileSync('validation/vba-native/2026-12-28/viewer.json', 'utf8'))

// Test doubles exercise comparison only. They are never native evidence.
const mock = () => ({
  schema: 1, manifestSha256: suite.manifestSha256, source: 'owner-native-excel-vba',
  platform: 'Test', build: 'Mock', locale: 'en-US',
  cases: structuredClone(viewer.cases.map(({ inputSha256, changed: _, ...result }) => ({
    inputSha256, sourceSha256: suite.cases.find(c => c.id === result.id)!.sourceSha256, result,
  }))),
})

describe('VBA reference comparison', () => {
  it('reports missing evidence independently for both tracks', () => {
    const report = compareVba(viewer)
    expect(report.office).toBeNull()
    expect(report.tracks.buttons.inputs).toEqual({ exact: 0, different: 0, missing: 95 })
    expect(report.tracks.functions.inputs.missing).toBe(103)
    expect(report.tracks.buttons.workflows.missing).toBe(24)
    expect(report.tracks.functions.workflows.missing).toBe(25)
  })

  it('joins by id and requires all inputs for a workflow', () => {
    const ref = mock()
    ref.cases.reverse()
    expect(compareVba(viewer, ref).tracks.functions.workflows.exact).toBe(25)
    ref.cases.pop()
    const report = compareVba(viewer, ref)
    expect(report.tracks.buttons.inputs.exact).toBe(94)
    expect(report.tracks.buttons.workflows.exact).toBe(23)
    expect(report.workflows.B1).toBe('missing')
    ref.cases.find(c => c.result.id === 'B1-code-b')!.result.data.B2 = 'Other'
    expect(compareVba(viewer, ref).workflows.B1).toBe('different')
  })

  it('distinguishes raw type, displayed text and extra cells on either sheet', () => {
    const ref = mock()
    const row = ref.cases.find(c => c.result.id === 'F16-ordinary')!.result
    const values: Record<string, unknown> = row.sheets[0].values
    values.A2 = '12'
    values.Z1 = true
    Object.assign(row.data, { Z1: 'TRUE' })
    Object.assign(row.lines!, { B2: '2.0' })
    expect(compareVba(viewer, ref).results.find(c => c.id === row.id)?.differences).toEqual([
      { sheet: 'Data', address: 'A2', value: true, display: false },
      { sheet: 'Data', address: 'Z1', value: true, display: true },
      { sheet: 'Order Lines', address: 'B2', value: false, display: true },
    ])
  })

  it('refuses stale identities, incomplete records and invalid cell values', () => {
    for (const breakIt of [
      (r: ReturnType<typeof mock>) => { r.manifestSha256 = '' },
      (r: ReturnType<typeof mock>) => { r.source = 'worksheet' },
      (r: ReturnType<typeof mock>) => { r.locale = 'other' },
      (r: ReturnType<typeof mock>) => { r.cases[0].inputSha256 = '' },
      (r: ReturnType<typeof mock>) => { r.cases[0].sourceSha256 = '' },
      (r: ReturnType<typeof mock>) => { r.cases[0] = r.cases[1] },
      (r: ReturnType<typeof mock>) => { r.cases[0].result.id = 'unknown' },
      (r: ReturnType<typeof mock>) => { r.cases[0].result.sheets[0].name = 'Other' },
      (r: ReturnType<typeof mock>) => { Object.assign(r.cases[0].result.sheets[0].values, { C2: Infinity }) },
      (r: ReturnType<typeof mock>) => {
        Reflect.deleteProperty(r.cases[0].result.sheets[0].values, 'C2')
        Reflect.deleteProperty(r.cases[0].result.data, 'C2')
      },
    ]) {
      const ref = mock()
      breakIt(ref)
      expect(() => compareVba(viewer, ref)).toThrow('Invalid VBA evidence')
    }
  })

  it('requires a complete viewer recording with real overlay targets', () => {
    const bad = structuredClone(viewer)
    const lines = bad.cases.find(c => c.id === 'F16-ordinary')!
    const original = lines.changed
    lines.changed = original.filter(c => c.sheet === 'Data')
    expect(() => compareVba(bad)).toThrow('overlay addresses')
    lines.changed = original
    bad.cases[0].changed = []
    expect(() => compareVba(bad)).toThrow('overlay')
    bad.cases[0] = bad.cases[1]
    expect(() => compareVba(bad)).toThrow('duplicate viewer')
    bad.cases.pop()
    expect(() => compareVba(bad)).toThrow('viewer count')
  })
})
