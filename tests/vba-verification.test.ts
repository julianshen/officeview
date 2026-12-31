import { createHash } from 'node:crypto'
import { readFileSync } from 'node:fs'
import { describe, expect, it } from 'vitest'
import { verifyRecordings } from '../scripts/vba-verification'

const worker = new Uint8Array([0, 1, 2])
const run = { browser: '159.0.0.0', workerSha256: createHash('sha256').update(worker).digest('hex') }
const viewer = () => ({ ...JSON.parse(readFileSync('validation/vba-native/2026-12-28/viewer.json', 'utf8')), ...run })

describe('local VBA verification', () => {
  it('keeps native VBA missing even if the new build reproduces the viewer recording', () => {
    const report = verifyRecordings(worker, viewer(), [run, run])
    expect(report.office).toBeNull()
    expect(report.results).toHaveLength(198)
    expect(report.results.every(r => r.outcome === 'missing')).toBe(true)
  })

  it('binds every capture to the local bundle and browser version', () => {
    expect(() => verifyRecordings(new Uint8Array(), viewer(), [run])).toThrow('Worker build')
    expect(() => verifyRecordings(worker, viewer(), [run, { ...run, workerSha256: '0'.repeat(64) }])).toThrow('Worker build')
    expect(() => verifyRecordings(worker, viewer(), [run, { ...run, browser: 'other' }])).toThrow('Browser')
    expect(() => verifyRecordings(worker, viewer(), [null])).toThrow('Worker build')
  })

  it('detects a changed control value even when the displayed text is identical', () => {
    const changed = viewer()
    changed.cases[0].sheets[0].values.C2 = '12'
    expect(() => verifyRecordings(worker, changed, [run])).toThrow('Viewer cases')
  })

  it('detects a display-only change on a secondary sheet', () => {
    const changed = viewer()
    changed.cases.find((c: { id: string }) => c.id === 'F16-ordinary').lines.B2 = '2.0'
    expect(() => verifyRecordings(worker, changed, [run])).toThrow('Viewer cases')
  })

  it('does not treat a viewer recording as a native reference', () => {
    expect(() => verifyRecordings(worker, viewer(), [run], viewer())).toThrow('Invalid VBA evidence')
  })
})
