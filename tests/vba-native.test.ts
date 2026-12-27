import { createHash } from 'node:crypto'
import JSZip from 'jszip'
import { expect, it } from 'vitest'
import { probeBook, probes } from '../scripts/vba-native-probes'
import { archived, report, savedResults, unexpectedResult } from '../scripts/vba-native-results'
import { calculateScript, saveScript } from '../scripts/vba-native-excel'
import { prepare } from './helpers/vba-native-host'
import v3 from '../validation/vba-native/2026-12-27/v3.json'
import v2 from '../validation/vba-native/2026-12-27/v2.json'
import replay from '../validation/vba-native/2026-12-27/replay.json'

const path = 'xl/worksheets/sheet1.xml'
const input = probeBook('excel')

// These are deliberately fake caches for testing the extractor, never native evidence.
async function syntheticSave(change = (xml: string) => xml) {
  const zip = await JSZip.loadAsync(await input)
  const sheet = await zip.file(path)!.async('string')
  const cached = sheet.replace(/<f>([^<]+)<\/f>/g, (raw, formula) => raw + '<v>' + (formula === '37+5' ? 42 : 123) + '</v>')
  zip.file(path, change(cached))
  return zip.generateAsync({ type: 'uint8array' })
}

it('builds an uncached, formula-only Excel file with no macro or external parts', async () => {
  const bytes = await input
  const zip = await JSZip.loadAsync(bytes)
  const files = Object.values(zip.files).filter(f => !f.dir)
  expect(files.map(f => f.name).sort()).toEqual([
    '[Content_Types].xml', '_rels/.rels', 'xl/_rels/workbook.xml.rels', 'xl/sharedStrings.xml',
    'xl/styles.xml', 'xl/workbook.xml', path,
  ])
  for (const file of files) expect(await file.async('string')).not.toMatch(/macroEnabled|vbaProject|TargetMode="External"|EchoValue|ProbeDate/i)
  const xml = await zip.file(path)!.async('string')
  expect(xml).toContain('<c r="Z1"><f>37+5</f></c>')
  expect(xml.match(/<f>/g)).toHaveLength(probes.length + 2)
  expect(xml).not.toContain('</f><v>')
  expect(xml).toContain('_xlfn.XLOOKUP(')
  expect(await zip.file('xl/sharedStrings.xml')!.async('string')).toContain('xml:space="preserve"> x </t>')
  expect(createHash('sha256').update(bytes).digest('hex')).toBe(replay.inputSha256)
})

it('prepares each formula for review without executing VBA', async () => {
  const jobs = await prepare()
  expect(jobs.map(j => j.id)).toEqual(probes.map(p => p.id))
  expect(jobs.filter(j => j.dateExpression)).toHaveLength(4)
  for (const [i, job] of jobs.entries()) {
    if (!job.plan) continue
    expect(job.plan.addresses.slice(-2)).toEqual(['J' + (i + 1), 'K' + (i + 1)])
    expect(job.plan.functions).toEqual([{ module: 0, name: 'EchoValue' }])
  }
})

it('reads saved numeric caches and refuses missing, changed or erroneous evidence', async () => {
  const values = await savedResults(await syntheticSave())
  expect(values.size).toBe(48)
  expect(values.get('average')).toBe(123)
  await expect(savedResults(await input)).rejects.toThrow('Excel cache')
  for (const [from, to, error] of [
    ['<v>42</v>', '<v>41</v>', 'sentinel'],
    ['<v>123</v>', '', 'Excel cache'],
    ['<v>1</v>', '<v>2</v>', 'changed input'],
    ['SUM(A1:A4)', 'SUM(B1:B4)', 'changed formula'],
    ['<c r="J1">', '<c r="J1" t="str">', 'Excel cache'],
  ]) await expect(savedResults(await syntheticSave(xml => xml.replace(from, to)))).rejects.toThrow(error)
})

it('replays every captured Excel value and rejects a new precision difference', async () => {
  expect(archived().size).toBe(11)
  const evidence = { chromium: v3.chromium, worker: v3.workerSha256, probes: v3.probeSourcesSha256,
    values: v3.results.map(r => [r.id, r.viewer]) }
  const log = 'V1 ' + JSON.stringify(evidence)
  const current = v3.workerSha256
  await expect(report(log, 'a'.repeat(64))).rejects.toThrow('different worker build')
  const result = await report(log, current)
  expect(result).toEqual(v3)
  expect(result.results.filter(r => !r.dateExpression && r.status === 'match')).toHaveLength(44)
  expect(result.results.filter(unexpectedResult)).toEqual([])
  const tie = result.results.find(r => r.id === 'round-half-away-binary-tie')!
  expect(tie).toMatchObject({ native: 3.6900000000000004, viewer: 3.6900000000000004, status: 'match' })
  expect(unexpectedResult({ ...tie, status: 'precision-only', viewer: 3.69 })).toBe(true)
  expect(unexpectedResult({ ...tie, status: 'api-difference' })).toBe(true)
  expect(v2.results.filter((r,i) => r.viewer !== v3.results[i].viewer).map(r => r.id)).toEqual([tie.id])
  expect(v2.results.map(r => r.native)).toEqual(v3.results.map(r => r.native))
  const regressed = await report('V1 ' + JSON.stringify({ ...evidence, values: replay.results.map(r => [r.id, r.viewer]) }), current)
  expect(regressed.results.filter(unexpectedResult).map(r => r.id)).toEqual([
    'within-cell', 'roundup-binary-addition', 'rounddown-binary-product', 'round-half-away-binary-tie',
  ])
  expect(result.results.find(r => r.id === 'date-1900')).toMatchObject({ native: 60, viewer: 61, status: 'api-difference' })
  await expect(report(log + '\n' + log, current)).rejects.toThrow('one browser run')
  await expect(report(log.replace(evidence.probes, 'wrong'), current)).rejects.toThrow('outdated')
  await expect(report('V1 ' + JSON.stringify({ ...evidence, values: evidence.values.slice(1) }), current)).rejects.toThrow('missing')
  let launches = 0
  const capture = async () => {
    launches++
    return { version: 'synthetic', bytes: await syntheticSave() }
  }
  const bad = evidence.values.map(([id, value], i) => [i === 0 ? 'unknown' : id, value])
  await expect(report('V1 ' + JSON.stringify({ ...evidence, values: bad }), current, capture)).rejects.toThrow('invalid browser result')
  expect(launches).toBe(0)
  const fresh = await report(log, current, capture)
  expect(launches).toBe(1)
  expect(fresh).toMatchObject({ source: 'fresh', excel: 'synthetic', savedSha256: expect.any(String) })
  expect(fresh.replaySha256).toBeUndefined()
  expect(fresh.recordedWorkbookSha256).toBeUndefined()
  expect(fresh.results.every(r => r.status === 'mismatch')).toBe(true)
})

it('addresses only the generated workbook and verifies its path before calculating or saving', () => {
  for (const lines of [calculateScript('/tmp/demo.xlsx'), saveScript('/tmp/demo.xlsx')]) {
    expect(lines[0]).toContain('count of workbooks')
    expect(lines[1]).toContain('workbook "demo.xlsx"')
    expect(lines[4]).toContain('"/tmp/demo.xlsx"')
    expect(lines.join('\n')).not.toMatch(/active workbook|run VB|execute excel/i)
  }
})

it('keeps the fresh Excel observations separate from archive gaps and date analogues', async () => {
  const { default: capture } = await import('../validation/vba-native/2026-12-27/fresh.json')
  expect(capture.source).toBe('fresh')
  expect(v2.inputSha256).toBe(capture.inputSha256)
  expect(v2.recordedWorkbookSha256).toBe(capture.savedSha256)
  expect(v2.results.map(r => r.native)).toEqual(capture.results.map(r => r.native))
  const october = archived()
  expect(capture.workerSha256).toBe(replay.workerSha256)
  expect(capture.inputSha256).toBe(replay.inputSha256)
  expect(capture.probeSourcesSha256).toBe(replay.probeSourcesSha256)
  expect(capture.results).toHaveLength(replay.results.length)
  for (const [i, { native, status, ...probe }] of capture.results.entries()) {
    const { native: historical, status: previous, ...original } = replay.results[i]
    expect(probe).toEqual(original)
    expect(Number.isFinite(native)).toBe(true)
    expect(october.get(probe.id) ?? null).toBe(historical)
    if (historical !== null) expect([native, status]).toEqual([historical, previous])
  }
  const formulas = capture.results.filter(r => !r.dateExpression)
  expect(formulas).toHaveLength(44)
  expect(formulas.filter(r => r.status !== 'match').map(r => [r.id, r.native, r.status])).toEqual([
    ['within-cell', 0, 'mismatch'],
    ['roundup-binary-addition', 0.3, 'mismatch'],
    ['rounddown-binary-product', 435, 'mismatch'],
    ['round-half-away-binary-tie', 3.6900000000000004, 'precision-only'],
  ])
})
