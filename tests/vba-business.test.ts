import { readFileSync } from 'node:fs'
import JSZip from 'jszip'
import { expect, it } from 'vitest'
import { businessBook, businessControls, captureBusiness, readBusinessBook } from '../scripts/vba-business-grid'
import { digest } from '../scripts/excel-precision-grid'
import { archivedBusiness, compareBusiness } from '../scripts/vba-business-results'
import { compareVba } from '../scripts/vba-reference'
import { BUSINESS_CASES } from './helpers/vba-business-cases'

const viewer = JSON.parse(readFileSync('validation/vba-native/2026-12-28/viewer.json', 'utf8'))
const path = 'xl/worksheets/sheet1.xml'
const input = businessBook()
const probes = businessControls()

// Artificial caches exercise validation only. No application is opened.
async function synthetic(change = (xml: string) => xml) {
  const zip = await JSZip.loadAsync(await input)
  const xml = await zip.file(path)!.async('string')
  zip.file(path, change(xml.replace(/<f>([^<]+)<\/f>/g, (raw, f) => raw + '<v>' + (f === '37+5' ? 42 : 7) + '</v>')))
  return zip.generateAsync({ type: 'uint8array' })
}

it('makes one deterministic uncached XLSX with no project, user functions or external references', async () => {
  const bytes = await input
  const zip = await JSZip.loadAsync(bytes)
  const files = Object.values(zip.files).filter(f => !f.dir)
  expect(files.map(f => f.name).sort()).toEqual([
    '[Content_Types].xml', '_rels/.rels', 'xl/_rels/workbook.xml.rels', 'xl/sharedStrings.xml',
    'xl/styles.xml', 'xl/workbook.xml', path,
  ])
  for (const file of files) expect(await file.async('string')).not.toMatch(/macroEnabled|vbaProject|TargetMode="External"|FinalPrice\(|NetOrders\(/i)
  expect(await readBusinessBook(bytes, false)).toEqual([])
  const xml = await zip.file(path)!.async('string')
  expect(xml.match(/<f>/g)).toHaveLength(515)
  expect(xml).toContain('<c r="Z1"><f>37+5</f></c>')
  expect(xml).not.toContain('</f><v>')
  expect(new Set(probes.map(p => p.id)).size).toBe(198)
  expect(probes.filter(p => p.sheet === 'Order Lines')).toHaveLength(8)
  expect(Buffer.from(await businessBook()).equals(Buffer.from(bytes))).toBe(true)
})

it('rejects seeded formulas, stale inputs, changed formulas and incomplete or erroneous saves', async () => {
  await expect(readBusinessBook(await synthetic(), false)).rejects.toThrow('seeded output')
  await expect(readBusinessBook(await input, true)).rejects.toThrow('missing cache')
  for (const [from, to, error] of [
    ['<v>42</v>', '<v>41</v>', 'wrong sentinel'],
    ['<v>0</v>', '<v>1</v>', 'input changed'],
    ['"Ground"', '"Pickup"', 'invalid B2'],
    ['</f><v>7</v>', '</f>', 'missing cache'],
    ['r="B2"', 'r="B2" t="e"', 'invalid B2'],
  ]) await expect(readBusinessBook(await synthetic(xml => xml.replace(from, to)), true)).rejects.toThrow(error)
})

it('keeps worksheet observations separate from native VBA, even for exact control values', async () => {
  const pending = await compareBusiness(viewer)
  expect(pending.totals.pending).toBe(514)
  expect(pending.workflows).toBe(49)
  const mock = await captureBusiness(await synthetic(), 'test')
  expect(mock.values).toHaveLength(514)
  const bytes = Buffer.from(JSON.stringify(mock))
  expect(archivedBusiness(bytes, digest(bytes))).toEqual(mock)
  expect(() => archivedBusiness(Buffer.concat([bytes, Buffer.from(' ')]), digest(bytes))).toThrow('capture changed')
  mock.values = pending.results.map(r => r.observed!)
  const first = await compareBusiness(viewer, mock)
  expect(first.totals.exact).toBe(514)
  expect(first.nativeVba.buttons.inputs.missing).toBe(95)
  expect(first.nativeVba.functions.inputs.missing).toBe(103)
  expect(() => compareVba(viewer, mock)).toThrow()
  const set = (id: string, address: string, v: number) => {
    const i = probes.findIndex(p => p.id === id && p.address === address)
    expect(i).toBeGreaterThanOrEqual(0)
    mock.values[i] = v
  }
  set('F10-century-span', 'G2', 60)
  set('B10-century-1900', 'F2', 29)
  set('B10-century-1900', 'D2', 1901)
  set('F16-ordinary', 'A2', -999)
  const changed = await compareBusiness(viewer, mock)
  expect(changed.totals).toEqual({ exact: 510, 'date-system': 1, different: 3, pending: 0 })
  expect(changed.results.find(r => r.sheet === 'Order Lines')?.status).toBe('different')
  for (const bad of [{ values: mock.values.slice(1) }, { manifestSha256: '' }, { inputSha256: '' }, { savedSha256: '' }])
    await expect(compareBusiness(viewer, { ...mock, ...bad })).rejects.toThrow('unexpected worksheet capture')
})

it('replays the Excel worksheet capture and limits the exception to the measured day count', async () => {
  const capture = archivedBusiness(readFileSync('validation/vba-native/2026-12-28/business.json'))
  const report = await compareBusiness(viewer, capture)
  expect(report.excel).toBe('16.118.1')
  expect(report.totals).toEqual({ exact: 513, 'date-system': 1, different: 0, pending: 0 })
  expect(report.results.filter(r => r.status !== 'exact')).toEqual([
    expect.objectContaining({ id: 'F10-century-span', address: 'G2', ref: 'G650', observed: 59, excel: 60 }),
  ])
  expect(report.results.find(r => r.id === 'B10-century-1900' && r.address === 'F2'))
    .toMatchObject({ status: 'exact', observed: 28, excel: 28 })
  expect(report.nativeVba.buttons.inputs.missing + report.nativeVba.functions.inputs.missing).toBe(198)
})

it('builds expanded worksheet controls with no VBA, expected values or cached formulas', async () => {
  const grid = businessControls(true)
  expect(grid.slice(0, probes.length)).toEqual(probes)
  expect(grid.slice(probes.length).map(row => row.id)).toEqual(BUSINESS_CASES.map(c => c.id))
  expect(grid.slice(probes.length).every(row => row.address === 'D2' && row.sheet === 'Data')).toBe(true)
  const bytes = await businessBook(true)
  expect(digest(bytes)).toBe('45355080efd21aed1ef3bcaf093119012a712825645cbed83ed3233b1a58d4f8')
  const zip = await JSZip.loadAsync(bytes)
  const strings = await zip.file('xl/sharedStrings.xml')!.async('string')
  expect(strings).toContain('<t xml:space="preserve">  box 007 </t>')
  expect(strings).toContain('<t xml:space="preserve"> zz 09 b </t>')
  await expect(readBusinessBook(bytes, false, true)).resolves.toEqual([])
  await expect(readBusinessBook(bytes, true, true)).rejects.toThrow('missing cache')
  expect(Object.keys(zip.files).sort()).toEqual(Object.keys((await JSZip.loadAsync(await input)).files).sort())
  for (const file of Object.values(zip.files).filter(f => !f.dir))
    expect(await file.async('string')).not.toMatch(/macroEnabled|vbaProject|TargetMode="External"|Function WeeklyWages|Sub NormalizePart/i)
  const xml = await zip.file(path)!.async('string')
  expect(xml.match(/<f>/g)).toHaveLength(617)
  expect(xml).not.toContain('</f><v>')
  expect(xml).not.toMatch(/<f>[^<]*[\[\]!]/)
  for (const item of BUSINESS_CASES) expect(xml).not.toContain(item.entry + '(')
})
