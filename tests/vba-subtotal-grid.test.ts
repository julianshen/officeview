import { readFileSync } from 'node:fs'
import JSZip from 'jszip'
import { expect, it } from 'vitest'
import { manifestSha256, readSubtotals, spec, subtotalBook } from '../scripts/vba-subtotal-grid'
import { digest } from '../scripts/excel-precision-grid'
import { subtotalKind } from '../src/worker/vba/wire'

it('checks both families against the worksheet recording and the procedure run', async () => {
  const read = (kind: string) => JSON.parse(readFileSync('validation/vba-native/2026-12-29/subtotal-' + kind + '.json', 'utf8'))
  const excel = read('excel'), worker = read('chain')
  expect(excel.inputSha256).toBe(digest(await subtotalBook()))
  expect(excel.manifestSha256).toBe(manifestSha256)
  expect(worker.manifestSha256).toBe(manifestSha256)
  expect(excel.values).toEqual(spec.expected)
  expect(excel.doubled).toEqual(spec.doubled)
  expect(worker.values).toEqual(excel.values)
  expect(worker.formulas).toEqual([...excel.values, ...excel.doubled])
  const kinds = ['average', 'count', 'max', 'min', 'sum']
  expect(spec.codes.map(subtotalKind)).toEqual([...kinds, ...kinds, 'counta', 'counta'])
  for (const bad of [0,6,7,8,10,11,100,106,201,1.5,NaN]) expect(subtotalKind(bad)).toBeUndefined()
})

it('keeps the original ten codes and their archived results reproducible', () => {
  const read = (part: string) => readFileSync('validation/vba-native/2026-12-28/subtotal-' + part + '.json')
  const bytes = read('cases'), old = JSON.parse(bytes.toString())
  expect(spec.rows).toEqual(old.rows)
  expect(spec.hidden).toEqual(old.hidden)
  expect(spec.codes.slice(0, 10)).toEqual(old.codes)
  expect(spec.expected.slice(0, 10)).toEqual(old.expected)
  expect(spec.doubled.slice(0, 10)).toEqual(old.doubled)
  for (const part of ['excel', 'worker', 'chain']) {
    const observation = JSON.parse(read(part).toString())
    expect(observation.manifestSha256).toBe(digest(bytes))
    expect(observation.values).toEqual(old.expected)
    if (part === 'chain') expect(observation.formulas).toEqual([...old.expected, ...old.doubled])
  }
})

it('requires the fixed filter, hidden rows and unseeded SUBTOTAL formulas', async () => {
  const input = await subtotalBook()
  const zip = await JSZip.loadAsync(input), path = 'xl/worksheets/sheet1.xml'
  expect(Object.keys(zip.files).some(file => /vba|external/i.test(file))).toBe(false)
  const xml = await zip.file(path)!.async('string')
  expect(xml.match(/<f>SUBTOTAL/g)).toHaveLength(12)
  expect(await readSubtotals(input, false)).toEqual({ values: [], doubled: [] })
  await expect(readSubtotals(input, true)).rejects.toThrow('missing cache')
  for (const [from, to, fault] of [
    ['hidden="1"', 'hidden="0"', 'filter changed'], ['val="Keep"', 'val="Drop"', 'filter changed'],
    ['ref="A1:B9"', 'ref="A2:B9"', 'filter changed'], ['SUBTOTAL(1,', 'SUBTOTAL(2,', 'invalid D11'],
    ['</f>', '</f><v>42</v>', 'seeded output'],
  ]) {
    zip.file(path, xml.replace(from, to))
    await expect(readSubtotals(await zip.generateAsync({ type: 'uint8array' }), false)).rejects.toThrow(fault)
  }
})
