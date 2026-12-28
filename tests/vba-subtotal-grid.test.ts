import { readFileSync } from 'node:fs'
import JSZip from 'jszip'
import { expect, it } from 'vitest'
import { manifestSha256, readSubtotals, spec, subtotalBook } from '../scripts/vba-subtotal-grid'
import { digest } from '../scripts/excel-precision-grid'
import { subtotalKind } from '../src/worker/vba/wire'

it('checks both families against the worksheet recording and the procedure run', async () => {
  const read = (kind: string) => JSON.parse(readFileSync('validation/vba-native/2026-12-28/subtotal-' + kind + '.json', 'utf8'))
  const excel = read('excel'), worker = read('worker')
  expect(excel.inputSha256).toBe(digest(await subtotalBook()))
  expect(excel.manifestSha256).toBe(manifestSha256)
  expect(worker.manifestSha256).toBe(manifestSha256)
  expect(excel.values).toEqual(spec.expected)
  expect(excel.doubled).toEqual(spec.doubled)
  expect(worker.values).toEqual(excel.values)
  const chain = read('chain')
  expect(chain.manifestSha256).toBe(manifestSha256)
  expect(chain.values).toEqual(excel.values)
  expect(chain.formulas).toEqual([...excel.values, ...excel.doubled])
  const kinds = ['average', 'count', 'max', 'min', 'sum']
  expect(spec.codes.map(subtotalKind)).toEqual([...kinds, ...kinds])
  for (const bad of [0,3,6,7,8,10,11,100,103,201,1.5,NaN]) expect(subtotalKind(bad)).toBeUndefined()
})

it('requires the fixed filter, hidden rows and unseeded SUBTOTAL formulas', async () => {
  const input = await subtotalBook()
  const zip = await JSZip.loadAsync(input), path = 'xl/worksheets/sheet1.xml'
  expect(Object.keys(zip.files).some(file => /vba|external/i.test(file))).toBe(false)
  const xml = await zip.file(path)!.async('string')
  expect(xml.match(/<f>SUBTOTAL/g)).toHaveLength(10)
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
