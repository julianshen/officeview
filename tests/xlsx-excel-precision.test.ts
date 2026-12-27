import { expect, test } from 'vitest'
import JSZip from 'jszip'
import { OfficePackage } from '../src/core/zip'
import { parseXlsx } from '../src/xlsx/parse'
import { round15 } from '../src/xlsx/formula/evaluator'
import { evaluateWorkbookFormulas } from '../src/xlsx/formula/workbook'
import { digest, extractPrecision, precisionBook } from '../scripts/excel-precision-grid'
import { archivedGrid, replayControls, replayGrid } from '../scripts/excel-precision-replay'

test('matches every raw grid result and both spellings of the original Excel controls', async () => {
  expect(replayControls()).toBe(24)
  expect(await replayGrid()).toBe(8027)
})

test('recalculates the uncached grid through the workbook dependency engine', async () => {
  const grid = archivedGrid()
  const bytes = await precisionBook()
  expect(digest(bytes)).toBe(grid.inputSha256)
  const doc = await parseXlsx(await OfficePackage.load(bytes))
  expect(doc.macros?.length ?? 0).toBe(0)
  evaluateWorkbookFormulas(doc, { forceRecalc: true })
  const cells = doc.sheets[0].rows.flatMap(r => r.cells)
  expect(cells).toHaveLength(8028)
  const bad = cells.filter(c => c.valueIsError || c.value !== (c.ref === 'Z1' ? 42 : round15(grid.rows[c.row][c.col])))
  expect(bad.map(c => c.ref)).toEqual([])
})

test('the native cutoff depends on the left exponent and excludes equality, for both signs', () => {
  const rows = archivedGrid().rows.slice(512, 681)
  let wrongLeft = 0, wrongRight = 0, wrongLarger = 0, signed = 0
  // The operands straddle 1. This independent check uses the known step
  // sizes on either side instead of the evaluator's exponent extraction.
  const threshold = (n: number) => n < 1 ? 2 ** -50 : 2 ** -49
  for (const [a, b, ab, ba, plus, negativeA, negativeB, subtract] of rows) {
    for (const [left, right, result] of [[a, b, ab], [b, a, ba]]) {
      const diff = left - right
      const cancel = (n: number) => Math.abs(diff) < threshold(n) ? 0 : diff
      if (cancel(left) !== result) wrongLeft++
      if (cancel(right) !== result) wrongRight++
      if (cancel(Math.max(left, right)) !== result) wrongLarger++
    }
    if (plus !== ab || negativeA !== -ab || negativeB !== -ba || subtract !== -ab) signed++
  }
  expect({ wrongLeft, wrongRight, wrongLarger, signed }).toEqual({ wrongLeft: 0, wrongRight: 88, wrongLarger: 44, signed: 0 })
  expect(rows[8][3]).toBe(-(2 ** -50))
})

test('rejects mismatched inputs, shapes and cached results', async () => {
  const grid = archivedGrid()
  await expect(replayGrid({ ...grid, inputSha256: '' })).rejects.toThrow('changed precision workbook')
  grid.rows[0].pop()
  await expect(replayGrid(grid)).rejects.toThrow('grid width')
  const altered = archivedGrid()
  altered.rows[0][0] = 1
  await expect(replayGrid(altered)).rejects.toThrow('A1 ')
})

test('rejects unsaved or changed probes before accepting any numbers', async () => {
  const input = await precisionBook()
  await expect(extractPrecision(input, 'test')).rejects.toThrow('invalid grid result Z1')
  const zip = await JSZip.loadAsync(input)
  const part = 'xl/worksheets/sheet1.xml'
  const xml = await zip.file(part)!.async('text')
  zip.file(part, xml.replace('<f>37+5</f>', '<f>37+5</f><v>42</v>').replace('<f>1+1*1/', '<f>2+1*1/'))
  await expect(extractPrecision(await zip.generateAsync({ type: 'uint8array' }), 'test')).rejects.toThrow('grid formula A1')
})

test('resolves shared followers by index, including overlapping Excel spans', async () => {
  const zip = await JSZip.loadAsync(await precisionBook())
  const part = 'xl/worksheets/sheet1.xml'
  // A small prefix suffices. Success here means validation reaches E2.
  const xml = (await zip.file(part)!.async('text'))
    .replace('<f>37+5</f>', '<f>37+5</f><v>42</v>')
    .replace(/4503599627370496/g, '4503599627370490')
    .replace(/<f>([^<]+)<\/f><\/c>/g, '<f>$1</f><v>1</v></c>')
    .replace('<f>A1-1</f>', '<f t="shared" ref="C1:C32" si="1">A1-1</f>')
    .replace('<f>A2-1</f>', '<f t="shared" si="1"/>')
    .replace('<f>A2+(-1)</f>', '<f>1</f>')
  async function extract(source: string) {
    zip.file(part, source)
    return extractPrecision(await zip.generateAsync({ type: 'uint8array' }), 'test')
  }
  await expect(extract(xml)).rejects.toThrow('grid formula E2')
  await expect(extract(xml.replace('si="1"/>', 'si="2"/>'))).rejects.toThrow('grid follower C2')
  await expect(extract(xml.replace('C1:C32', 'C1:C1'))).rejects.toThrow('grid follower C2')
  await expect(extract(xml.replace('si="1"/>', 'ref="C2:C20" si="2">A2-1</f>'))).rejects.toThrow('grid formula E2')
})
