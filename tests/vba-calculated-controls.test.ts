import { expect, it } from 'vitest'
import JSZip from 'jszip'
import { calculatedBook, formula, readCalculated } from '../scripts/vba-calculated-grid'

it('starts with unfiltered rows, a real calculated column and no answers', async () => {
  const input = await calculatedBook()
  expect(await readCalculated(input, false)).toEqual({ visible: [2, 3, 4, 5], products: [], results: [] })
  await expect(readCalculated(input, true)).rejects.toThrow('missing cache')
})

it.each([
  ['tables/table1', formula, '1'],
  ['worksheets/sheet1', formula, '1'],
  ['worksheets/sheet1', '<row r="3"', '<row r="3" hidden="1"'],
  ['worksheets/sheet2', '</f>', '</f><v>19</v>'],
])('rejects altered input in %s at %s', async (part, from, to) => {
  const zip = await JSZip.loadAsync(await calculatedBook())
  const path = 'xl/' + part + '.xml'
  const xml = await zip.file(path)!.async('string')
  expect(xml).toContain(from)
  zip.file(path, xml.replace(from, to))
  await expect(readCalculated(await zip.generateAsync({ type: 'uint8array' }), false)).rejects.toThrow()
})
