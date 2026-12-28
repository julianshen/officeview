import { readFileSync } from 'node:fs'
import JSZip from 'jszip'
import { expect, it } from 'vitest'
import { edgeBook, expectations, readEdgeBook } from '../scripts/vba-edge-grid'
import { compareEdges, pinnedEdges } from '../scripts/vba-edge-results'

const dir = 'validation/vba-native/2026-12-28/'
const worker = readFileSync(dir + 'edges-worker.json')
const excel = readFileSync(dir + 'edges-excel.json')
const a = JSON.parse(worker.toString())
const b = JSON.parse(excel.toString())
const sheet = 'xl/worksheets/sheet1.xml'

it('builds only uncached worksheet controls in a fixed, macro-free workbook', async () => {
  const input = await edgeBook()
  const zip = await JSZip.loadAsync(input)
  const files = Object.values(zip.files).filter(f => !f.dir)
  expect(files.map(f => f.name).sort()).toEqual([
    '[Content_Types].xml', '_rels/.rels', 'xl/_rels/workbook.xml.rels', 'xl/sharedStrings.xml',
    'xl/styles.xml', 'xl/workbook.xml', sheet,
  ])
  for (const file of files) expect(await file.async('string')).not.toMatch(/macroEnabled|vbaProject|TargetMode="External"|CInt\(|CLng\(/i)
  const xml = await zip.file(sheet)!.async('string')
  expect(xml.match(/<f>/g)).toHaveLength(73)
  expect(xml.match(/SORTBY\(/g)).toHaveLength(42)
  expect(xml.match(/FILTER\(/g)).toHaveLength(6)
  expect(await readEdgeBook(input, false)).toEqual([])
  await expect(readEdgeBook(input, true)).rejects.toThrow('missing cache')
  zip.file(sheet, xml.replace('</f>', '</f><v>1</v>'))
  await expect(readEdgeBook(await zip.generateAsync({ type: 'uint8array' }), false)).rejects.toThrow('seeded output')
})

it('validates saved cells independently of the order in the XML', async () => {
  // Fixture values deliberately differ from the expected results.
  const zip = await JSZip.loadAsync(await edgeBook())
  const raw = await zip.file(sheet)!.async('string')
  const xml = raw.replace(/<f>([^<]+)<\/f>/g, (all, f) => all + '<v>' + (f === '37+5' ? 42 : 9) + '</v>')
  const read = async (data: string) => {
    zip.file(sheet, data)
    return readEdgeBook(await zip.generateAsync({ type: 'uint8array' }), true)
  }
  const results = await read(xml)
  expect(results.flatMap(v => v.values)).toEqual(Array(72).fill(9))
  await expect(read(xml.replace('37+5', '36+6'))).rejects.toThrow('invalid Z1')
  await expect(read(xml.replace('<v>42</v>', '<v>43</v>'))).rejects.toThrow('wrong sentinel')
  await expect(read(xml.replace('<v>0</v>', '<v>1</v>'))).rejects.toThrow('input changed')
  await expect(read(xml.replace('r="H1"', 'r="H1" t="b"'))).rejects.toThrow('non-numeric')
})

it('compares all controls exactly and keeps native VBA pending', async () => {
  expect(new Set(expectations.map(e => e.id)).size).toBe(37)
  expect(expectations.flatMap(x => x.values)).toHaveLength(72)
  const result = await compareEdges(pinnedEdges(worker, 'worker'), pinnedEdges(excel, 'excel'))
  expect(result.totals).toEqual({ exact: 37, different: 0 })
  expect(result.nativeVba).toBe('pending')
  for (const index of [0, 1]) {
    const pair = [structuredClone(a), structuredClone(b)]
    pair[index].results[0].values.reverse()
    pair[index].results[7].values[0] += 1
    pair[index].results[21].values[0] += Number.EPSILON
    expect((await compareEdges(pair[0], pair[1])).totals.different).toBe(3)
  }
})

it('rejects mismatched digests, duplicate IDs, wrong widths and non-finite observations', async () => {
  expect(() => pinnedEdges(worker, 'excel')).toThrow('archive')
  await expect(compareEdges(a, { ...b, inputSha256: a.workerSha256 })).rejects.toThrow('workbook')
  for (const [x, y] of [[a, b], [b, a]]) {
    const compare = (data: unknown) => x === a ? compareEdges(data, y) : compareEdges(y, data)
    await expect(compare({ ...x, manifestSha256: '' })).rejects.toThrow('evidence')
    await expect(compare({ ...x, results: x.results.slice(1) })).rejects.toThrow('evidence')
    for (const bad of [x.results[1], { id: x.results[0].id, values: [] },
      { id: x.results[0].id, values: [1, 2, 3, 4, 5, Infinity] }])
      await expect(compare({ ...x, results: [bad, ...x.results.slice(1)] })).rejects.toThrow('result')
  }
})
