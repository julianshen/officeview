import { afterEach, expect, it } from 'vitest'
import { cleanup, fireEvent, render } from '@testing-library/react'
import { OfficeDoc } from '../src/components/OfficeDoc'
import { detectAndParse } from '../src/components/loadOfficeSource'
import { OfficePackage } from '../src/core/zip'
import { MAX_PROJECT, VbaError } from '../src/core/vba/compound'
import { decompress } from '../src/core/vba/compression'
import { readProject } from '../src/core/vba/source'
import { readPagedProject } from '../src/core/vba/paged'
import { asVariant } from '../src/testdata/macro-fixtures'
import { buildDocx, buildPptx, buildXlsx } from '../src/testdata/ooxml-builders'
import { code, metadata, fixture, u32 } from './helpers/vba-fixture'

afterEach(cleanup)

it('uses the code page and module offset and labels automatic procedure names', () => {
  expect(readProject(fixture())).toEqual({ protected: false, modules: [{ name: 'Book', kind: 'document', text: code, automatic: ['workbook_open'] }] })
})
it('withholds changed protection, nonempty passwords, hidden, duplicate and missing markers before module reads', () => {
  for (const data of [metadata.replace('DBD9', 'DAD9'), metadata.replace('19E9"', '19E900"'), metadata.replace('11EE', '1100'), metadata + metadata, '']) {
    expect(readProject(fixture(data, 0xffffffff))).toEqual({ protected: true })
  }
})
it('refuses FAT, miniFAT and sibling cycles, oversized containers, invalid offsets and unsupported encodings', () => {
  for (const [p, id] of [[516, 1], [2048, 0], [1024 + 128 + 72, 1]]) {
    const bytes = fixture()
    bytes.set(u32(id), p)
    expect(() => readProject(bytes)).toThrow(VbaError)
  }
  for (const bytes of [new Uint8Array(MAX_PROJECT + 1), fixture(metadata, 0xffffffff), fixture(metadata, 3, 65535)]) {
    expect(() => readProject(bytes)).toThrow(VbaError)
  }
})
it('copies overlapping tokens and raw chunks, refusing bad references, truncated chunks and excessive output', () => {
  const encoded = new Uint8Array([1, 3, 176, 2, 65, 2, 0])
  expect([...decompress(encoded, new Uint8Array(6))]).toEqual(Array(6).fill(65))
  expect(decompress(new Uint8Array([1, 255, 63, ...Array(4096).fill(65)]), new Uint8Array(4096))).toHaveLength(4096)
  expect(() => decompress(encoded, new Uint8Array(5))).toThrow(VbaError)
  for (const bad of [encoded.slice(0, -1), [1, 2, 176, 1, 0, 0], [1, 3, 176, 2, 65, 255, 15]]) {
    expect(() => decompress(new Uint8Array(bad), new Uint8Array(4096))).toThrow(VbaError)
  }
})
it('bounds deterministic mutations and truncations with typed refusals', () => {
  const original = fixture()
  for (let i = 0; i < 256; i++) {
    const bytes = original.slice()
    bytes[(i * 421) % bytes.length] ^= 0xff
    try { readProject(i % 3 ? bytes : bytes.slice(0, i * 13)) }
    catch (error) { expect(error).toBeInstanceOf(VbaError) }
  }
})
it('reads a paged Blob by part with an enforced byte limit', async () => {
  const project = fixture()
  const bytes = await asVariant(await buildXlsx([]), 'xlsm', { parts: { 'xl/vbaProject.bin': project } })
  const blob = new Blob([bytes as BlobPart])
  expect(await readPagedProject(blob, 'xl/vbaProject.bin', MAX_PROJECT)).toEqual(project)
  await expect(readPagedProject(blob, 'xl/vbaProject.bin', 8)).rejects.toThrow()
})
it('opens source only on request, treats it as text, enforces copy policy and clears it on replacement', async () => {
  const data = await asVariant(await buildDocx([{ runs: [{ text: 'example' }] }]), 'docm', { parts: { 'word/vbaProject.bin': fixture() } })
  const doc = await detectAndParse(await OfficePackage.load(data))
  const ui = render(<OfficeDoc document={doc} allowCopy={false} />)
  expect(ui.container.querySelector('pre')).toBeNull()
  fireEvent.click(await ui.findByRole('button', { name: 'Macros' }))
  const source = await ui.findByRole('region', { name: 'VBA source' })
  expect(source.querySelector('pre')?.textContent).toBe(code)
  const search = ui.getByRole('searchbox', { name: 'Find in modules' })
  fireEvent.change(search, { target: { value: '<i>' } })
  fireEvent.keyDown(search, { key: 'Enter' })
  expect(source.querySelector('mark')?.textContent).toBe('<i>')
  expect(source.querySelector('pre')?.textContent).toBe(code)
  expect(source.querySelector('i')).toBeNull()
  expect(fireEvent.copy(source.querySelector('pre')!)).toBe(false)
  const ppt = await asVariant(await buildPptx([{ paragraphs: [] }]), 'pptm', { parts: { 'ppt/vbaProject.bin': fixture('') } })
  ui.rerender(<OfficeDoc document={await detectAndParse(await OfficePackage.load(ppt))} />)
  expect(ui.container.querySelector('pre')).toBeNull()
  fireEvent.click(await ui.findByRole('button', { name: 'Macros' }))
  await ui.findByText(/source withheld/)
  expect(ui.queryByRole('searchbox', { name: 'Find in modules' })).toBeNull()
  expect(ui.container.querySelector('pre')).toBeNull()
})

const paddedCode = 'Sub ShowAmount()\r\nEnd Sub\r\n'.padEnd(32)
const standardProject = metadata.replace('Document=Book/&H00000000', 'Module=Book')
it.each(['dir', 'module'] as const)('views a final unused zero flag in the %s stream without permitting execution', where => {
  const bytes = fixture(standardProject, 3, 1252, paddedCode, where)
  const canonical = readProject(fixture(standardProject, 3, 1252, paddedCode), true)
  expect(readProject(bytes)).toEqual(canonical)
  expect(() => readProject(bytes, true)).toThrow(VbaError)
  expect(readProject(fixture('', 3, 1252, paddedCode, where))).toEqual({ protected: true })
})

it('only tolerates a single terminal zero flag following a complete token group for display', () => {
  const literals = [0, 65, 66, 67, 68, 69, 70, 71, 72]
  const chunk = (body: number[]) => [body.length - 1, 0xb0, ...body]
  const padded = [1, ...chunk([...literals, 0])]
  const decode = (input: number[], limit = 4096) => decompress(new Uint8Array(input), new Uint8Array(limit), 'view')
  expect([...decode(padded, 8)]).toEqual(literals.slice(1))
  expect(() => decompress(new Uint8Array(padded), new Uint8Array(8))).toThrow(VbaError)
  for (const bad of [[1, ...chunk([0])], [1, ...chunk([...literals, 1])],
    [1, ...chunk([...literals, 1, 0])], [...padded, ...chunk(literals)], padded.slice(0, -1)])
    expect(() => decode(bad)).toThrow(VbaError)
  // A real ninth literal zero is data, not padding.
  expect([...decode([1, ...chunk([...literals, 0, 0])])]).toEqual([...literals.slice(1), 0])
  expect(() => decode(padded, 7)).toThrow(VbaError)
})

// Seven literal bytes and one distance-one copy fill a 4 KiB chunk.
// Office can append a zero flag after those eight tokens, even mid-stream.
const fullChunk = (byte: number, flag = 0) =>
  [0x0a, 0xb0, 0x80, ...Array(7).fill(byte), 0xf6, 0x0f, flag]
const tail = [1, 0xb0, 0, 67]

it('displays padded full chunks and resumes at each next header, only in view mode', () => {
  const input = new Uint8Array([1, ...fullChunk(65), ...fullChunk(66), ...tail])
  const out = new Uint8Array(8193)
  const text = new TextDecoder().decode(decompress(input, out, 'view'))
  expect(text).toBe('A'.repeat(4096) + 'B'.repeat(4096) + 'C')
  expect(() => decompress(input, out, 'strict')).toThrow(VbaError)
  expect(() => decompress(input, out.subarray(1), 'view')).toThrow(/limit/)
})

it('rejects malformed padding and still validates the next chunk independently', () => {
  for (const chunks of [
    [...fullChunk(65, 1), ...tail],
    [...fullChunk(65), 1], // incomplete next header
    [...fullChunk(65), 0, 0xb0, 0], // empty token group
    [...fullChunk(65), 2, 0xb0, 1, 0, 0], // copy across the chunk boundary
  ]) {
    expect(() => decompress(new Uint8Array([1, ...chunks]), new Uint8Array(8193), 'view')).toThrow(VbaError)
  }
})

it('shows the same source in the workbook but only offers the canonical project for review', { timeout: 15000 }, async () => {
  for (const padded of [true, false]) {
    const project = fixture(standardProject, 3, 1252, paddedCode, padded ? 'module' : undefined)
    const bytes = await asVariant(await buildXlsx([{ name: 'Data', rows: [{ r: 1, cells: [{ ref: 'A1', v: 7 }] }] }]),
      'xlsm', { parts: { 'xl/vbaProject.bin': project } })
    const doc = await detectAndParse(await OfficePackage.load(bytes))
    const ui = render(<OfficeDoc document={doc} interactiveSheets allowMacroExecution />)
    const wait = { timeout: 5000 }
    fireEvent.click(await ui.findByRole('button', { name: 'Macros' }, wait))
    const panel = await ui.findByRole('region', { name: 'VBA source' }, wait)
    expect(panel.querySelector('pre')?.textContent).toBe(paddedCode)
    fireEvent.click(await ui.findByRole('button', { name: 'Choose a macro' }, wait))
    if (padded) {
      await ui.findByText(/Unavailable\. Check workbook restrictions/)
      expect(ui.queryByText('Book.ShowAmount')).toBeNull()
    } else await ui.findByText('Book.ShowAmount')
    expect(ui.queryByText('Run once')).toBeNull()
    ui.unmount()
  }
})
