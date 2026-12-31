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
