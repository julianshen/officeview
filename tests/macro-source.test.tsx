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

afterEach(cleanup)
const u16 = (n: number) => [n & 255, (n >>> 8) & 255]
const u32 = (n: number) => [...u16(n), ...u16(n >>> 16)]
const text = (s: string) => Array.from(s, c => c.charCodeAt(0))
const wide = (s: string) => text(s).flatMap(u16)
const record = (tag: number, bytes: number[] = []) => [...u16(tag), ...u32(bytes.length), ...bytes]
function literals(data: number[]) {
  const chunk: number[] = []
  for (let i = 0; i < data.length; i += 8) chunk.push(0, ...data.slice(i, i + 8))
  return [1, ...u16(0xb000 + chunk.length - 1), ...chunk]
}

// Unlocked metadata from XlsxWriter's examples/vbaProject.bin. All streams,
// records and module text are synthetic. Nothing opens Office.
const metadata = [
  'ID="{8D807122-0657-42C8-BC6F-4B5FD08031C9}"', 'Document=Book/&H00000000',
  'CMG="DBD966ECE4F0E4F0E4F0E4F0"', 'DPB="5557E86E18E919E919E9"', 'GC="CFCD72F0961011111111EE"', '',
].join('\r\n')
const code = "Private Sub Workbook_Open()\r\n' café <i>sample</i>\r\nEnd Sub\r\n"
function fixture(project = metadata, offset = 3, cp = 1252) {
  const dir = literals([
    ...record(1, u32(1)), ...record(2, u32(1033)), ...record(0x14, u32(1033)), ...record(3, u16(cp)),
    ...record(9, u32(0)), ...u16(0), ...record(15, u16(1)), ...record(0x13, u16(0)),
    ...record(0x19, text('Book')), ...record(0x47, wide('Book')), ...record(0x1a, text('Data')), ...record(0x32, wide('Data')),
    ...record(0x1c), ...record(0x48), ...record(0x31, u32(offset)), ...record(0x1e, u32(0)), ...record(0x2c, u16(0)),
    ...record(0x22), ...record(0x2b), ...record(0x10),
  ])
  const bytes = new Uint8Array(7 * 512)
  const put = (at: number, n: number) => bytes.set(u32(n), at)
  bytes.set([0xd0, 0xcf, 0x11, 0xe0, 0xa1, 0xb1, 0x1a, 0xe1])
  bytes.set([3, 0, 254, 255, 9, 0, 6, 0], 26)
  put(44, 1); put(48, 1); put(56, 4096); put(60, 3); put(64, 1); put(68, -2)
  bytes.fill(255, 80, 1024)
  ;[-3, 2, -2, -2, 5, -2].forEach((n, i) => put(512 + 4 * i, n))
  function entry(id: number, name: string, kind: number, start: number, size: number, right = -1, child = -1) {
    const p = 1024 + id * 128
    bytes.set(wide(name), p)
    bytes[p + 64] = name.length * 2 + 2
    bytes[p + 66] = kind
    put(p + 68, -1); put(p + 72, right); put(p + 76, child)
    put(p + 116, start); put(p + 120, size)
  }
  entry(0, 'Root Entry', 5, 4, 1024, -1, 1)
  entry(2, 'VBA', 1, 0, 0, -1, 3)
  let next = 0
  function stream(id: number, name: string, data: number[], right = -1) {
    entry(id, name, 2, data.length ? next : -2, data.length, right)
    bytes.set(data, 2560 + next * 64)
    for (let p = 0; p < data.length; p += 64, next++) put(2048 + next * 4, p + 64 >= data.length ? -2 : next + 1)
  }
  stream(1, 'PROJECT', text(project), 2)
  stream(3, 'dir', dir, 4)
  stream(4, 'Data', [42, 42, 42, ...literals(text(code))])
  return bytes
}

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
  fireEvent.click(ui.getByRole('button', { name: 'Macros' }))
  const source = await ui.findByRole('region', { name: 'VBA source' })
  expect(source.querySelector('pre')?.textContent).toBe(code)
  expect(source.querySelector('i')).toBeNull()
  expect(fireEvent.copy(source.querySelector('pre')!)).toBe(false)
  const ppt = await asVariant(await buildPptx([{ paragraphs: [] }]), 'pptm', { parts: { 'ppt/vbaProject.bin': fixture('') } })
  ui.rerender(<OfficeDoc document={await detectAndParse(await OfficePackage.load(ppt))} />)
  expect(ui.container.querySelector('pre')).toBeNull()
  fireEvent.click(ui.getByRole('button', { name: 'Macros' }))
  await ui.findByText(/source withheld/)
  expect(ui.container.querySelector('pre')).toBeNull()
})
