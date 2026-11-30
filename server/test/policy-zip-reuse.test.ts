import { expect, test } from 'bun:test'
import JSZip from 'jszip'
import { crc32, deflateRawSync } from 'node:zlib'
import { OfficePackage } from '../../src/core/zip'
import { bytesRangeSource, readPartBytes, readZipInventory } from '../../src/core/zip-stream'
import { buildXlsx } from '../../src/testdata/ooxml-builders'
import { hiddenFixtures } from '../../scripts/stream-s0/hidden-fixtures'
import { projectPackageForTests, type Format } from '../src/policy'
import { oracleInputs } from '../../scripts/large-open-speed/capture-projection-oracle'
import { rejectionMessage } from './fixtures/rejection'

// Large-open-speed B6: an untouched part keeps its original compressed stream, but only when that stream provably
// holds the bytes the strip read; every other part is compressed afresh. The projection oracle hashes uncompressed
// bytes, so it cannot see whether reuse happened; these tests read the archive itself.

const limits = { maxEntries: 10_000, maxCentralDirectoryBytes: 16 << 20, maxNameBytes: 4096, maxPartExpandedBytes: 256 << 20, maxTotalExpandedBytes: 1 << 30, maxRatio: 1e9 }
const noBudget = { charge() {} }

type Projected = { out: OfficePackage; archive: Uint8Array; recompressed: string[]; changed: string[] }
async function project(bytes: Uint8Array, format: Format): Promise<Projected> {
  let archive: Uint8Array | undefined, recompressed: string[] = [], changed: string[] = []
  const { pkg: out } = await projectPackageForTests(await OfficePackage.load(bytes), format, {
    onTrees(_parts, marked) { changed = [...marked] },
    onZip(a, r) { archive = a; recompressed = [...r] },
  })
  if (!archive) throw new Error('onZip was not called')
  return { out, archive, recompressed: recompressed.sort(), changed }
}

/** Every part (not folder entry) of `archive`, read by the client's range reader with CRC-32 verification on. */
async function verifiedParts(archive: Uint8Array): Promise<Map<string, Uint8Array>> {
  const src = bytesRangeSource(archive), inventory = await readZipInventory(src, limits)
  const parts = new Map<string, Uint8Array>()
  // JSZip writes folder entries alongside the parts (as it did before B6); they hold no bytes.
  for (const entry of inventory.entries) if (!entry.name.endsWith('/')) parts.set(entry.name, await readPartBytes(src, entry, 256 << 20, { signal: new AbortController().signal, budget: noBudget, verifyCrc: true }))
  return parts
}

async function partsOf(pkg: OfficePackage): Promise<Map<string, Uint8Array>> {
  const parts = new Map<string, Uint8Array>()
  for (const path of pkg.paths()) parts.set(path, (await pkg.bytes(path))!)
  return parts
}

/** The archive's raw stored data for `path`, as JSZip read it. */
const rawOf = (pkg: OfficePackage, path: string) => (pkg.entry(path) as unknown as { _data: { compressedContent: Uint8Array } })._data.compressedContent

/** The client reader and JSZip read the archive the same, and the projection's package is that archive. */
async function expectConsistent(p: Projected) {
  const verified = await verifiedParts(p.archive), projected = await partsOf(p.out)
  expect([...verified.keys()].sort()).toEqual([...projected.keys()].sort())
  for (const [path, bytes] of projected) expect(Buffer.from(verified.get(path)!).equals(bytes), path).toBe(true)
}

async function repack(bytes: Uint8Array, o: { store?: string[]; streamFiles?: boolean } = {}): Promise<Uint8Array> {
  const src = await JSZip.loadAsync(bytes), zip = new JSZip()
  for (const path of Object.keys(src.files)) {
    const f = src.files[path]
    if (f.dir) continue
    zip.file(path, await f.async('uint8array'), { compression: o.store?.includes(path) ? 'STORE' : 'DEFLATE' })
  }
  return zip.generateAsync({ type: 'uint8array', compression: 'DEFLATE', streamFiles: o.streamFiles ?? false })
}

const plainXlsx = () => buildXlsx([{ name: 'S', rows: [{ r: 1, cells: [{ ref: 'A1', v: 1 }, { ref: 'B1', v: 2 }] }] }])

const SHEET = 'xl/worksheets/sheet1.xml', BLOB = 'xl/media/blob.bin'

test('an unmarked part is not recompressed', async () => {
  let sawChanged = false, sawReused = false
  for (const f of await hiddenFixtures()) {
    const input = await repack(f.withHidden)
    const source = await OfficePackage.load(input)
    const p = await project(input, f.kind)
    const kept = p.out.paths()
    // Only a part an edit marked is compressed afresh; every other surviving part's stored data is the upload's.
    expect(p.recompressed, f.id).toEqual(kept.filter((path) => p.changed.includes(path)).sort())
    for (const path of kept) {
      if (p.recompressed.includes(path)) continue
      expect(Buffer.from(rawOf(p.out, path)).equals(rawOf(source, path)), `${f.id}: ${path}`).toBe(true)
      sawReused = true
    }
    if (p.recompressed.length) sawChanged = true
    await expectConsistent(p)
  }
  expect(sawChanged).toBe(true)
  expect(sawReused).toBe(true)
})

test('a STORED entry and entries with a data descriptor project to the same bytes, their streams kept', async () => {
  const base = await project(await repack(await plainXlsx()), 'xlsx'), expected = await partsOf(base.out)
  const stored = await repack(await plainXlsx(), { store: [SHEET] }), described = await repack(await plainXlsx(), { streamFiles: true })
  const storedInventory = await readZipInventory(bytesRangeSource(stored), limits), describedInventory = await readZipInventory(bytesRangeSource(described), limits)
  expect(storedInventory.find(SHEET)!.method).toBe(0)
  expect(describedInventory.entries.filter((e) => !e.name.endsWith('/')).every((e) => (e.flags & 0x08) !== 0)).toBe(true)
  for (const input of [stored, described]) {
    const p = await project(input, 'xlsx'), actual = await partsOf(p.out)
    expect([...actual.keys()].sort()).toEqual([...expected.keys()].sort())
    for (const [path, bytes] of expected) expect(Buffer.from(actual.get(path)!).equals(bytes), path).toBe(true)
    expect(p.recompressed).toEqual([])
    await expectConsistent(p)
  }
  // The STORED part stays STORED: its stored data is the part itself.
  const p = await project(stored, 'xlsx')
  expect((await readZipInventory(bytesRangeSource(p.archive), limits)).find(SHEET)!.method).toBe(0)
})

// Hand-written archives: one entry's stored data and declared CRC/size are set directly.
/** `descriptor`: general-purpose bit 3 set, zero CRC and sizes in the local header, and a signed data-descriptor
 * record (CRC, compressed size, size) after the data; the central directory carries the real values. */
type RawEntry = { name: string; method: 0 | 8; data: Uint8Array; crc: number; size: number; descriptor?: boolean }
function writeZip(entries: RawEntry[]): Uint8Array {
  const chunks: Uint8Array[] = [], central: Uint8Array[] = []
  let offset = 0
  for (const e of entries) {
    const name = new TextEncoder().encode(e.name)
    const local = new Uint8Array(30 + name.length), lv = new DataView(local.buffer)
    const flags = e.descriptor ? 0x08 : 0
    lv.setUint32(0, 0x04034b50, true); lv.setUint16(4, 20, true); lv.setUint16(6, flags, true); lv.setUint16(8, e.method, true)
    if (!e.descriptor) { lv.setUint32(14, e.crc >>> 0, true); lv.setUint32(18, e.data.length, true); lv.setUint32(22, e.size, true) }
    lv.setUint16(26, name.length, true)
    local.set(name, 30)
    const descriptor = new Uint8Array(e.descriptor ? 16 : 0)
    if (e.descriptor) {
      const dv = new DataView(descriptor.buffer)
      dv.setUint32(0, 0x08074b50, true); dv.setUint32(4, e.crc >>> 0, true); dv.setUint32(8, e.data.length, true); dv.setUint32(12, e.size, true)
    }
    const cd = new Uint8Array(46 + name.length), cv = new DataView(cd.buffer)
    cv.setUint32(0, 0x02014b50, true); cv.setUint16(4, 20, true); cv.setUint16(6, 20, true); cv.setUint16(8, flags, true); cv.setUint16(10, e.method, true)
    cv.setUint32(16, e.crc >>> 0, true); cv.setUint32(20, e.data.length, true); cv.setUint32(24, e.size, true); cv.setUint16(28, name.length, true)
    cv.setUint32(42, offset, true); cd.set(name, 46)
    chunks.push(local, e.data, descriptor); central.push(cd); offset += local.length + e.data.length + descriptor.length
  }
  const cdSize = central.reduce((n, c) => n + c.length, 0)
  const eocd = new Uint8Array(22), ev = new DataView(eocd.buffer)
  ev.setUint32(0, 0x06054b50, true); ev.setUint16(8, entries.length, true); ev.setUint16(10, entries.length, true); ev.setUint32(12, cdSize, true); ev.setUint32(16, offset, true)
  const out = new Uint8Array(offset + cdSize + 22)
  let at = 0
  for (const c of [...chunks, ...central, eocd]) { out.set(c, at); at += c.length }
  return out
}

/** `plainXlsx` as a hand-written archive, every part DEFLATEd, the sheet's entry replaced by `sheet(bytes)`, plus `extra`. */
async function craft(sheet: (bytes: Uint8Array) => Omit<RawEntry, 'name'>, extra: RawEntry[] = []): Promise<Uint8Array> {
  const pkg = await OfficePackage.load(await plainXlsx()), entries: RawEntry[] = []
  for (const name of pkg.paths()) {
    const bytes = (await pkg.bytes(name))!
    entries.push(name === SHEET ? { name, ...sheet(bytes) } : { name, method: 8, data: deflateRawSync(bytes), crc: crc32(bytes), size: bytes.length })
  }
  return writeZip([...entries, ...extra])
}

const ok = (b: Uint8Array): Omit<RawEntry, 'name'> => ({ method: 8, data: deflateRawSync(b), crc: crc32(b), size: b.length })

test('a well-formed hand-written archive keeps every stream', async () => {
  const p = await project(await craft(ok), 'xlsx')
  expect(p.recompressed).toEqual([])
  await expectConsistent(p)
})

test('a hand-written STORED entry and a DEFLATE entry with a data descriptor keep their streams and bytes', async () => {
  // Written without JSZip: the sheet is DEFLATE behind a data descriptor, the workbook part is STORED. Both pass every
  // gate (the central directory's size and CRC are the bytes', STORE data is the bytes, the DEFLATE stream is complete),
  // so both are reused, and the STORED one stays STORED.
  const WORKBOOK = 'xl/workbook.xml'
  const pkg = await OfficePackage.load(await plainXlsx()), source = await partsOf(pkg), entries: RawEntry[] = []
  for (const [name, bytes] of source) {
    entries.push(name === WORKBOOK ? { name, method: 0, data: bytes, crc: crc32(bytes), size: bytes.length }
      : { name, method: 8, data: deflateRawSync(bytes), crc: crc32(bytes), size: bytes.length, descriptor: name === SHEET })
  }
  const input = writeZip(entries)
  // The client reader sees the layout as written: the descriptor flag, zeroed local header fields, the signed record.
  const inventory = await readZipInventory(bytesRangeSource(input), limits), sheet = inventory.find(SHEET)!, workbook = inventory.find(WORKBOOK)!
  expect([sheet.method, sheet.flags & 0x08, workbook.method, workbook.flags & 0x08]).toEqual([8, 0x08, 0, 0])
  const view = new DataView(input.buffer, input.byteOffset, input.byteLength), at = sheet.localHeaderOffset
  expect([view.getUint16(at + 6, true) & 0x08, view.getUint32(at + 14, true), view.getUint32(at + 18, true), view.getUint32(at + 22, true)]).toEqual([0x08, 0, 0, 0])
  const after = at + 30 + view.getUint16(at + 26, true) + view.getUint16(at + 28, true) + sheet.compressedSize
  expect([view.getUint32(after, true), view.getUint32(after + 4, true), view.getUint32(after + 8, true), view.getUint32(after + 12, true)])
    .toEqual([0x08074b50, sheet.crc32 >>> 0, sheet.compressedSize, sheet.uncompressedSize])
  const p = await project(input, 'xlsx'), actual = await partsOf(p.out), loaded = await OfficePackage.load(input)
  expect([...actual.keys()].sort()).toEqual([...source.keys()].sort())
  for (const [path, bytes] of source) expect(Buffer.from(actual.get(path)!).equals(bytes), path).toBe(true)
  expect(p.recompressed).toEqual([])
  for (const path of [SHEET, WORKBOOK]) expect(Buffer.from(rawOf(p.out, path)).equals(rawOf(loaded, path)), path).toBe(true)
  const out = await readZipInventory(bytesRangeSource(p.archive), limits)
  expect([out.find(SHEET)!.method, out.find(WORKBOOK)!.method]).toEqual([8, 0])
  await expectConsistent(p)
})

test('a part whose declared CRC-32 is wrong is compressed afresh with the right one', async () => {
  const input = await craft((b) => ({ method: 8, data: deflateRawSync(b), crc: crc32(b) ^ 1, size: b.length }))
  const p = await project(input, 'xlsx')
  expect(p.recompressed).toEqual([SHEET])
  await expectConsistent(p)
  const sheet = (await p.out.bytes(SHEET))!
  expect((await readZipInventory(bytesRangeSource(p.archive), limits)).find(SHEET)!.crc32 >>> 0).toBe(crc32(sheet))
})

test('a part whose stored data runs past the end of its DEFLATE stream is compressed afresh', async () => {
  const p = await project(await craft((b) => ({ method: 8, data: Buffer.concat([deflateRawSync(b), Buffer.from([1, 2, 3, 4])]), crc: crc32(b), size: b.length })), 'xlsx')
  expect(p.recompressed).toEqual([SHEET])
  await expectConsistent(p)
})

test('a truncated DEFLATE stream is never kept', async () => {
  // A binary part (never parsed as XML) whose stream stops mid-block; its declared size and CRC are those of the bytes
  // the stream does decode to, so only the stream itself is wrong.
  let seed = 1
  const blob = new Uint8Array(20_000).map(() => (seed = (seed * 1103515245 + 12345) >>> 0) >>> 24)
  const data = deflateRawSync(blob).subarray(0, -16)
  // What JSZip inflates from it: read once with the full size declared, which JSZip refuses only after the last chunk.
  const chunks: Uint8Array[] = []
  const probe = await OfficePackage.load(await craft(ok, [{ name: BLOB, method: 8, data, crc: crc32(blob), size: blob.length }]))
  expect(await rejectionMessage(probe.stream(BLOB, 1 << 20, (c) => { chunks.push(c.slice()) }))).toMatch(/size mismatch/)
  const partial = Buffer.concat(chunks)
  expect(partial.length).toBeGreaterThan(0)
  expect(partial.length).toBeLessThan(blob.length)
  const input = await craft(ok, [{ name: BLOB, method: 8, data, crc: crc32(partial), size: partial.length }])
  // JSZip inflates it without complaint (as before this change), so the strip saw `partial`; it goes out compressed afresh.
  const p = await project(input, 'xlsx')
  expect(Buffer.from((await p.out.bytes(BLOB))!).equals(partial)).toBe(true)
  expect(p.recompressed).toEqual([BLOB])
  await expectConsistent(p)
})

test('a part whose declared size is wrong is refused, as before', async () => {
  const input = await craft((b) => ({ method: 8, data: deflateRawSync(b), crc: crc32(b), size: b.length + 1 }))
  expect(await rejectionMessage(project(input, 'xlsx'))).toMatch(/unsupported-format/)
})

test('on every oracle input the client reader, verifying CRC-32, reads the archive as JSZip does', async () => {
  let reused = 0
  for (const input of await oracleInputs()) {
    let p: Projected
    try { p = await project(input.bytes(), input.kind) } catch { continue } // refusals are the oracle's to pin
    reused += p.out.paths().length - p.recompressed.length
    await expectConsistent(p)
  }
  expect(reused).toBeGreaterThan(0)
}, 120000)
