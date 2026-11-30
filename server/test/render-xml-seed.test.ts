/**
 * Large-open-speed Part D (D2): only the initial tiles-mode open of an XLSX entry projects with seeding, so its
 * saved-values parse reads no worksheet text. Every other parse of the entry reads and parses the bytes as before: a
 * units-mode open's, the deferred engine-values parse, and the saved parse a tiles open builds when it joins a
 * units-created entry (it re-projects the bytes into a fresh package, which must not be seeded).
 */
import { afterAll, afterEach, beforeEach, describe, expect, spyOn, test, type Mock } from 'bun:test'
import { DocumentHost } from '../src/render'
import { OfficePackage } from '../../src/core/zip'
import { buildXlsx } from '../../src/testdata/ooxml-builders'

const SHEET = 'xl/worksheets/sheet1.xml'
const hosts: DocumentHost[] = []
const fresh = () => { const h = new DocumentHost(); hosts.push(h); return h }
afterAll(() => { for (const h of hosts) for (const k of [...(h as unknown as { docs: Map<string, unknown> }).docs.keys()]) h.drop(k) })

const workbook = () => buildXlsx([{ name: 'S', rows: [{ r: 1, cells: [{ ref: 'A1', v: 1 }, { ref: 'B1', v: 2 }] }] }])

let text: Mock<OfficePackage['text']>
beforeEach(() => { text = spyOn(OfficePackage.prototype, 'text') })
afterEach(() => { text.mockRestore() })
/** Worksheet `text()` reads since the last call. */
const sheetReads = (() => { let seen = 0; return () => { const all = text.mock.calls.filter(([p]) => p === SHEET).length, n = all - seen; seen = all; return n } })()

describe('seeding is limited to the initial tiles open', () => {
  test('a fresh tiles open reads no worksheet text', async () => {
    const h = fresh(), bytes = await workbook(); text.mockClear(); sheetReads()
    await h.open('doc', bytes, 'visible-only', { sheetMode: 'tiles' })
    expect(sheetReads()).toBe(0)
  }, 60_000)

  test('a fresh units open reads the worksheet text', async () => {
    const h = fresh(), bytes = await workbook(); text.mockClear(); sheetReads()
    await h.open('doc', bytes, 'visible-only')
    expect(sheetReads()).toBe(1)
  }, 60_000)

  test('units then tiles under one key: the joining saved parse reads the worksheet text', async () => {
    const h = fresh(), bytes = await workbook(); text.mockClear(); sheetReads()
    await h.open('doc', bytes, 'visible-only')
    expect(sheetReads()).toBe(1)
    await h.open('doc', bytes, 'visible-only', { sheetMode: 'tiles' })
    expect(sheetReads()).toBe(1)
  }, 60_000)

  test('tiles then units under one key: the seeded saved parse reads none, the deferred engine parse reads it', async () => {
    const h = fresh(), bytes = await workbook(); text.mockClear(); sheetReads()
    await h.open('doc', bytes, 'visible-only', { sheetMode: 'tiles' })
    expect(sheetReads()).toBe(0)
    await h.open('doc', bytes, 'visible-only')
    expect(sheetReads()).toBe(1)
  }, 60_000)
})
