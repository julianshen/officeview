import { afterAll, describe, expect, test } from 'bun:test'
import { DocumentHost } from '../src/render'
import type { PythonPatch } from '../src/python/job'
import type { SheetClock } from '../src/sheet/clock'
import type { XlsxSheet } from '../../src/xlsx/types'
import { workbookBytes } from './python-workbook'

const hosts: DocumentHost[] = []
const fresh = () => { const h = new DocumentHost(); hosts.push(h); return h }
afterAll(() => { for (const h of hosts) for (const k of [...(h as unknown as { docs: Map<string, unknown> }).docs.keys()]) h.drop(k) })
const CLOCK: SheetClock = { day: '2026-11-23', timeZone: 'UTC' }

// A1 is Python (saved 5); B1 reads it; A3 is Python with nothing beside it in the file.
const ROWS = `<row r="1"><c r="A1"><f>_xlfn._xlws.PY(0,0)</f><v>5</v></c><c r="B1"><f>A1*2</f><v>10</v></c></row><row r="3"><c r="A3"><f>_xlfn._xlws.PY(1,0)</f><v>0</v></c></row>`
const PATCH: PythonPatch = { sheets: [0], entries: [
  { sheet: 0, ref: 'A1', result: { type: 'scalar', value: 7 } },
  { sheet: 0, ref: 'A3', result: { type: 'grid', rows: 2, cols: 2, values: [['north', 1], ['south', 2]] } },
] }
const shown = (sheet: XlsxSheet) => Object.fromEntries(sheet.rows.flatMap(row => row.cells.filter(cell => cell.value !== null).map(cell => [cell.ref, cell.value])))
const SAVED = { A1: 5, B1: 10, A3: 0 }, FRESH = { A1: 7, B1: 14, A3: 'north', B3: 1, A4: 'south', B4: 2 }

describe('a workbook opened with the results of a Python run', () => {
  test('tiles show the fresh results and the formulas that read them, recalculated', async () => {
    const bytes = await workbookBytes(ROWS, ['1', '2']), host = fresh()
    const open = await host.open('doc-py', bytes, 'visible-only', { sheetMode: 'tiles', python: PATCH })
    const snap = await host.sheetSnapshot(open.docKey, 0, CLOCK)
    expect(shown(snap.sheet)).toEqual(FRESH)
  })

  test('the same workbook opened without them shows what the file saved', async () => {
    const bytes = await workbookBytes(ROWS, ['1', '2']), host = fresh()
    const open = await host.open('doc', bytes, 'visible-only', { sheetMode: 'tiles' })
    const snap = await host.sheetSnapshot(open.docKey, 0, CLOCK)
    expect(shown(snap.sheet)).toEqual(SAVED)
  })

  test('a units open shows the same, and a sheet that grew is sized for its spill', async () => {
    const bytes = await workbookBytes(ROWS, ['1', '2']), host = fresh()
    const plain = await host.open('doc', bytes, 'visible-only')
    const fresh_ = await host.open('doc-py', bytes, 'visible-only', { python: PATCH })
    expect(fresh_.docKey).not.toBe(plain.docKey)
    const parsed = (host as unknown as { docs: Map<string, { parsed?: { sheets: XlsxSheet[] } }> }).docs.get(fresh_.docKey)!.parsed!
    expect(shown(parsed.sheets[0])).toEqual(FRESH)
    expect(fresh_.units[0].h).toBeGreaterThan(plain.units[0].h)
    // The plain entry is untouched by the other's results.
    const saved = (host as unknown as { docs: Map<string, { parsed?: { sheets: XlsxSheet[] } }> }).docs.get(plain.docKey)!.parsed!
    expect(shown(saved.sheets[0])).toEqual(SAVED)
  })

  test('a tiles open and a units open of the patched workbook share one reading', async () => {
    const bytes = await workbookBytes(ROWS, ['1', '2']), host = fresh()
    const tiles = await host.open('doc-py', bytes, 'visible-only', { sheetMode: 'tiles', python: PATCH })
    const units = await host.open('doc-py', bytes, 'visible-only', { python: PATCH })
    expect(units.docKey).toBe(tiles.docKey)
    await host.ensurePaintables(units.docKey)
    const snap = await host.sheetSnapshot(tiles.docKey, 0, CLOCK)
    expect(shown(snap.sheet)).toEqual(FRESH)
  })
})
