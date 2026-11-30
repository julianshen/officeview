/**
 * Large-open speed, Part C (C3): the server's tiles open is the audited consumer of `shareCellStyles`, so its
 * saved-values parse gives same-xf cells one style object. This keeps the retained-heap saving from regressing
 * silently, on both paths that build the parse (a fresh tiles open, and a tiles open joining a units-created entry).
 */
import { afterAll, describe, expect, test } from 'bun:test'
import { DocumentHost } from '../src/render'
import type { XlsxCell, XlsxDocument } from '../../src/xlsx/types'
import { buildXlsx } from '../../src/testdata/ooxml-builders'

const hosts: DocumentHost[] = []
const fresh = () => { const h = new DocumentHost(); hosts.push(h); return h }
afterAll(() => { for (const h of hosts) for (const k of [...(h as unknown as { docs: Map<string, unknown> }).docs.keys()]) h.drop(k) })

const savedParseOf = (h: DocumentHost, key: string) => (h as unknown as { docs: Map<string, { savedParse?: XlsxDocument }> }).docs.get(key)!.savedParse!

const workbook = () => buildXlsx([
  { name: 'S', rows: [{ r: 1, cells: [{ ref: 'A1', v: 1 }, { ref: 'B1', v: 2 }] }] },
  { name: 'T', rows: [{ r: 1, cells: [{ ref: 'A1', v: 3 }] }] },
])

function cells(doc: XlsxDocument): XlsxCell[] {
  return [['S', 'A1'], ['S', 'B1'], ['T', 'A1']].map(([sheet, ref]) => doc.sheets.find((s) => s.name === sheet)!.rows.flatMap((r) => r.cells).find((c) => c.ref === ref)!)
}

describe('the tiles open parse shares one style object per xf', () => {
  test('a fresh tiles open', async () => {
    const h = fresh()
    const o = await h.open('doc', await workbook(), 'visible-only', { sheetMode: 'tiles' })
    const [a, b, t] = cells(savedParseOf(h, o.docKey))
    expect(a!.style).toBeDefined()
    expect(b!.style).toBe(a!.style)
    expect(t!.style).toBe(a!.style)
  }, 60_000)

  test('a tiles open joining a units-created entry', async () => {
    const h = fresh()
    const bytes = await workbook()
    await h.open('doc', bytes, 'visible-only')
    const o = await h.open('doc', bytes, 'visible-only', { sheetMode: 'tiles' })
    const [a, b, t] = cells(savedParseOf(h, o.docKey))
    expect(a!.style).toBeDefined()
    expect(b!.style).toBe(a!.style)
    expect(t!.style).toBe(a!.style)
  }, 60_000)
})
