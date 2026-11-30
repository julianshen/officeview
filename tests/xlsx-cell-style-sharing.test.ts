/**
 * Large-open speed, Part C (C3): cells share one style object per xf only when the caller opts in with
 * `shareCellStyles`. The public default keeps each cell's own `style` and `borders`, so an edit of one cell's
 * style stays on that cell (within its sheet and across sheets).
 */
import { describe, expect, test } from 'vitest'
import { OfficePackage, parseXlsx } from '../src/index'
import type { XlsxCell, XlsxDocument } from '../src/index'
import { buildXlsx } from '../src/testdata/ooxml-builders'

async function twoSheets(options?: Parameters<typeof parseXlsx>[1]): Promise<XlsxDocument> {
  const bytes = await buildXlsx([
    { name: 'S', rows: [{ r: 1, cells: [{ ref: 'A1', v: 1 }, { ref: 'B1', v: 2 }] }] },
    { name: 'T', rows: [{ r: 1, cells: [{ ref: 'A1', v: 3 }] }] },
  ])
  return parseXlsx(await OfficePackage.load(bytes), options)
}

function cell(doc: XlsxDocument, sheet: string, ref: string): XlsxCell {
  const found = doc.sheets.find((s) => s.name === sheet)!.rows.flatMap((r) => r.cells).find((c) => c.ref === ref)
  if (!found) throw new Error(`no ${sheet}!${ref}`)
  return found
}

const peers = (doc: XlsxDocument) => [cell(doc, 'S', 'A1'), cell(doc, 'S', 'B1'), cell(doc, 'T', 'A1')]

describe('public parseXlsx keeps per-cell styles by default', () => {
  test('a style write on one cell leaves its same-xf peers alone', async () => {
    const doc = await twoSheets()
    const [a, b, t] = peers(doc)
    expect(a.styleIndex).toBe(b.styleIndex)
    expect(a.styleIndex).toBe(t.styleIndex)
    expect(peers(doc).map((c) => c.style?.bold === true)).toEqual([false, false, false])
    a.style!.bold = true
    expect(peers(doc).map((c) => c.style?.bold === true)).toEqual([true, false, false])
  })

  test('a nested borders write on one cell leaves its same-xf peers alone', async () => {
    const doc = await twoSheets()
    const [a] = peers(doc)
    expect(a.style?.borders).toBeDefined()
    a.style!.borders!.left = 'double'
    expect(peers(doc).map((c) => c.style?.borders?.left === 'double')).toEqual([true, false, false])
  })

  test('shareCellStyles: same-xf cells share one style and borders object (callers must not mutate them)', async () => {
    const doc = await twoSheets({ shareCellStyles: true })
    const [a, b, t] = peers(doc)
    expect(b.style).toBe(a.style)
    expect(t.style).toBe(a.style)
    expect(t.style?.borders).toBe(a.style?.borders)
  })
})
