// Shared builder and cache-only verifier for fixed, macro-free controls.
import JSZip from 'jszip'
import { buildXlsx, type XlsxCellSpec } from '../src/testdata/ooxml-builders'
import { OfficePackage } from '../src/core/zip'
import { parseXlsx } from '../src/xlsx/parse'

type Value = string | boolean | number
export type GridCell = { ref: string; literal: Value; formula?: never } | { ref: string; formula: string; literal?: never }

export async function controlBook(grid: GridCell[]) {
  return controlSheets({ Data: grid })
}

export async function controlSheets(grids: Record<string, GridCell[]>) {
  const strings: string[] = []
  const sheets = Object.entries(grids).map(([name, grid]) => {
    const rows = new Map<number, XlsxCellSpec[]>()
    for (const { ref, formula, literal } of grid) {
      const r = Number(ref.slice(1))
      const cell: XlsxCellSpec = formula ? { ref, formula }
        : typeof literal === 'string' ? { ref, t: 's', v: strings.push(literal) - 1 }
        : typeof literal === 'boolean' ? { ref, t: 'b', v: Number(literal) } : { ref, v: literal }
      rows.set(r, [...rows.get(r) ?? [], cell])
    }
    return { name, rows: [...rows].sort(([a], [b]) => a - b)
      .map(([r, cells]) => ({ r, cells: cells.sort((a, b) => a.ref.charCodeAt(0) - b.ref.charCodeAt(0)) })) }
  })
  const zip = await JSZip.loadAsync(await buildXlsx(sheets, strings))
  // Excel trims unmarked whitespace on load. Preserve it in controls
  // that exercise trimming, leaving earlier pinned grids byte-identical.
  if (strings.some(value => value.trim() !== value)) {
    const path = 'xl/sharedStrings.xml'
    const xml = await zip.file(path)!.async('string')
    zip.file(path, xml.replace(/<si><t>/g, '<si><t xml:space="preserve">'))
  }
  zip.forEach((_, file) => { file.date = new Date(Date.UTC(2026, 0, 1)) })
  return zip.generateAsync({ type: 'uint8array' })
}

export async function readControlBook(grid: GridCell[], bytes: Uint8Array, saved: boolean) {
  return (await readControlSheets({ Data: grid }, bytes, saved))[0]
}

export async function readControlSheets(grids: Record<string, GridCell[]>, bytes: Uint8Array, saved: boolean) {
  const doc = await parseXlsx(await OfficePackage.load(bytes), { valuePolicy: 'cached' })
  const names = Object.keys(grids)
  if (doc.macros?.length || doc.sheets.length !== names.length || doc.semantics?.dateSystem !== '1900')
    throw Error('unexpected workbook')
  return doc.sheets.map((sheet, i) => {
    if (sheet.name !== names[i]) throw Error('unexpected sheet')
    const grid = grids[sheet.name]
    const all = sheet.rows.flatMap(row => row.cells)
    const cells = new Map(all.map(cell => [cell.ref, cell]))
    if (all.length !== cells.size) throw Error('duplicate cell')
    const values: Value[] = []
    for (const { ref, literal, formula } of grid) {
      const cell = cells.get(ref)
      if (!cell || cell.sharedFormula || cell.valueIsError || cell.formula !== formula)
        throw Error('invalid ' + ref + ' expected ' + formula + ' got ' + cell?.formula + ' value ' + cell?.value)
      cells.delete(ref)
      if (formula === undefined) {
        if (literal !== cell.value) throw Error('input changed ' + ref)
      } else if (!saved) {
        if (cell.hasCachedValue || cell.value != null) throw Error('seeded output ' + ref)
      } else {
        const v = cell.value
        if (!cell.hasCachedValue || v == null || (typeof v === 'number' && !Number.isFinite(v))) throw Error('missing cache ' + ref)
        if (ref === 'Z1') {
          if (v !== 42) throw Error('wrong sentinel')
        } else values.push(v)
      }
    }
    if (cells.size) throw Error('unexpected cells')
    return values
  })
}
