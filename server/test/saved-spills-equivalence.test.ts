import { expect, test } from 'bun:test'
import { OfficePackage } from '../../src/core/zip'
import { parseXlsx } from '../../src/xlsx/parse'
import { savedSpillFollowers, type SavedSpillFollower } from '../../src/xlsx/formula/saved-spills'
import type { XlsxCell, XlsxDocument } from '../../src/xlsx/types'
import { parseOracleInputs } from '../../scripts/large-open-speed/capture-parse-oracle'
import { DYNAMIC_METADATA, dataRows, structureBytes } from '../../tests/helpers/xlsx-structure-fixtures'
import { buildZip, type BuildEntry } from '../../tests/helpers/zip-builder'

// Large-open-speed C1: `initializeSavedSpills` must record exactly the followers it did before it stopped
// sorting sheets without a multi-cell dynamic-array anchor. `frozenFollowers` is the algorithm at 5f66c930
// (the Task 1 head), verbatim except that it returns the list instead of storing it.
function frozenLowerBound<T>(items:readonly T[],value:number,key:(item:T)=>number):number{
  let lo=0,hi=items.length
  while(lo<hi){const mid=(lo+hi)>>>1;if(key(items[mid])<value)lo=mid+1;else hi=mid}
  return lo
}
function frozenAddress(ref:string):{row:number;col:number}|undefined{
  const m=/^([A-Z]+)([1-9]\d*)$/.exec(ref);if(!m)return undefined
  let col=0;for(const char of m[1])col=col*26+char.charCodeAt(0)-64
  const row=Number(m[2]);return col<=16384&&row<=1048576?{row:row-1,col:col-1}:undefined
}
function frozenFollowers(doc:XlsxDocument):SavedSpillFollower[]{
  const result:SavedSpillFollower[]=[],seen=new Map<XlsxCell,SavedSpillFollower|null>()
  for(const sheet of doc.sheets){
    const rows=[...sheet.rows].sort((a,b)=>a.index-b.index)
    const sortedCells=new Map(rows.map(row=>[row,[...row.cells].sort((a,b)=>a.col-b.col)]))
    for(const row of sheet.rows)for(const anchor of row.cells){
      if(!anchor.dynamicArray||!anchor.arrayRef)continue
      const refs=anchor.arrayRef.split(':');if(refs.length>2)continue
      const first=frozenAddress(refs[0]),last=frozenAddress(refs[1]??refs[0]);if(!first||!last||first.col!==anchor.col||first.row!==anchor.row||last.col<first.col||last.row<first.row)continue
      if(first.row===last.row&&first.col===last.col)continue
      for(let ri=frozenLowerBound(rows,first.row,row=>row.index);ri<rows.length&&rows[ri].index<=last.row;ri++){
        const row=rows[ri],cells=sortedCells.get(row)!
        for(let ci=frozenLowerBound(cells,first.col,cell=>cell.col);ci<cells.length&&cells[ci].col<=last.col;ci++){
          const cell=cells[ci]
          if(cell===anchor||cell.col<first.col||cell.col>last.col||cell.formula!==undefined||cell.sharedFormula!==undefined||cell.hasCachedValue!==true)continue
          const {ref:_ref,col:_col,row:_row,...written}=cell
          if(seen.has(cell)){seen.set(cell,null);continue}
          seen.set(cell,{sheet,cell,anchor,written})
        }
      }
    }
  }
  for(const record of seen.values())if(record)result.push(record)
  return result
}

const SS = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'
const RELS = 'http://schemas.openxmlformats.org/package/2006/relationships'
const DOC_REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
/** A workbook of `sheets` (name, sheetData), with xl/metadata.xml so `cm="1"` marks a dynamic array. */
function workbookBytes(sheets: Array<[string, string]>): Uint8Array {
  const entries: BuildEntry[] = [
    { name: '[Content_Types].xml', data: `<?xml version="1.0" encoding="UTF-8"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/></Types>` },
    { name: '_rels/.rels', data: `<?xml version="1.0"?><Relationships xmlns="${RELS}"><Relationship Id="rId1" Type="${DOC_REL}/officeDocument" Target="xl/workbook.xml"/></Relationships>` },
    { name: 'xl/workbook.xml', data: `<?xml version="1.0"?><workbook xmlns="${SS}" xmlns:r="${DOC_REL}"><sheets>${sheets.map(([name], i) => `<sheet name="${name}" sheetId="${i + 1}" r:id="rS${i + 1}"/>`).join('')}</sheets></workbook>` },
    { name: 'xl/_rels/workbook.xml.rels', data: `<?xml version="1.0"?><Relationships xmlns="${RELS}">${sheets.map((_, i) => `<Relationship Id="rS${i + 1}" Type="${DOC_REL}/worksheet" Target="worksheets/sheet${i + 1}.xml"/>`).join('')}<Relationship Id="rSt" Type="${DOC_REL}/styles" Target="styles.xml"/><Relationship Id="rMd" Type="${DOC_REL}/sheetMetadata" Target="metadata.xml"/></Relationships>` },
    { name: 'xl/styles.xml', data: `<?xml version="1.0"?><styleSheet xmlns="${SS}"><cellXfs count="1"><xf numFmtId="0"/></cellXfs></styleSheet>` },
    { name: 'xl/metadata.xml', data: DYNAMIC_METADATA },
    ...sheets.map(([, sheetData], i) => ({ name: `xl/worksheets/sheet${i + 1}.xml`, data: `<?xml version="1.0"?><worksheet xmlns="${SS}"><sheetData>${sheetData}</sheetData></worksheet>` })),
  ]
  return buildZip(entries).bytes
}
const dyn = (ref: string, range: string, value = 1, formula = 'SEQUENCE(4)') => `<c r="${ref}" cm="1"><f t="array" ref="${range}">_xlfn.${formula}</f><v>${value}</v></c>`
const val = (ref: string, value: number) => `<c r="${ref}"><v>${value}</v></c>`
const row = (r: number, cells: string) => `<row r="${r}">${cells}</row>`

/** F5's `SEQUENCE(11)` anchor (row 40, col 3 zero-based: D41) over D41:D51, with D45:D47 holding 7, as XLSX bytes. */
function f5Sequence(): Uint8Array {
  const rows: string[] = []
  for (let r = 1; r <= 60; r++) {
    const d = r === 41 ? dyn('D41', 'D41:D51', 2, 'SEQUENCE(11)') : r >= 42 && r <= 51 ? val(`D${r}`, r >= 45 && r <= 47 ? 7 : r - 39) : ''
    rows.push(row(r, `${val(`A${r}`, r)}${d}`))
  }
  return workbookBytes([['F5', rows.join('')]])
}

interface Case { id: string; bytes: () => Promise<Uint8Array> | Uint8Array; expect?: { followers: string[]; anchorFormula?: string } }
const handBuilt: Case[] = [
  {
    // Rows and cells listed out of order; the range B2:C5 covers them all.
    id: 'rows out of order',
    bytes: () => workbookBytes([['S', row(5, val('C5', 5) + val('B5', 4)) + row(3, val('C3', 3) + val('B3', 2)) + row(2, dyn('B2', 'B2:C5') + val('C2', 1)) + row(4, val('B4', 6)) + row(9, val('B9', 9))]]),
    expect: { followers: ['S!C2', 'S!B3', 'S!C3', 'S!B4', 'S!B5', 'S!C5'] },
  },
  {
    id: 'anchor only in sheet 2',
    bytes: () => workbookBytes([['One', row(1, val('A1', 1)) + row(2, val('A2', 2))], ['Two', row(3, val('A3', 3)) + row(1, dyn('A1', 'A1:A3')) + row(2, val('A2', 2))]]),
    expect: { followers: ['Two!A2', 'Two!A3'] },
  },
  {
    id: 'single-cell anchors only',
    bytes: () => workbookBytes([['S', row(1, dyn('A1', 'A1') + dyn('B1', 'B1:B1') + val('C1', 1)) + row(2, val('A2', 2) + val('B2', 2))]]),
    expect: { followers: [] },
  },
  {
    // A1:B3 and B1:B3 both cover B2 and B3, so neither leases them; B1 is an anchor and has a formula.
    id: 'overlapping anchors',
    bytes: () => workbookBytes([['S', row(1, dyn('A1', 'A1:B3') + dyn('B1', 'B1:B3')) + row(2, val('A2', 2) + val('B2', 2)) + row(3, val('A3', 3) + val('B3', 3))]]),
    expect: { followers: ['S!A2', 'S!A3'] },
  },
  {
    // A3 has its own formula and A4 no cached value; both are skipped.
    id: 'own formula or no cached value',
    bytes: () => workbookBytes([['S', row(1, dyn('A1', 'A1:A5')) + row(2, val('A2', 2)) + row(3, '<c r="A3"><f>1+2</f><v>3</v></c>') + row(4, '<c r="A4"/>') + row(5, val('A5', 5))]]),
    expect: { followers: ['S!A2', 'S!A5'] },
  },
  {
    // Every anchor that fails a check before the range walk comes first; the last one qualifies.
    id: 'rejected anchors before a qualifying one',
    bytes: () => workbookBytes([['S', row(1, dyn('A1', 'B1:B3') + dyn('C1', 'C3:C1') + dyn('D1', 'D1:D2:D3') + dyn('E1', 'Q:Q') + '<c r="F1"><f t="array" ref="F1:F3">{1;2;3}</f><v>1</v></c>' + dyn('G1', 'G1:G3'))
      + row(2, val('A2', 1) + val('B2', 1) + val('C2', 1) + val('D2', 1) + val('E2', 1) + val('F2', 1) + val('G2', 1)) + row(3, val('B3', 1) + val('C3', 1) + val('F3', 1) + val('G3', 1))]]),
    expect: { followers: ['S!G2', 'S!G3'] },
  },
  {
    id: 'sheets with and without anchors interleaved',
    bytes: () => workbookBytes([['A', row(2, val('A2', 2)) + row(1, dyn('A1', 'A1:A2'))], ['B', row(1, val('A1', 1))], ['C', row(1, dyn('B1', 'B1:C1') + val('C1', 1))]]),
    expect: { followers: ['A!A2', 'C!C1'] },
  },
  { id: 'F5 SEQUENCE(11) at D41', bytes: f5Sequence, expect: { followers: ['D42', 'D43', 'D44', 'D45', 'D46', 'D47', 'D48', 'D49', 'D50', 'D51'].map(r => `F5!${r}`), anchorFormula: '_xlfn.SEQUENCE(11)' } },
  {
    id: 'structure fixture: saved spill D20:D23 and fixed array',
    bytes: () => structureBytes({
      dynamic: true,
      sheetData: dataRows(30, r => r === 19 ? '<c r="D20" cm="1"><f t="array" ref="D20:D23">_xlfn.SEQUENCE(4)</f><v>1</v></c>'
        : r >= 20 && r <= 22 ? `<c r="D${r + 1}"><v>${r - 18}</v></c>`
          : r === 24 ? '<c r="F25"><f t="array" ref="F25:G25">{1,2}</f><v>1</v></c><c r="G25"><v>2</v></c>' : ''),
    }),
    expect: { followers: ['S!D21', 'S!D22', 'S!D23'] },
  },
  {
    id: 'structure fixture: engine spill without cached value',
    bytes: () => structureBytes({ dynamic: true, sheetData: dataRows(30, r => r === 19 ? '<c r="D20" cm="1"><f t="array" ref="D20:D23">_xlfn.SEQUENCE(6)</f></c>' : '') }),
    expect: { followers: [] },
  },
]

type Shape = { sheet: string; ref: string; anchor: string; anchorFormula: string | undefined; written: unknown }
const shape = (list: readonly SavedSpillFollower[]): Shape[] => list.map(f => ({ sheet: f.sheet.name, ref: f.cell.ref, anchor: f.anchor.ref, anchorFormula: f.anchor.formula, written: f.written }))
async function parse(bytes: Uint8Array, valuePolicy?: 'cached'): Promise<XlsxDocument | string> {
  let pkg: OfficePackage
  try { pkg = await OfficePackage.load(bytes) } catch (error) { return `zip load: ${String(error)}` }
  try { return await parseXlsx(pkg, valuePolicy ? { valuePolicy } : {}) } catch (error) { return `parse: ${String(error)}` }
}
/** Followers of a fresh parse (cached and default policy) against `frozenFollowers` of an independent cached parse. */
async function compare(id: string, bytes: Uint8Array): Promise<Shape[] | undefined> {
  const reference = await parse(bytes, 'cached')
  const cached = await parse(bytes, 'cached'), engine = await parse(bytes)
  if (typeof reference === 'string') {
    expect(cached, `${id}: cached refusal`).toBe(reference)
    expect(typeof engine, `${id}: engine refusal`).toBe('string')
    return undefined
  }
  if (typeof cached === 'string' || typeof engine === 'string') throw new Error(`${id}: one parse refused and the other did not`)
  const want = shape(frozenFollowers(reference))
  expect(shape(savedSpillFollowers(cached)), `${id}: cached`).toEqual(want)
  expect(shape(savedSpillFollowers(engine)), `${id}: engine`).toEqual(want)
  for (const doc of [cached, engine]) for (const f of savedSpillFollowers(doc)) {
    expect(f.sheet.rows.some(r => r.cells.includes(f.cell)), `${id}: ${f.cell.ref} is the parsed cell`).toBe(true)
  }
  return want
}

test('savedSpillFollowers equals the frozen algorithm on every oracle input and hand-built doc', async () => {
  const inputs = await parseOracleInputs()
  expect(inputs.length).toBeGreaterThan(0)
  const withFollowers: string[] = []
  for (const input of inputs) {
    const want = await compare(input.id, await input.bytes())
    if (want?.length) withFollowers.push(`${input.id} (${want.length})`)
  }
  for (const c of handBuilt) {
    const want = await compare(c.id, await c.bytes())
    expect(want, `${c.id}: parses`).toBeDefined()
    if (c.expect) expect(want!.map(f => `${f.sheet}!${f.ref}`), `${c.id}: frozen followers`).toEqual(c.expect.followers)
    if (c.expect?.anchorFormula !== undefined) for (const f of want!) expect(f.anchorFormula, `${c.id}: ${f.ref} anchor formula`).toBe(c.expect.anchorFormula)
  }
  console.log(`[saved-spills-equivalence] ${inputs.length} oracle inputs, followers in: ${withFollowers.join(', ') || 'none'}; ${handBuilt.length} hand-built`)
}, 600_000)
