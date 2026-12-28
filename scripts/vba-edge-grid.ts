// Read and pin the same bytes used to build the formulas. No caller-supplied
// strings, source modules, workbook paths, or cached outputs reach Excel.
import { readFileSync } from 'node:fs'
import { digest } from './excel-precision-grid'
import { controlBook, readControlBook, type GridCell } from './vba-control-book'

const spec = readFileSync('scripts/vba-edge-cases.json')
export const manifestSha256 = digest(spec)
if (manifestSha256 !== '998479f6cfce4d075125dc5d7918d1e77e3e24c632bace95757ca51d1bc4066a') throw Error('unreviewed edge controls')
const cases: typeof import('./vba-edge-cases.json') = JSON.parse(spec.toString())
const col = (n: number) => String.fromCharCode(64 + n)
const range = (n: number) => '$' + col(n) + '$2:$' + col(n) + '$7'
const controls: { id: string; formulas: string[]; expected: number[] }[] = []
for (const { id, keys, order } of cases.sorts) {
  const args = keys.flatMap(k => [range(Math.abs(k)), Math.sign(k)]).join(',')
  const formulas = cases.rows.slice(1).map((_, i) => 'INDEX(_xlfn.SORTBY(' + range(1) + ',' + args + '),' + (i + 1) + ')')
  controls.push({ id, formulas, expected: order })
}
for (const { id, fields, mask } of cases.filters) {
  // Unique powers of two make each subset distinguishable, including no hits.
  const include = fields.map(([field, ...values]) => '(' + values.map(v =>
    '(' + range(Number(field)) + '=' + JSON.stringify(v) + ')').join('+') + ')').join('*')
  controls.push({ id, formulas: ['SUM(_xlfn._xlws.FILTER(' + range(6) + ',' + include + ',0))'], expected: [mask] })
}
for (const { id, formula, expected } of [...cases.lookups, ...cases.rounding])
  controls.push({ id, formulas: [formula.replace(/^XLOOKUP/, '_xlfn.XLOOKUP')], expected: [expected] })
for (const { id, value: x, expected } of cases.conversions) {
  // Explicit worksheet analogue of nearest integer with ties to even.
  const formula = 'IF(MOD(ABS(' + x + '),2)=0.5,TRUNC(' + x + '),ROUND(' + x + ',0))'
  controls.push({ id, formulas: [formula], expected: [expected] })
}
export const expectations = controls.map(({ id, expected }) => ({ id, values: expected }))

function grid() {
  const cells: GridCell[] = [{ ref: 'Z1', formula: '37+5' }]
  cases.rows.forEach((row, i) => row.forEach((literal, j) => {
    if (literal !== null) cells.push({ ref: col(j + 1) + (i + 1), literal })
  }))
  controls.forEach(({ formulas }, i) => formulas.forEach((formula, j) =>
    cells.push({ ref: col(j + 8) + (i + 1), formula })))
  return cells
}

export const edgeBook = () => controlBook(grid())
export async function readEdgeBook(bytes: Uint8Array, saved: boolean) {
  const values = await readControlBook(grid(), bytes, saved)
  if (!saved) return []
  let offset = 0
  return controls.map(({ id, formulas }) => ({ id, values: formulas.map(() => {
    const v = values[offset++]
    if (typeof v !== 'number') throw Error('non-numeric cache ' + id)
    return v
  }) }))
}
