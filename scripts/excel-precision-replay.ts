import { readFileSync } from 'node:fs'
import { dirname, join } from 'node:path'
import { fileURLToPath } from 'node:url'
import { evaluateFormulaInternal } from '../src/xlsx/formula/evaluator'
import { digest, precisionBook, precisionGrid } from './excel-precision-grid'

const folder = join(dirname(fileURLToPath(import.meta.url)), '../validation/vba-native/2026-12-27')
function read(name: string, sha: string) {
  const bytes = readFileSync(join(folder, name))
  if (digest(bytes) !== sha) throw Error('changed precision reference ' + name)
  return JSON.parse(bytes.toString('utf8'))
}

export function archivedGrid() {
  return read('grid.json', '63ee1cd0eaba56c9e196d31cd12a9ee511017a4de206a3490c9437f1b20dbe2b') as
    { excel: string; inputSha256: string; savedSha256: string; rows: number[][] }
}

export async function replayGrid(grid = archivedGrid()) {
  if (grid.inputSha256 !== digest(await precisionBook())) throw Error('changed precision workbook')
  const expected = precisionGrid()
  if (grid.rows.length !== expected.length) throw Error('grid height')
  let count = 0
  for (const [i, row] of expected.entries()) {
    if (row.length !== grid.rows[i]?.length) throw Error('grid width at row ' + (i + 1))
    // Formula results must feed the next operation untouched. Never supply
    // Excel's cached values as operands to the evaluator under test.
    const results: number[] = []
    for (const [j, formula] of row.entries()) {
      const value = evaluateFormulaInternal(formula, {
        getCellValue: (_, col, r) => {
          if (r !== i || col >= j) throw Error('unexpected grid dependency')
          return results[col]
        },
      })
      const native = grid.rows[i][j]
      if (!Number.isFinite(native) || value !== native)
        throw Error(String.fromCharCode(65 + j) + (i + 1) + ' ' + formula + ' expected ' + native + ' got ' + String(value))
      results.push(value)
      count++
    }
  }
  return count
}

export function replayControls() {
  const { results } = read('precision.json', '2ed3a658fd06f9c933da43186ddca66ca7676faaa304a7d8b1c7674201d89490') as
    { results: { cell: string; original: string; savedFormula: string; raw: string }[] }
  if (results.length !== 24 || results[23].raw !== '42') throw Error('invalid control sentinel')
  const values: number[] = []
  for (const [i, row] of results.entries()) {
    if (row.cell !== 'A' + (i + 1) || !row.raw.trim() || !Number.isFinite(Number(row.raw))) throw Error('invalid control')
    for (const formula of [row.original, row.savedFormula]) {
      const value = evaluateFormulaInternal(formula, {
        getCellValue: (_, col, r) => {
          if (col !== 0 || r >= i) throw Error('unexpected control dependency')
          return values[r]
        },
      })
      if (value !== Number(row.raw)) throw Error('precision control ' + row.cell + ' ' + formula)
      values[i] = value
    }
  }
  return values.length
}
