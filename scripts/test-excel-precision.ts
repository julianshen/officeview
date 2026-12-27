// Offline by default. Only the fixed macro-free precision grid can enter Excel.
import { extractPrecision } from './excel-precision-grid'
import { archivedGrid, replayControls, replayGrid } from './excel-precision-replay'
import { recalculate } from './vba-native-excel'

const args = process.argv.slice(2)
if (args.length > 1 || (args.length === 1 && args[0] !== '--excel'))
  throw Error('usage: bun run test:excel:precision [--excel]')
const controls = replayControls()
const baseline = archivedGrid()
const formulas = await replayGrid(baseline)
const saved = args.length ? await recalculate('precision') : undefined
const grid = saved ? await extractPrecision(saved.bytes, saved.version) : baseline
// A fresh run must independently match the same generated operands and
// outputs. Emit the sanitized capture for inspection, never the Office file.
if (saved) {
  console.log(JSON.stringify(grid))
  await replayGrid(grid)
}
console.log(JSON.stringify({ source: saved ? 'fresh' : 'archive', excel: grid.excel, formulas, controls,
  inputSha256: grid.inputSha256, savedSha256: grid.savedSha256 }))
