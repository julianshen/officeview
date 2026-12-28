import { existsSync, readFileSync, writeFileSync } from 'node:fs'
import { digest } from './excel-precision-grid'
import { captureEdges, compareEdges, pinnedEdges, validateWorker } from './vba-edge-results'
import { recalculate } from './vba-native-excel'

const dir = 'validation/vba-native/2026-12-28/'
const args = process.argv.slice(2)
const worker: unknown = args[0] === '--worker' && args[1]
  ? JSON.parse(readFileSync(args.splice(0, 2)[1], 'utf8'))
  : pinnedEdges(readFileSync(dir + 'edges-worker.json'), 'worker')

async function load() {
  if (!args.length) return pinnedEdges(readFileSync(dir + 'edges-excel.json'), 'excel')
  if (args.length !== 2 || args[0] !== '--excel' || !args[1])
    throw Error('Usage: [--worker observations.json] [--excel new.json]')
  if (existsSync(args[1])) throw Error('Choose an unused capture path')
  validateWorker(worker)
  const { bytes, version } = await recalculate('edges')
  const capture = await captureEdges(bytes, version)
  const data = Buffer.from(JSON.stringify(capture, null, 2) + '\n')
  writeFileSync(args[1], data, { flag: 'wx', mode: 0o600 })
  console.error('Worksheet capture SHA-256', digest(data))
  return capture
}

const report = await compareEdges(worker, await load())
console.log(JSON.stringify(report, null, 2))
if (report.totals.different) process.exitCode = 1
