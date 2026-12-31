import { existsSync, readFileSync, statSync, writeFileSync } from 'node:fs'
import { digest } from './excel-precision-grid'
import { captureBusiness } from './vba-business-grid'
import { archivedBusiness, compareBusiness, expandedSha256 } from './vba-business-results'
import { recalculate } from './vba-native-excel'

function read(path: string) {
  const stat = statSync(path)
  if (!stat.isFile() || stat.size > 8 * 1024 * 1024) throw Error('Expected JSON of at most 8 MiB')
  return readFileSync(path)
}

const args = process.argv.slice(2)
const expanded = args[0] === '--expanded'
if (expanded) {
  args.shift()
  if (args[0] !== '--viewer' || !args[1]) throw Error('Expected --expanded --viewer viewer.json')
}
const viewerPath = args[0] === '--viewer' ? args.splice(0, 2)[1] : 'validation/vba-native/2026-12-28/viewer.json'
const viewer: unknown = JSON.parse(read(viewerPath).toString('utf8'))

async function load() {
  if (!args.length && expanded)
    return archivedBusiness(read('validation/vba-native/2026-12-31/business-expanded.json'), expandedSha256)
  if (!args.length) return archivedBusiness(read('validation/vba-native/2026-12-28/business.json'))
  if (args.length === 3 && args[0] === '--replay') return archivedBusiness(read(args[1]), args[2])
  if (args.length !== 2 || args[0] !== '--excel' || !args[1])
    throw Error('Usage: [--expanded] [--viewer viewer.json] [--excel new.json | --replay saved.json sha256]')
  if (existsSync(args[1])) throw Error('Choose an unused capture path')
  // No caller-provided bytes or formulas are passed to the application.
  await compareBusiness(viewer, undefined, expanded)
  const { bytes, version } = await recalculate(expanded ? 'business-expanded' : 'business')
  const capture = await captureBusiness(bytes, version, expanded)
  const data = Buffer.from(JSON.stringify(capture) + '\n')
  writeFileSync(args[1], data, { flag: 'wx', mode: 0o600 })
  console.error('Worksheet capture SHA-256', digest(data))
  return capture
}
const report = await compareBusiness(viewer, await load(), expanded)
console.log(JSON.stringify(report, null, 2))
if (report.totals.different) process.exitCode = 1
else if (report.totals.pending) process.exitCode = 2
