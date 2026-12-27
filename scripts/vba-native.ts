// Default to the checked-in native replay. Fresh capture is an explicit opt-in.
import { execFileSync } from 'node:child_process'
import { createHash } from 'node:crypto'
import { readFileSync } from 'node:fs'
import { recalculate } from './vba-native-excel'
import { report } from './vba-native-results'

const args = process.argv.slice(2)
const fresh = args[0] === '--excel'
if (fresh) args.shift()
if (args.length && (args.length !== 2 || args[0] !== '--observations'))
  throw Error('usage: bun run test:macros:native [--excel] [--observations <browser-log>]')

// An explicitly supplied worker log lets Excel and Chromium run on separate machines.
const observations = args.length ? readFileSync(args[1], 'utf8') :
  execFileSync('node', ['scripts/test-vba-native.mjs'], { encoding: 'utf8', timeout: 120_000 })
// The local browser command already builds and audits the worker. On a split
// run rebuild it here too, before we accept a log or ask Excel to open a file.
if (args.length) execFileSync('node', ['scripts/build-macro-worker.mjs'], { timeout: 120_000 })
const workerSha = createHash('sha256').update(readFileSync('dist/officeview-vba.js')).digest('hex')
const replay = await report(observations, workerSha)
const capture = fresh ? await recalculate() : undefined
const result = capture ? await report(observations, workerSha, capture) : replay
console.log(JSON.stringify(result, null, 2))

// Keep even a precision-only discrepancy visible until it has been reviewed.
const unexpected = result.results.filter(r => r.status === 'viewer-regression' ||
  r.status === 'mismatch' || r.status === 'precision-only')
if (unexpected.length) {
  console.error('Unexpected differences in ' + unexpected.map(r => r.id).join(', '))
  process.exitCode = 1
}
