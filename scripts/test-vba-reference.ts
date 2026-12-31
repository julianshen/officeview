import { readFileSync, statSync } from 'node:fs'
import { compareVba, expandedSuite, suite } from './vba-reference'

function read(path: string) {
  const stat = statSync(path)
  if (!stat.isFile() || stat.size > 8 * 1024 * 1024) throw Error('Expected a JSON file of at most 8 MiB')
  return JSON.parse(readFileSync(path, 'utf8')) as unknown
}
const args = process.argv.slice(2)
const expanded = args[0] === '--expanded'
if (expanded) args.shift()
if (args.length === 1 && args[0] === '--manifest') {
  console.log(JSON.stringify(expanded ? expandedSuite : suite, null, 2))
} else {
  if (args[0] !== '--viewer' || !args[1] || !(args.length === 2 || args.length === 4 && args[2] === '--native'))
    throw Error('Usage: [--expanded] --manifest | [--expanded] --viewer observed.json [--native reference.json]')
  const report = compareVba(read(args[1]), args.length === 4 ? read(args[3]) : undefined, expanded)
  console.log(JSON.stringify(report, null, 2))
  if (report.results.some(r => r.outcome === 'different')) process.exitCode = 1
  else if (report.results.some(r => r.outcome === 'missing')) process.exitCode = 2
}
