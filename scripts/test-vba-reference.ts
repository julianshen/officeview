import { readFileSync, statSync } from 'node:fs'
import { compareProspective, compareVba, expandedSuite, prospectiveSuite, suite } from './vba-reference'

function read(path: string) {
  const stat = statSync(path)
  if (!stat.isFile() || stat.size > 8 * 1024 * 1024) throw Error('Expected a JSON file of at most 8 MiB')
  return JSON.parse(readFileSync(path, 'utf8')) as unknown
}
const args = process.argv.slice(2)
const selection = args[0] === '--prospective' ? 'prospective' : args[0] === '--expanded'
if (selection) args.shift()
if (args.length === 1 && args[0] === '--manifest') {
  console.log(JSON.stringify(selection === 'prospective' ? prospectiveSuite : selection ? expandedSuite : suite, null, 2))
} else {
  if (args[0] !== '--viewer' || !args[1] || !(args.length === 2 || args.length === 4 && args[2] === '--native'))
    throw Error('Usage: [--expanded|--prospective] --manifest | [--expanded|--prospective] --viewer observed.json [--native reference.json]')
  const viewer = read(args[1])
  const native = args.length === 4 ? read(args[3]) : undefined
  const result = selection === 'prospective' ? compareProspective(viewer, native) : compareVba(viewer, native, selection)
  console.log(JSON.stringify(result, null, 2))
  const report = 'native' in result ? result.native : result
  const difference = 'synthetic' in result && Object.values(result.synthetic).some(r => r.different)
  if (difference || report.results.some(r => r.outcome === 'different')) process.exitCode = 1
  else if (report.results.some(r => r.outcome === 'missing')) process.exitCode = 2
}
