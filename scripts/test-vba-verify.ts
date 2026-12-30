// Explicit local verification of synthetic inputs only. Run serially to
// keep the worker startup deadline meaningful. Never launch native Office.
import { execFileSync } from 'node:child_process'
import { mkdtempSync, readFileSync, rmSync, statSync, writeFileSync } from 'node:fs'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { manifest } from './vba-reference'
import { verifyRecordings } from './vba-verification'

const args = process.argv.slice(2)
const expanded = args[0] === '--expanded'
if (expanded) args.shift()
if (args.length && (args.length !== 2 || args[0] !== '--native' || !args[1]))
  throw Error('Usage: bun run test:macros:verify [--expanded] [--native owner-results.json]')

function json(path: string): unknown {
  const stat = statSync(path)
  if (!stat.isFile() || stat.size > 8 * 1024 * 1024) throw Error('Expected JSON of at most 8 MiB')
  return JSON.parse(readFileSync(path, 'utf8'))
}
const native = args.length ? json(args[1]) : undefined
const dir = mkdtempSync(join(tmpdir(), 'officeview-verify-'))
const file = (name: string) => join(dir, name + '.json')
const paths = {
  OV_VBA_EDGE_OBSERVATIONS: file('edges'),
  OV_VBA_SUBTOTAL_OBSERVATIONS: file('subtotals'),
  OV_VBA_DASHBOARD_OBSERVATIONS: file('dashboard'),
  OV_VBA_MULTI_OBSERVATIONS: file('multi-worker'),
  OV_VBA_MULTI_VIEWER: file('multi-viewer'),
  OV_VBA_CALCULATED_OBSERVATIONS: file('calculated'),
  OV_VBA_INVOICE_VIEWER: file('invoice'),
  OV_VBA_SCALE_VIEWER: file('scale'),
  OV_VBA_ALL_ROWS_VIEWER: file('all-rows'),
  OV_VBA_OBSERVATIONS: file('viewer'),
}
function replay(name: string, ...options: string[]) {
  console.error('Checking ' + name)
  return execFileSync(process.execPath, ['scripts/' + name + '.ts', ...options],
    { encoding: 'utf8', stdio: ['ignore','pipe','inherit'], maxBuffer: 8 * 1024 * 1024 })
}

try {
  for (const suite of ['worker','viewer']) {
    console.error('Running isolated ' + suite + ' checks')
    execFileSync('node', ['scripts/test-macro-' + suite + '.mjs'], {
      env: { ...process.env, ...paths, OV_VBA_EXPANDED: expanded ? '1' : '0' }, stdio: ['ignore', 2, 2],
    })
  }
  const probes = JSON.parse(replay('vba-native'))
  const recordings = Object.values(paths).filter(path => path !== file('viewer')).map(json)
  const viewer = json(file('viewer'))
  const report = verifyRecordings(readFileSync('dist/officeview-vba.js'), viewer,
    [...recordings, { workerSha256: probes.workerSha256, browser: probes.chromium }], native, expanded)

  // The original worksheet capture covers V6 only. Never extrapolate it
  // to supplemental workflows, even when they use the same functions.
  const original = file(expanded ? 'original' : 'viewer')
  if (expanded) {
    const bundle = viewer as { cases: unknown[] }
    writeFileSync(original, JSON.stringify({ ...bundle, cases: bundle.cases.slice(0, manifest.length) }), { flag: 'wx' })
  }
  const business = JSON.parse(replay('test-vba-business', '--viewer', original))
  for (const name of ['edges','subtotals','dashboard']) replay('test-vba-' + name, '--worker', file(name))
  replay('test-vba-multi', '--worker', file('multi-worker'), '--viewer', file('multi-viewer'))
  for (const name of ['calculated','invoice']) replay('test-vba-' + name, '--viewer', file(name))
  replay('test-vba-invoice-scale', '--large', '--viewer', file('scale'))
  replay('test-vba-invoice-scale', '--all-rows', '--viewer', file('all-rows'))

  const differences = report.results.filter(r => r.outcome === 'different')
  const pending = report.results.filter(r => r.outcome === 'missing')
  console.log(JSON.stringify({
    browser: report.browser, workerSha256: report.workerSha256, manifestSha256: report.manifestSha256,
    viewerCases: report.results.length, worksheetInputs: manifest.length, worksheetControls: business.totals,
    nativeVba: { office: report.office, tracks: report.tracks, differences, pending: pending.map(r => r.id) },
  }, null, 2))
  if (differences.length) process.exitCode = 1
  else if (native !== undefined && pending.length) process.exitCode = 2
} catch (error) {
  console.error('Synthetic observations retained in ' + dir)
  throw error
}
rmSync(dir, { recursive: true, force: true })
