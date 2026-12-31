/**
 * Records what desktop Excel's own VBA does for the benchmark inputs.
 *
 *   bun scripts/test-vba-excel.ts --out capture.jsonl [--only B1-code-a,F1-9] [--restart]
 *
 * Appends one JSON line per input, so an interrupted run resumes where it stopped. With --restart, an Excel that
 * stops answering during an input is force-quit and started again; use it only when Excel holds no work of yours.
 */
import { execFileSync } from 'node:child_process'
import { appendFileSync, existsSync, readFileSync, readdirSync, rmSync } from 'node:fs'
import { join } from 'node:path'
import { BUSINESS_CASES } from '../tests/helpers/vba-business-cases'
import { VBA_CASES } from '../tests/helpers/vba-cases'
import { excelReady, runCase } from './vba-excel-run'

const args = process.argv.slice(2)
const option = (name: string) => { const i = args.indexOf(name); return i < 0 ? undefined : args[i + 1] }
const out = option('--out'), only = option('--only')?.split(',')
if (!out) throw Error('Give --out <file.jsonl>')
const restart = args.includes('--restart')
const done = new Set(existsSync(out) ? readFileSync(out, 'utf8').split('\n').filter(Boolean).map(l => JSON.parse(l).id as string) : [])
const all = [...VBA_CASES, ...BUSINESS_CASES].filter(c => !done.has(c.id) && (!only || only.includes(c.id)))
// Functions declared As Currency can stop Excel for Mac; they run last so one stall does not hold up the rest.
const risky = (source: string) => /Function[^\r]*\)\s+As\s+Currency/i.test(source)
all.sort((a, b) => Number(risky(a.source)) - Number(risky(b.source)))

function restartExcel() {
  const pid = execFileSync('pgrep', ['-f', 'Microsoft Excel.app/Contents/MacOS/Microsoft Excel'], { encoding: 'utf8' }).trim().split('\n')[0]
  if (pid) process.kill(Number(pid), 'SIGKILL')
  execFileSync('sleep', ['2'])
  for (const name of readdirSync('.')) if (name.startsWith('.vba-native-')) rmSync(join('.', name), { recursive: true, force: true })
  execFileSync('open', ['-g', '-a', 'Microsoft Excel'])
  for (let i = 0; i < 30; i++) {
    execFileSync('sleep', ['1'])
    try { excelReady(); return } catch { /* still starting */ }
  }
  throw Error('Excel did not come back')
}

excelReady()
for (const item of all) {
  let line: object
  try {
    line = await runCase(item)
  } catch (error) {
    const message = String(error).split('\n').filter(l => /execution error|timed out|ETIMEDOUT|Error:/.test(l)).slice(0, 3).join(' | ').slice(0, 600)
    line = { id: item.id, failed: message || String(error).slice(0, 300) }
    if (!restart) { appendFileSync(out, JSON.stringify(line) + '\n'); throw error }
    restartExcel()
  }
  appendFileSync(out, JSON.stringify(line) + '\n')
  console.log(item.id, 'failed' in line ? 'FAILED' : 'ok')
}
