import { fileURLToPath } from 'node:url'
import { dirname, join } from 'node:path'
import { createHash } from 'node:crypto'
import { readFileSync } from 'node:fs'
import { OfficePackage } from '../src/core/zip'
import { parseXlsx } from '../src/xlsx/parse'
import { probes, probeBook } from './vba-native-probes'
import { compare } from './vba-native-compare'

const replaySha = 'a5b309c663de9a3ab77a902b707cadd34b9ef3641b364bdc54d3a8a9a0224f96'
const sha = (bytes: Uint8Array) => createHash('sha256').update(bytes).digest('hex')
const nativeSha = '7abf55e42f389c75eafe66f81c6fcc12d8e00f7d336595b39fe479cb5ba2fbf8'

export function archived() {
  const file = join(dirname(fileURLToPath(import.meta.url)), '../validation/excel-formulas/2026-10-10/native-replay.json')
  const bytes = readFileSync(file)
  if (sha(bytes) !== replaySha) throw Error('Excel replay digest changed')
  const { baselineNativeSha, baseline } = JSON.parse(bytes.toString('utf8')) as {
    baselineNativeSha: string; baseline: { id: number; formula: string; native: unknown[][] }[]
  }
  if (baselineNativeSha !== nativeSha) throw Error('unexpected Excel reference')
  const rows = new Map(baseline.map(item => [item.id, item]))
  if (rows.size !== baseline.length) throw Error('duplicate reference')
  // TRANSPOSE fixes the order of the first three rows, SORT pins the fourth.
  const first = rows.get(75)
  if (first?.formula !== 'TRANSPOSE(Data!A1:B3)' || JSON.stringify(first.native) !== '[[1,2,2],[10,20,30]]')
    throw Error('unexpected reference order')
  const sorted = rows.get(77)
  if (sorted?.formula !== 'SORT(Data!A1:B4,1,-1)' ||
      JSON.stringify(sorted.native) !== '[[3,40],[2,20],[2,30],[1,10]]') throw Error('unexpected reference inputs')
  const results = new Map<string, number>()
  for (const { id, archive, formula } of probes) {
    if (archive === undefined) continue
    const row = rows.get(archive)
    if (!row || row.formula.replace(/Data!/g, '') !== formula ||
        row.native.length !== 1 || row.native[0].length !== 1 || typeof row.native[0][0] !== 'number')
      throw Error('unexpected reference for ' + id)
    results.set(id, row.native[0][0])
  }
  return results
}

async function data(bytes: Uint8Array) {
  // Read the stored values only. Never let OfficeView fill in a missing Excel result.
  const doc = await parseXlsx(await OfficePackage.load(bytes), { valuePolicy: 'cached' })
  if (doc.macros?.length || doc.sheets.length !== 1 || doc.sheets[0].name !== 'Data' || doc.semantics?.dateSystem !== '1900')
    throw Error('unexpected workbook')
  const cells = doc.sheets[0].rows.flatMap(r => r.cells)
  const byRef = new Map(cells.map(cell => [cell.ref, cell]))
  if (cells.length !== byRef.size) throw Error('duplicate cells')
  return byRef
}

export async function savedResults(saved: Uint8Array) {
  const expected = await data(await probeBook('excel')), actual = await data(saved)
  if (expected.size !== actual.size) throw Error('changed worksheet')
  for (const [ref, source] of expected) {
    const cell = actual.get(ref)
    if (!cell || cell.formula !== source.formula) throw Error('changed formula or missing cell ' + ref)
    if (source.formula === undefined) {
      if (cell.value !== source.value || cell.valueIsError) throw Error('changed input ' + ref)
    } else if (source.value !== null || cell.valueIsError || typeof cell.value !== 'number' || !Number.isFinite(cell.value)) {
      throw Error('missing or invalid Excel cache ' + ref)
    }
  }
  if (actual.get('Z1')?.value !== 42) throw Error('invalid recalculation sentinel')
  return new Map(probes.map(({ id }, i) => [id, actual.get('J' + (i + 1))!.value as number]))
}

export async function report(observations: string, currentWorkerSha: string, capture?: () => Promise<{ version: string; bytes: Uint8Array }>) {
  const lines = observations.split('\n').filter(line => line.startsWith('V1 '))
  if (lines.length !== 1) throw Error('expected one browser run')
  const { chromium, worker, probes: inputSha, values: pairs } = JSON.parse(lines[0].slice(3)) as {
    chromium: string; worker: string; probes: string; values: [string, number][]
  }
  const digest = sha(Buffer.concat(['vba-native-probes.ts', 'vba-native-cases.json', '../tests/helpers/vba-native-host.ts']
    .map(file => readFileSync(join(dirname(fileURLToPath(import.meta.url)), file)))))
  if (inputSha !== digest || !/^[a-f0-9]{64}$/.test(worker) || !chromium) throw Error('invalid or outdated browser evidence')
  if (worker !== currentWorkerSha) throw Error('browser observations came from a different worker build')
  const viewer = new Map(pairs)
  if (viewer.size !== pairs.length || viewer.size !== probes.length) throw Error('duplicate or missing observation')
  const inputSha256 = sha(await probeBook('excel'))
  // Fresh probes may differ from the archive. Validate the browser run before
  // launching Excel, without requiring a matching historical workbook.
  if (probes.some(p => !Number.isFinite(viewer.get(p.id)))) throw Error('invalid browser result')
  const live = await capture?.()
  const native = live ? await savedResults(live.bytes) : decemberCapture(inputSha256)
  const results = compare(probes, native, viewer).map((row, i) => {
    const { id, expected, formula, dateExpression } = probes[i]
    let status: string = row.status
    if (status === 'mismatch' && id === 'date-1900' && row.native === 60 && row.viewer === 61) status = 'api-difference'
    if (status === 'mismatch' && Number(row.native.toPrecision(15)) === row.viewer) status = 'precision-only'
    return { id, formula, dateExpression, expected, viewer: row.viewer, native: row.native, status }
  })
  return { excel: live?.version ?? '16.118.1', source: live ? 'fresh' : 'archive',
    chromium, workerSha256: worker, probeSourcesSha256: digest, inputSha256,
    savedSha256: live ? sha(live.bytes) : undefined,
    replaySha256: live ? undefined : decemberSha, recordedWorkbookSha256: live ? undefined : decemberBook, results }
}

// Use the native column only. V1's viewer results and expectations are historical.
const decemberSha = '0c14e9eb0a821a64c72204e59b9a5ed3f65333ff05a56c343c41f018cca3a3ea'
const decemberBook = 'bc2367488a2c0d17d2be64a868832d56ac06b44ba7159571c472004f565c1338'
function decemberCapture(input: string) {
  const bytes = readFileSync(join(dirname(fileURLToPath(import.meta.url)), '../validation/vba-native/2026-12-27/fresh.json'))
  if (sha(bytes) !== decemberSha) throw Error('December capture digest changed')
  const capture = JSON.parse(bytes.toString('utf8')) as typeof import('../validation/vba-native/2026-12-27/fresh.json')
  if (capture.inputSha256 !== input || capture.savedSha256 !== decemberBook ||
      capture.source !== 'fresh' || capture.excel !== '16.118.1') throw Error('unexpected Excel capture')
  const native = new Map<string, number>()
  for (const [i, row] of capture.results.entries()) {
    const probe = probes[i]
    if (!probe || probe.id !== row.id || probe.formula !== row.formula || probe.dateExpression !== row.dateExpression)
      throw Error('unexpected Excel probe ' + row.id)
    native.set(row.id, row.native)
  }
  return native
}

// Acknowledge only the exact, independently observed J24 pair. Preserve the
// precision-only status in output and reject any new discrepancy.
export function unexpectedResult(row: Awaited<ReturnType<typeof report>>['results'][number]) {
  if (row.status === 'precision-only') return !(row.id === 'round-half-away-binary-tie' &&
    row.native === 3.6900000000000004 && row.viewer === 3.69)
  return row.status !== 'match' && row.status !== 'api-difference'
}
