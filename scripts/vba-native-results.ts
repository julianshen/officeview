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

export async function report(observations: string, currentWorkerSha: string, live?: { version: string; bytes: Uint8Array }) {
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
  const native = live ? await savedResults(live.bytes) : archived()
  const selected = live ? probes : probes.filter(p => p.archive !== undefined)
  const compared = compare(selected, native, new Map(selected.map(p => [p.id, viewer.get(p.id)!])))
  const results = probes.map(({ id, expected, formula, dateExpression }) => {
    const seen = viewer.get(id)
    if (typeof seen !== 'number' || !Number.isFinite(seen)) throw Error('invalid observation ' + id)
    const row = compared.find(c => c.id === id)
    let status: string = row?.status ?? (seen === expected ? 'pending-native' : 'viewer-regression')
    if (status === 'mismatch' && id === 'date-1900' && row?.native === 60 && seen === 61) status = 'api-difference'
    if (row && status === 'mismatch' && Number(row.native.toPrecision(15)) === seen) status = 'precision-only'
    return { id, formula, dateExpression, expected, viewer: seen, native: row?.native ?? null, status }
  })
  return { excel: live?.version ?? '16.106.1', source: live ? 'fresh' : 'archive',
    chromium, workerSha256: worker, probeSourcesSha256: digest, inputSha256: sha(await probeBook('excel')),
    savedSha256: live ? sha(live.bytes) : undefined,
    replaySha256: live ? undefined : replaySha, recordedWorkbookSha256: live ? undefined : nativeSha, results }
}
