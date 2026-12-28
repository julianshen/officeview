import { digest } from './excel-precision-grid'
import { edgeBook, expectations, manifestSha256, readEdgeBook } from './vba-edge-grid'

export async function captureEdges(bytes: Uint8Array, excel: string) {
  return { excel, manifestSha256, inputSha256: digest(await edgeBook()), savedSha256: digest(bytes),
    results: await readEdgeBook(bytes, true) }
}

const archive = {
  worker: 'c5d8a0aa8458873990308da55a892f902823c14eb4f50e68f199de23cc492e97',
  excel: '6ac149633cb47dacf094cfc4eb62cac84582ab48e57280bd60c8f7e7f37a5eed',
}
export function pinnedEdges(bytes: Uint8Array, kind: keyof typeof archive): unknown {
  if (digest(bytes) !== archive[kind]) throw Error('unexpected edge archive')
  return JSON.parse(new TextDecoder().decode(bytes))
}

function observations(raw: unknown, kind: 'browser' | 'excel') {
  if (!raw || typeof raw !== 'object') throw Error('missing edge evidence')
  const data = raw as Record<string, unknown>
  const version = data[kind], hash = data[kind === 'browser' ? 'workerSha256' : 'savedSha256']
  if (typeof version !== 'string' || !version.trim() || typeof hash !== 'string' || !/^[a-f0-9]{64}$/.test(hash) ||
      data.manifestSha256 !== manifestSha256 || !Array.isArray(data.results) || data.results.length !== expectations.length)
    throw Error('invalid ' + kind + ' evidence')
  const values = data.results.map((item: unknown, i): number[] => {
    const control = expectations[i]
    if (!item || typeof item !== 'object' || !('id' in item) || item.id !== control.id ||
        !('values' in item) || !Array.isArray(item.values) || item.values.length !== control.values.length ||
        !Array.from(item.values).every(Number.isFinite)) throw Error('invalid result ' + control.id)
    return item.values
  })
  return { version, hash, values, input: data.inputSha256 }
}

export const validateWorker = (raw: unknown) => observations(raw, 'browser')

export async function compareEdges(worker: unknown, capture: unknown) {
  const a = validateWorker(worker), b = observations(capture, 'excel')
  const inputSha256 = digest(await edgeBook())
  if (b.input !== inputSha256) throw Error('unexpected Excel workbook')
  const results = expectations.map(({ id, values }, i) => {
    const actual = a.values[i], worksheet = b.values[i]
    const exact = values.every((v, j) => Object.is(v, actual[j]) && Object.is(v, worksheet[j]))
    return { id, expected: values, worker: actual, worksheet, exact }
  })
  const different = results.filter(r => !r.exact).length
  return { manifestSha256, inputSha256, browser: a.version, workerSha256: a.hash, excel: b.version, savedSha256: b.hash,
    nativeVba: 'pending', results, totals: { exact: results.length - different, different } }
}
