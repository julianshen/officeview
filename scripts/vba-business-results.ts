import { digest } from './excel-precision-grid'
import { businessBook, businessControls, type captureBusiness } from './vba-business-grid'
import { compareVba, expandedSuite, suite } from './vba-reference'

type Capture = Awaited<ReturnType<typeof captureBusiness>>
type Value = Capture['values'][number] | null
type Viewer = { cases: { id: string; sheets: { name: string; values: Record<string, Value> }[] }[] }

const recordedSha256 = '7927607282550a06f7778b5f9e6a2985d0589cfb007e34ab580ea9ac15a78eb6'
export const expandedSha256 = 'cff309e586ac0f1512d7650683496349489ace3ab0f9671ef7f4025321828825'

export function archivedBusiness(bytes: Uint8Array, expectedSha256 = recordedSha256) {
  if (digest(bytes) !== expectedSha256) throw Error('worksheet capture changed')
  return JSON.parse(new TextDecoder().decode(bytes)) as Capture
}

// Only the observed day count spanning the fictitious leap day is exempt.
// Excel also returned 28 for the month-end example, so that must match.
function outcome(id: string, address: string, excel: Value, viewer: Value) {
  if (Object.is(excel, viewer)) return 'exact'
  if (id === 'F10-century-span' && address === 'G2' && excel === 60 && viewer === 59) return 'date-system'
  return 'different'
}

export async function compareBusiness(viewer: unknown, capture?: Capture, expanded = false) {
  // V6 validates the complete observed surface, bytes identity and write set.
  // It deliberately gets no VBA references from this worksheet comparison.
  const { tracks, workerSha256, browser } = compareVba(viewer, undefined, expanded)
  const inventory = expanded ? expandedSuite : suite
  const rows = new Map((viewer as Viewer).cases.map(c => [c.id, c.sheets]))
  const controls = businessControls(expanded)
  const inputSha256 = digest(await businessBook(expanded))
  if (capture && (capture.source !== 'Excel worksheet controls' || !capture.excel?.trim() ||
    capture.inputSha256 !== inputSha256 || capture.manifestSha256 !== inventory.manifestSha256 ||
    !/^[a-f0-9]{64}$/.test(capture.savedSha256) || !Array.isArray(capture.values) ||
    capture.values.length !== controls.length)) throw Error('unexpected worksheet capture')

  const totals = { exact: 0, 'date-system': 0, different: 0, pending: 0 }
  const results = controls.map(({ id, sheet, address, ref, formula }, index) => {
    const observed = rows.get(id)?.find(s => s.name === sheet)?.values[address]
    if (observed === undefined) throw Error('missing viewer result ' + id + ' ' + address)
    const excel = capture ? capture.values[index] : null
    if (capture && !(typeof excel === 'string' || typeof excel === 'boolean' || Number.isFinite(excel)))
      throw Error('invalid worksheet value ' + ref)
    const status = !capture ? 'pending' : outcome(id, address, excel, observed)
    totals[status]++
    return { id, sheet, address, ref, formula, observed, excel, status }
  })
  return { source: 'Excel worksheet controls', excel: capture?.excel ?? null,
    manifestSha256: inventory.manifestSha256, inputSha256, savedSha256: capture?.savedSha256 ?? null,
    browser, workerSha256, nativeVba: tracks, inputs: rows.size, workflows: new Set(inventory.cases.map(c => c.workflow)).size,
    totals, results }
}
