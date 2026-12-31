import { createHash } from 'node:crypto'
import { readFileSync } from 'node:fs'
import { isDeepStrictEqual } from 'node:util'
import { compareVba } from './vba-reference'

const baselineSha = '40cc500dd73f26a834883fc0032bc497f05260d6f777a02327eddd89b8a1a467'

// Match all recorders to the actual bundle and browser used by this run.
// A worksheet capture and a previous OfficeView run are never native VBA evidence.
export function verifyRecordings(worker: Uint8Array, viewer: unknown, recordings: readonly unknown[], native?: unknown) {
  const comparison = compareVba(viewer, native)
  const workerSha256 = createHash('sha256').update(worker).digest('hex')
  for (const capture of [viewer, ...recordings]) {
    if (!capture || typeof capture !== 'object' || !('workerSha256' in capture) || capture.workerSha256 !== workerSha256)
      throw Error('Worker build differs between recordings')
    if (!('browser' in capture) || capture.browser !== comparison.browser)
      throw Error('Browser differs between recordings')
  }
  const bytes = readFileSync('validation/vba-native/2026-12-28/viewer.json')
  if (createHash('sha256').update(bytes).digest('hex') !== baselineSha) throw Error('Viewer baseline changed')
  const baseline = JSON.parse(bytes.toString())
  // compareVba already checked the case identities, addresses and types.
  if (!isDeepStrictEqual((viewer as typeof baseline).cases, baseline.cases))
    throw Error('Viewer cases differ from the recorded values, displays or writes')
  return comparison
}
