/**
 * The strip keeps an untouched part's compressed stream by reading JSZip's loaded-entry record (`server/src/policy.ts`,
 * `originalStream`). That record is a JSZip 3.10.2 internal: the package is loaded through `src/core/zip.ts` (the root
 * `jszip`) and rebuilt with the server's `jszip`, so both resolutions must be the version the reuse was verified on.
 * A JSZip upgrade fails here first. To take one: re-run `projection-oracle.test.ts`, `projection-oracle-million.test.ts`
 * and `policy-zip-reuse.test.ts` on it, then move this pin and `server/package.json` together.
 */
import { expect, test } from 'bun:test'
import { createRequire } from 'node:module'
import JSZip from 'jszip'

const VERIFIED = '3.10.2'

test('the server resolves the JSZip version the stream reuse was verified on', () => {
  expect(JSZip.version).toBe(VERIFIED)
})

test('src/core/zip.ts, which loads the packages the strip reads, resolves the same JSZip', () => {
  const fromCore = createRequire(new URL('../../src/core/zip.ts', import.meta.url))('jszip') as { version: string }
  expect(fromCore.version).toBe(VERIFIED)
})
