import { createHash } from 'node:crypto'
import { expect, it, vi } from 'vitest'
import { scanVba } from '../scripts/vba-scan'
import { asVariant } from '../src/testdata/macro-fixtures'
import { buildDocx, buildPptx, buildXlsx } from '../src/testdata/ooxml-builders'
import { fixture, metadata } from './helpers/vba-fixture'
import { businessWorkbook } from './helpers/vba-workbook'
import { buildVbaCase, VBA_CASES } from './helpers/vba-cases'

// Scanning must work with no entry point into either execution route.
vi.mock('../src/worker/vba/machine', () => { throw Error('interpreter imported') })
vi.mock('../src/worker/vba/host', () => { throw Error('dispatch imported') })
vi.mock('../src/xlsx/parse', () => { throw Error('workbook model imported') })

async function project(source: string, description = metadata.replace('Document=Book/&H00000000', 'Module=Book')) {
  return asVariant(await buildXlsx([]), 'xlsm', { parts: {
    'xl/vbaProject.bin': fixture(description, 3, 1252, source),
  } })
}

it('separates public roots, following unchosen branches only for the reachable helper', async () => {
  const bytes = await businessWorkbook('rollback')
  const result = await scanVba(bytes)
  expect(result).toMatchObject({
    sha256: createHash('sha256').update(bytes).digest('hex'), status: 'analyzed', candidates: 3,
    entries: [{ status: 'bound' }, { status: 'bound' },
      { kind: 'function', status: 'refused', refusal: { phase: 'bind', fault: 'Unsupported' } }],
  })
  expect(JSON.stringify(result)).not.toMatch(/Total|ReadCell|Tax|Stage|discard|Submit|Book|Orders/)
})
it('does not run an infinite loop, read an argument or require a selected cell', async () => {
  const bytes = await project('Sub Forever()\r\nDo While True\r\nLoop\r\nEnd Sub\r\n')
  expect(await scanVba(bytes)).toMatchObject({ entries: [{ status: 'bound' }] })
  expect(await scanVba(await buildVbaCase(VBA_CASES.find(c => c.workflow === 'F15')!)))
    .toMatchObject({ entries: [{ status: 'bound', kind: 'function' }] })
})
it('reports a project-wide refusal once with the actual UTF-8 span and no private content', async () => {
  const source = "Sub First()\r\nEnd Sub\r\nSub Second()\r\n' café\r\nShell \"private\"\r\nEnd Sub\r\n"
  const result = await scanVba(await project(source))
  const start = new TextEncoder().encode(source.split('Shell')[0]).length
  expect(result).toMatchObject({ status: 'parse-refused', candidates: 2, entries: [],
    refusal: { phase: 'parse', feature: 'shell', fault: 'Forbidden', start, end: start + 5 } })
  expect(JSON.stringify(result)).not.toMatch(/First|Second|café|private/)
})
it('keeps protected projects opaque and automatic hooks out of the menu', async () => {
  const locked = await scanVba(await businessWorkbook('locked'))
  expect(locked).toMatchObject({ status: 'protected-or-unknown' })
  expect(locked).not.toHaveProperty('modules')
  expect(await scanVba(await businessWorkbook('automatic'))).toMatchObject({ status: 'no-candidates', modules: [{ automaticHints: 3 }] })
  expect(await scanVba(await businessWorkbook('signed'))).toMatchObject({ signaturePresent: true })
})
it('distinguishes visible source from an inventory with conflicting module identities', async () => {
  expect(await scanVba(await project('Sub Demo()\r\nEnd Sub\r\n', metadata)))
    .toMatchObject({ status: 'identity-refused', modules: [{ kind: 'document' }] })
})
it('limits Word and PowerPoint to inspection', async () => {
  for (const [item, variant, part] of [[await buildDocx([]), 'docm', 'word'], [await buildPptx([]), 'pptm', 'ppt']] as const) {
    const result = await scanVba(await asVariant(item, variant, { parts: { [part + '/vbaProject.bin']: fixture() } }))
    expect(result).toMatchObject({ status: 'source-only', modules: [{ automaticHints: 1 }] })
    expect(result).not.toHaveProperty('entries')
  }
})
it('separates empty, invalid and malformed inputs', async () => {
  const bytes = await buildXlsx([])
  expect(await scanVba(bytes)).toMatchObject({ status: 'no-vba' })
  expect(await scanVba(await asVariant(bytes, 'xlsm'))).toMatchObject({ status: 'unreadable' })
  expect(await scanVba(new Uint8Array(4))).toMatchObject({ status: 'scan-error' })
})

it('flags a helper as impure when selected independently of its button', async () => {
  const item = VBA_CASES.find(c => c.workflow === 'B2')!
  expect(await scanVba(await buildVbaCase(item))).toMatchObject({
    status: 'analyzed', candidates: 2, unexamined: 0,
    entries: [{ kind: 'sub', status: 'bound' },
      { kind: 'function', status: 'refused', refusal: { feature: 'unbound member' } }],
  })
})
