/**
 * The interactive viewer under React StrictMode. StrictMode mounts, runs every effect cleanup (a simulated unmount) and
 * mounts again, keeping memoised values. The viewer releases its workbook source when it unmounts; a release run by the
 * simulated unmount left the remounted viewer reading a released source, so every conditional formatting read failed and
 * nothing painted (the website runs the library under StrictMode in development). The source is released once, on the
 * real unmount, and never while the viewer is mounted.
 */
import { StrictMode, type JSX } from 'react'
import { expect, it, vi } from 'vitest'
import { act, cleanup, render } from '@testing-library/react'
import InteractiveSheetDoc from '../src/components/xlsx/InteractiveSheetDoc'
import * as paint from '../src/xlsx/cf/render'
import { createObjectWorkbookSource } from '../src/xlsx/view/source'
import { OfficePackage } from '../src/core/zip'
import { parseXlsx } from '../src/xlsx/parse'
import { withExactCfEvidence } from '../src/xlsx/cf/evidence'
import { RED, cellIsRule, cfBlock, workbookBytes } from './helpers/cf-views'

/** A1 = 1 under `cellIs > 0` (red fill). */
const bytes = (): Uint8Array => workbookBytes({ A1: 1 }, cfBlock('A1', cellIsRule('greaterThan', '0', 1, 0)))
const actualPrepare = paint.prepareCfPaint

interface Mounted { fill: string | undefined; diagnostics: readonly string[]; releasesWhileMounted: number; releasesAfterUnmount: number }

async function mount(strict: boolean, ownSource: boolean): Promise<Mounted> {
  return withExactCfEvidence(['cellIs:greaterThan'], async () => {
    const doc = await parseXlsx(await OfficePackage.load(bytes()))
    const source = ownSource ? undefined : createObjectWorkbookSource(doc, `strict-${Math.random()}`)
    const release = source ? vi.spyOn(source, 'release') : undefined
    const live: paint.CfPaintBatch[] = []
    const spy = vi.spyOn(paint, 'prepareCfPaint').mockImplementation(async (sheet, options) => {
      const batch = await actualPrepare(sheet, options)
      if (batch && options?.store) {
        live.push(batch)
        const dispose = batch.dispose.bind(batch)
        batch.dispose = () => { live.splice(live.indexOf(batch), 1); dispose() }
      }
      return batch
    })
    const viewer: JSX.Element = <InteractiveSheetDoc doc={doc} {...(source ? { source } : {})} />
    const ui = render(strict ? <StrictMode>{viewer}</StrictMode> : viewer)
    try {
      await vi.waitFor(() => expect(live.length).toBeGreaterThan(0))
      // Let every preparation StrictMode started settle before reading the batch the viewer holds.
      await act(async () => { await new Promise(resolve => setTimeout(resolve, 200)) })
      const releasesWhileMounted = release?.mock.calls.length ?? 0
      const fill = live.at(-1)!.layer.styleAt(0, 0, undefined)?.fillColor
      const diagnostics = (doc.sheets[0]!.diagnostics ?? []).map(d => d.feature)
      ui.unmount()
      await act(async () => { await Promise.resolve() })
      return { fill, diagnostics, releasesWhileMounted, releasesAfterUnmount: release?.mock.calls.length ?? 0 }
    } finally { cleanup(); spy.mockRestore() }
  })
}

for (const ownSource of [true, false]) {
  const which = ownSource ? 'the viewer-made source' : 'a host-supplied source'
  it(`paints conditional formatting under StrictMode with ${which}`, async () => {
    const out = await mount(true, ownSource)
    expect(out.fill).toBe(RED)
    expect(out.diagnostics).not.toContain('cf-resource-limit')
  })
}

it('under StrictMode the source is not released while mounted, and is released once on unmount', async () => {
  const out = await mount(true, false)
  expect(out.releasesWhileMounted).toBe(0)
  expect(out.releasesAfterUnmount).toBe(1)
})

it('without StrictMode the source is released once on unmount', async () => {
  const out = await mount(false, false)
  expect(out.fill).toBe(RED)
  expect(out.releasesWhileMounted).toBe(0)
  expect(out.releasesAfterUnmount).toBe(1)
})
