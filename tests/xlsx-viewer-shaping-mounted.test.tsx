// Stage 4, second half: the mounted interactive sheet viewer loads one shaper, charges it and hands it to its leases.
import { readFileSync } from 'node:fs'
import { resolve } from 'node:path'
import { afterEach, expect, it, vi } from 'vitest'
import { cleanup, render, waitFor } from '@testing-library/react'
import InteractiveSheetDoc from '../src/components/xlsx/InteractiveSheetDoc'
import { prepareSheetAssets } from '../src/components/xlsx/sheetAssets'
import { attachedShaper } from '../src/core/shaping/attach'
import * as shaping from '../src/core/shaping'
import { MainMemoryLedger, VIEWER_SHAPER_CACHE, viewerShaperBytes } from '../src/xlsx/view/mainLedger'
import { MAIN_THREAD_BUDGETS } from '../src/xlsx/view/tileCache'
import { FIRST_PAINT_TEST, FIRST_PAINT_WAIT } from './helpers/viewer-timing'
import type { XlsxSheet } from '../src/xlsx/types'

afterEach(() => { cleanup(); vi.restoreAllMocks() })
const data = new Uint8Array(readFileSync(resolve(process.cwd(), 'fontpack/LiberationMono-Regular.ttf')))
const options = { fonts: [{ family: 'Wide', data }] }
const sheet: XlsxSheet = { name: 'S', sheetId: '1', rows: [{ index: 0, cells: [{ row: 0, col: 0, ref: 'A1', value: 'Shaped', styleIndex: 0 }] }], cols: [], merges: [], mergeRanges: [] } as unknown as XlsxSheet

it('gives every lease the viewer\'s one shaper, bounded and charged, and releases it on unmount', FIRST_PAINT_TEST, async () => {
  const load = vi.spyOn(shaping, 'loadShaper')
  const set = vi.spyOn(MainMemoryLedger.prototype, 'set')
  const seen: Array<ReturnType<typeof attachedShaper>> = []
  const assetLoader: typeof prepareSheetAssets = async (doc, o) => {
    const lease = await prepareSheetAssets(doc, o)
    seen.push(attachedShaper(lease.assets.resolveFont))
    return lease
  }
  const ui = render(<InteractiveSheetDoc doc={{ sheets: [sheet] }} shaping={options} assetLoader={assetLoader} />)
  await waitFor(() => expect(seen.some(Boolean)).toBe(true), FIRST_PAINT_WAIT)
  expect(load).toHaveBeenCalledTimes(1)
  expect(load.mock.calls[0][2]).toBe(VIEWER_SHAPER_CACHE)
  const charge = viewerShaperBytes(data.byteLength, 1)
  const charged = set.mock.calls.filter(([pool, owner]) => pool === 'canvasText' && String(owner).startsWith('shaper-'))
  expect(charged.map(call => call[2])).toEqual([charge])
  const shaper = seen.find(Boolean)!
  expect(shaper.shape('ab', { fontFamily: 'Wide', fontSizePt: 11, bold: false, italic: false })).toBeDefined()
  ui.unmount()
  // Released and disposed: the charge is returned and the shaper no longer sets text.
  const after = set.mock.calls.filter(([pool, owner]) => pool === 'canvasText' && String(owner).startsWith('shaper-')).map(call => call[2])
  // Released once, by the shaper's own cleanup: the viewer's sweep of its pools leaves shaper charges alone.
  expect(after).toEqual([charge, 0])
  expect(shaper.shape('ab', { fontFamily: 'Wide', fontSizePt: 11, bold: false, italic: false })).toBeUndefined()
})

it('does not use a shaper that does not fit the viewer\'s memory budget, and says so', FIRST_PAINT_TEST, async () => {
  const dispose = vi.fn()
  const real = shaping.loadShaper
  vi.spyOn(shaping, 'loadShaper').mockImplementation(async (...args) => {
    const lease = await real(...args)
    // Fonts as large as the whole budget.
    return { ...lease, fontBytes: MAIN_THREAD_BUDGETS.D, dispose: () => { dispose(); lease.dispose() } }
  })
  const seen: Array<ReturnType<typeof attachedShaper>> = []
  const assetLoader: typeof prepareSheetAssets = async (doc, o) => {
    const lease = await prepareSheetAssets(doc, o)
    seen.push(attachedShaper(lease.assets.resolveFont))
    return lease
  }
  const ui = render(<InteractiveSheetDoc doc={{ sheets: [sheet] }} shaping={options} assetLoader={assetLoader} />)
  await waitFor(() => expect(dispose).toHaveBeenCalledTimes(1), FIRST_PAINT_WAIT)
  await waitFor(() => expect(ui.container.textContent).toContain('Text shaping needs more memory than this viewer has'), FIRST_PAINT_WAIT)
  expect(seen.some(Boolean)).toBe(false)
})

it('charges each viewer\'s shaper under its own ledger owner', FIRST_PAINT_TEST, async () => {
  const set = vi.spyOn(MainMemoryLedger.prototype, 'set')
  const charge = viewerShaperBytes(data.byteLength, 1)
  const owners = () => set.mock.calls.filter(([pool, owner, bytes]) => pool === 'canvasText' && String(owner).startsWith('shaper-') && bytes === charge).map(call => call[1])
  render(<InteractiveSheetDoc doc={{ sheets: [sheet] }} shaping={options} />)
  render(<InteractiveSheetDoc doc={{ sheets: [sheet] }} shaping={options} />)
  await waitFor(() => expect(owners()).toHaveLength(2), FIRST_PAINT_WAIT)
  expect(new Set(owners()).size).toBe(2)
})

it('keeps a replaced shaper working until a lease with the new one is committed', FIRST_PAINT_TEST, async () => {
  const seen: Array<ReturnType<typeof attachedShaper>> = []
  const assetLoader: typeof prepareSheetAssets = async (doc, o) => {
    const lease = await prepareSheetAssets(doc, o)
    seen.push(attachedShaper(lease.assets.resolveFont))
    return lease
  }
  const doc = { sheets: [sheet] }, style = { fontFamily: 'Wide', fontSizePt: 11, bold: false, italic: false }
  const ui = render(<InteractiveSheetDoc doc={doc} shaping={options} assetLoader={assetLoader} />)
  await waitFor(() => expect(seen.some(Boolean)).toBe(true), FIRST_PAINT_WAIT)
  const first = seen.find(Boolean)!
  ui.rerender(<InteractiveSheetDoc doc={doc} shaping={{ ...options }} assetLoader={assetLoader} />)
  // The committed lease still paints with it.
  expect(first.shape('ab', style)).toBeDefined()
  await waitFor(() => expect(seen.some(shaper => shaper && shaper !== first)).toBe(true), FIRST_PAINT_WAIT)
  await waitFor(() => expect(first.shape('ab', style)).toBeUndefined(), FIRST_PAINT_WAIT)
})

it('refuses fonts that cannot fit before loading them', FIRST_PAINT_TEST, async () => {
  const load = vi.spyOn(shaping, 'loadShaper')
  const huge = { fonts: [{ family: 'Wide', data: { byteLength: MAIN_THREAD_BUDGETS.D } as unknown as Uint8Array }] }
  const ui = render(<InteractiveSheetDoc doc={{ sheets: [sheet] }} shaping={huge} />)
  await waitFor(() => expect(ui.container.textContent).toContain('Text shaping needs more memory than this viewer has'), FIRST_PAINT_WAIT)
  expect(load).not.toHaveBeenCalled()
})
