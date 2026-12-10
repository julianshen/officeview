/**
 * Excel equations in the interactive sheet view: the sheet's assets carry the math context the drawing painter
 * already accepts, so a shape whose saved picture stands for an equation draws the equation there too.
 */
import { readFileSync } from 'node:fs'
import { join } from 'node:path'
import { createCanvas } from 'canvas'
import { afterEach, describe, expect, it, vi } from 'vitest'
import { cleanup, render, waitFor } from '@testing-library/react'
import InteractiveSheetDoc from '../src/components/xlsx/InteractiveSheetDoc'
import { prepareSheetAssets, type SheetAssetsOptions } from '../src/components/xlsx/sheetAssets'
import { OfficePackage } from '../src/core/zip'
import { buildChartDocument } from '../src/testdata/chart-gallery'
import { parseXlsx } from '../src/xlsx/parse'

afterEach(() => { cleanup(); vi.restoreAllMocks() })

const fontBytes = async () => new Uint8Array(readFileSync(join(process.cwd(), 'packages/omml/fonts/STIXTwoMath-Regular.otf')))
const offline = async (): Promise<Uint8Array> => { throw new Error('offline') }
/** A real canvas element: the view paints the saved picture when the equation is not drawn. */
const decodeImage: SheetAssetsOptions['decodeImage'] = async () => { const image = document.createElement('canvas'); image.width = image.height = 1; return image as never }
const PREPARE_MS = 120_000
/** The saved picture the equation's shape falls back to. */
const PNG = new Uint8Array(createCanvas(1, 1).toBuffer('image/png'))

const withEquation = async () => parseXlsx(await OfficePackage.load(await buildChartDocument('xlsx', [{ name: 'eq', choice: 'omml', fallback: PNG }])))
const plain = async () => parseXlsx(await OfficePackage.load(await buildChartDocument('xlsx', [])))

describe('sheet assets carry the math context', () => {
  it('with officeMath, a sheet holding an equation gets a math context', async () => {
    const lease = await prepareSheetAssets(await withEquation(), { officeMath: true, mathFont: fontBytes, decodeImage })
    try { expect(lease.assets.math).toBeDefined(); expect(lease.mathUnavailable).toBeUndefined() } finally { lease.dispose() }
  }, PREPARE_MS)

  it('without officeMath there is none', async () => {
    const lease = await prepareSheetAssets(await withEquation(), { mathFont: fontBytes, decodeImage })
    try { expect(lease.assets.math).toBeUndefined() } finally { lease.dispose() }
  }, PREPARE_MS)

  it('a sheet without an equation never reads the math font', async () => {
    const read = vi.fn(fontBytes)
    const lease = await prepareSheetAssets(await plain(), { officeMath: true, mathFont: read, decodeImage })
    try { expect(lease.assets.math).toBeUndefined(); expect(read).not.toHaveBeenCalled() } finally { lease.dispose() }
  }, PREPARE_MS)

  it('a font that cannot load leaves the picture and says why', async () => {
    const lease = await prepareSheetAssets(await withEquation(), { officeMath: true, mathFont: offline, decodeImage })
    try { expect(lease.assets.math).toBeUndefined(); expect(lease.mathUnavailable).toBe('offline') } finally { lease.dispose() }
  }, PREPARE_MS)
})

describe('InteractiveSheetDoc officeMath', () => {
  const optionsSeen = async (props: { officeMath?: boolean }) => {
    const doc = await withEquation()
    const seen: Array<SheetAssetsOptions | undefined> = []
    const assetLoader: typeof prepareSheetAssets = (d, options) => { seen.push(options); return prepareSheetAssets(d, { ...options, mathFont: fontBytes, decodeImage }) }
    const ui = render(<InteractiveSheetDoc doc={doc} assetLoader={assetLoader} {...props} />)
    try { await waitFor(() => expect(seen.length).toBeGreaterThan(0), { timeout: 60_000 }) } finally { ui.unmount() }
    return seen
  }

  it('asks for drawn equations by default', async () => {
    expect((await optionsSeen({})).every(o => o?.officeMath === true)).toBe(true)
  }, PREPARE_MS)

  it('does not with officeMath={false}', async () => {
    expect((await optionsSeen({ officeMath: false })).every(o => o !== undefined && !('officeMath' in o))).toBe(true)
  }, PREPARE_MS)
})
