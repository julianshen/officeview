/**
 * Sheet tiles draw equations as math when the server's `officeMath` is on: the tile snapshot's assets carry the math
 * context of the font outcome the document's fingerprint was computed from. Off, the tile keeps the saved picture.
 */
import { afterAll, describe, expect, it } from 'bun:test'
import { createCanvas } from '@napi-rs/canvas'
import { buildChartDocument } from '../../src/testdata/chart-gallery'
import { decodePng } from '../src/mark/png'
import { DocumentHost } from '../src/render'
import type { TileJob } from '../src/sheet/tile'

const GREEN = [0, 200, 0] as const
const picture = () => {
  const canvas = createCanvas(1, 1), ctx = canvas.getContext('2d')
  ctx.fillStyle = `rgb(${GREEN.join(',')})`
  ctx.fillRect(0, 0, 1, 1)
  return new Uint8Array(canvas.toBuffer('image/png'))
}
const sheet = async () => buildChartDocument('xlsx', [{ name: 'eq', choice: 'omml', fallback: picture() }])
const job: TileJob = { sheetIndex: 0, viewGen: 0, zoomStep: 5, dpr: 1, palette: 'light', col: 0, row: 0, mark: { kind: 'off' }, clock: { day: '2026-11-23', timeZone: 'UTC' } }

const hosts: DocumentHost[] = []
afterAll(() => { for (const h of hosts) for (const k of [...(h as unknown as { docs: Map<string, unknown> }).docs.keys()]) h.drop(k) })

/** The first tile's saved-picture (green) pixels and near-black ink pixels. */
async function firstTile(options?: ConstructorParameters<typeof DocumentHost>[2]) {
  const host = new DocumentHost(undefined, undefined, options); hosts.push(host)
  const opened = await host.open('book', await sheet(), 'visible-only', { sheetMode: 'tiles' })
  const { rgba } = decodePng((await host.renderTile(opened.docKey, job)).png)
  let green = 0, ink = 0
  for (let i = 0; i < rgba.length; i += 4) {
    if (Math.abs(rgba[i]! - GREEN[0]) < 8 && Math.abs(rgba[i + 1]! - GREEN[1]) < 8 && Math.abs(rgba[i + 2]! - GREEN[2]) < 8) green++
    else if (rgba[i]! < 60 && rgba[i + 1]! < 60 && rgba[i + 2]! < 60 && rgba[i + 3]! > 200) ink++
  }
  return { green, ink }
}

describe('equations in sheet tiles', () => {
  it('with officeMath, the tile draws the equation, not the saved picture', async () => {
    const withMath = await firstTile({ officeMath: true })
    const without = await firstTile()
    expect(without.green).toBeGreaterThan(50)
    expect(withMath.green).toBe(0)
    expect(withMath.ink).toBeGreaterThan(without.ink + 50)
  }, 120_000)

  it('with officeMath and a math font that cannot be read, the tile keeps the picture', async () => {
    const tile = await firstTile({ officeMath: true, mathFontPath: '/nonexistent/math.otf' })
    expect(tile.green).toBeGreaterThan(50)
  }, 120_000)
})
