/** The golden suite's diff image: changed pixels red, unchanged pixels a faded copy of the golden. */
import { createCanvas, loadImage } from 'canvas'
import { describe, expect, it } from 'vitest'
import { diffImage } from './helpers/png'

function png(width: number, height: number, black: [number, number][] = []): Buffer {
  const canvas = createCanvas(width, height)
  const ctx = canvas.getContext('2d')
  ctx.fillStyle = '#fff'
  ctx.fillRect(0, 0, width, height)
  ctx.fillStyle = '#000'
  for (const [x, y] of black) ctx.fillRect(x, y, 1, 1)
  return canvas.toBuffer('image/png')
}

async function rgb(image: Buffer, x: number, y: number): Promise<number[]> {
  const loaded = await loadImage(image)
  const canvas = createCanvas(loaded.width, loaded.height)
  const ctx = canvas.getContext('2d')
  ctx.drawImage(loaded, 0, 0)
  return [...ctx.getImageData(x, y, 1, 1).data.slice(0, 3)]
}

describe('diffImage', () => {
  it('marks a changed pixel red and leaves unchanged pixels light', async () => {
    const diff = await diffImage(png(4, 4, [[1, 2]]), png(4, 4))
    expect(await rgb(diff, 1, 2)).toEqual([255, 0, 0])
    const [r, g, b] = await rgb(diff, 0, 0)
    expect(Math.min(r, g, b)).toBeGreaterThan(200)
  })

  it('covers both sizes when they differ, marking pixels only one image has', async () => {
    const diff = await diffImage(png(3, 2), png(2, 4))
    const image = await loadImage(diff)
    expect([image.width, image.height]).toEqual([3, 4])
    expect(await rgb(diff, 2, 0)).toEqual([255, 0, 0])
    expect(await rgb(diff, 0, 3)).toEqual([255, 0, 0])
    expect(await rgb(diff, 2, 3)).toEqual([255, 0, 0])
  })
})
