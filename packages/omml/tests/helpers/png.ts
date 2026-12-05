/** Renders a layout case to a node-canvas PNG and compares PNGs per pixel (the repo's golden rule: threshold 8). */
import { createCanvas, loadImage } from 'canvas'
import { draw, layout, parse, type MathCanvas } from '../../src/index'
import type { LayoutCase } from '../fixtures/layout-cases'
import { stix } from './layout'

export const GOLDEN = { size: 48, pad: 8, threshold: 8, maxRatio: 0.001 } as const

export function renderCase(c: LayoutCase): Buffer {
  const tree = parse(c.omml)
  if ('refused' in tree) throw new Error(`${c.name}: parse refused ${tree.reason}`)
  const out = layout(tree, { font: stix(), fontSize: GOLDEN.size, display: c.display })
  if ('refused' in out) throw new Error(`${c.name}: layout refused ${out.reason} ${out.detail}`)
  const box = out.lines[0]
  const canvas = createCanvas(Math.ceil(box.width + 2 * GOLDEN.pad), Math.ceil(box.ascent + box.descent + 2 * GOLDEN.pad))
  const ctx = canvas.getContext('2d')
  ctx.fillStyle = '#fff'
  ctx.fillRect(0, 0, canvas.width, canvas.height)
  draw(ctx as unknown as MathCanvas, box, GOLDEN.pad, GOLDEN.pad + box.ascent, { color: '#000' })
  return canvas.toBuffer('image/png')
}

async function pixels(png: Buffer): Promise<{ width: number; height: number; data: Uint8ClampedArray }> {
  const image = await loadImage(png)
  const canvas = createCanvas(image.width, image.height)
  const ctx = canvas.getContext('2d')
  ctx.drawImage(image, 0, 0)
  return { width: image.width, height: image.height, data: ctx.getImageData(0, 0, image.width, image.height).data }
}

/** Changed-pixel ratio (any RGB channel off by more than the threshold), or 1 when the sizes differ. */
export async function diffRatio(actual: Buffer, golden: Buffer): Promise<number> {
  const [a, b] = await Promise.all([pixels(actual), pixels(golden)])
  if (a.width !== b.width || a.height !== b.height) return 1
  let changed = 0
  for (let i = 0; i < a.data.length; i += 4) {
    const d = Math.max(Math.abs(a.data[i] - b.data[i]), Math.abs(a.data[i + 1] - b.data[i + 1]), Math.abs(a.data[i + 2] - b.data[i + 2]))
    if (d > GOLDEN.threshold) changed++
  }
  return changed / (a.width * a.height)
}
