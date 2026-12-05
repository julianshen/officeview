/**
 * `draw`: paints a laid-out box with plain path calls (no Path2D, no fillText), so any 2D context works, including
 * node-canvas and OffscreenCanvas. Glyph outlines are in font units, y up; the box is in caller units, y down.
 */
import type { MathBox } from './layout/types'

/** The part of a canvas 2D context `draw` uses. */
export interface MathCanvas {
  fillStyle: unknown
  save(): void
  restore(): void
  beginPath(): void
  moveTo(x: number, y: number): void
  lineTo(x: number, y: number): void
  bezierCurveTo(cp1x: number, cp1y: number, cp2x: number, cp2y: number, x: number, y: number): void
  closePath(): void
  fill(): void
  fillRect(x: number, y: number, w: number, h: number): void
}

export function draw(ctx: MathCanvas, box: MathBox, x: number, baselineY: number, options: { color?: string } = {}): void {
  ctx.save()
  ctx.fillStyle = options.color ?? '#000'
  for (const item of box.items) {
    if (item.kind === 'rule') {
      ctx.fillRect(x + item.x, baselineY + item.y, item.w, item.h)
      continue
    }
    const outline = box.font.outline(item.glyphId)
    if ('refused' in outline) continue
    const ox = x + item.x, oy = baselineY + item.y, s = item.scale
    ctx.beginPath()
    for (const cmd of outline) {
      switch (cmd[0]) {
        case 'M': ctx.moveTo(ox + cmd[1] * s, oy - cmd[2] * s); break
        case 'L': ctx.lineTo(ox + cmd[1] * s, oy - cmd[2] * s); break
        case 'C': ctx.bezierCurveTo(ox + cmd[1] * s, oy - cmd[2] * s, ox + cmd[3] * s, oy - cmd[4] * s, ox + cmd[5] * s, oy - cmd[6] * s); break
        case 'Z': ctx.closePath(); break
      }
    }
    ctx.fill()
  }
  ctx.restore()
}
