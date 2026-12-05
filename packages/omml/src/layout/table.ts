/**
 * Matrices (`m:m`) and equation arrays (`m:eqArr`): rows of cells on shared baselines, with OMML's row and column
 * spacing rules (plan rulings 3–5) and `baseJc` placing the whole against the surrounding baseline. Cells are laid out
 * in text style (`displaystyle=false`, as MathML `mtable` does).
 */
import type { MathNode } from '../tree'
import type { Layout } from './layout'
import { place, type Ctx } from './style'
import { emptyBox, type Box, type Style } from './types'

type Matrix = Extract<MathNode, { kind: 'm' }>
type Extent = { ascent: number; descent: number }

/** One em at a style, in caller units. */
const emAt = (ctx: Ctx, style: Style) => ctx.scale(style) * ctx.font.unitsPerEm

/**
 * Baselines (y down, the first at 0) for rows stacked by an OMML row-spacing rule (ruling 3): rules 0, 1, 2 and 4 are
 * "n lines" (1, 1.5, 2, or rSp half-lines), a gap of MathLeading + (n − 1) em between the row boxes; rule 3 puts the
 * baselines exactly rSp points apart.
 */
export function rowBaselines(ctx: Ctx, rows: Extent[], rule: number, value: number, style: Style): number[] {
  const em = emAt(ctx, style)
  const lines = rule === 1 ? 1.5 : rule === 2 ? 2 : rule === 4 ? value / 2 : 1
  const gap = Math.max(0, ctx.k('MathLeading', style) + (lines - 1) * em)
  const pitch = ctx.twips(value * 20)
  const out: number[] = []
  rows.forEach((row, i) => {
    if (i === 0) out.push(0)
    else out.push(rule === 3 ? out[i - 1] + pitch : out[i - 1] + rows[i - 1].descent + gap + row.ascent)
  })
  return out
}

/**
 * The vertical offset that places stacked rows against the surrounding baseline by `baseJc` (ruling 5): `center` puts
 * the middle of the stack on the math axis, `top` the first row's baseline on the baseline, `bottom` the last row's.
 */
export function alignBase(ctx: Ctx, rows: Extent[], baselines: number[], baseJc: 'top' | 'center' | 'bottom', style: Style): number {
  if (rows.length === 0) return 0
  const last = rows.length - 1
  if (baseJc === 'top') return -baselines[0]
  if (baseJc === 'bottom') return -baselines[last]
  const top = baselines[0] - rows[0].ascent, bottom = baselines[last] + rows[last].descent
  return -ctx.k('AxisHeight', style) - (top + bottom) / 2
}

/** Sets a box's ascent and descent from rows placed on their baselines, offset by `dy`. */
export function stack(out: Box, rows: Extent[], baselines: number[], dy: number): void {
  out.ascent = 0
  out.descent = 0
  rows.forEach((row, i) => {
    out.ascent = Math.max(out.ascent, row.ascent - (baselines[i] + dy))
    out.descent = Math.max(out.descent, row.descent + baselines[i] + dy)
  })
}

export function matrix(engine: Layout, node: Matrix, style: Style): Box {
  const ctx = engine.ctx
  const columns = Math.max(0, ...node.rows.map(row => row.length))
  ctx.spend(node.rows.length * columns)
  const cellStyle: Style = { level: style.level, display: false, cramped: style.cramped }
  const cells = node.rows.map((row, i) => row.map((cell, j) => engine.slot(`r${i}c${j}`, cell, cellStyle)))
  const em = emAt(ctx, style)
  const jcs: ('left' | 'center' | 'right')[] = []
  for (const c of node.columns) for (let n = 0; n < c.count && jcs.length < columns; n++) jcs.push(c.mcJc)
  const widths = Array.from({ length: columns }, (_, j) => Math.max(ctx.twips(node.cSp), ...cells.map(row => row[j]?.width ?? 0)))
  const gap = node.cGpRule === 3 ? ctx.twips(node.cGp) : node.cGpRule === 4 ? node.cGp * 0.5 * em : [1, 1.5, 2][node.cGpRule] * em
  const xs: number[] = []
  for (let j = 0; j < columns; j++) xs.push(j === 0 ? 0 : xs[j - 1] + widths[j - 1] + gap)
  const rows: Extent[] = cells.map(row => ({ ascent: Math.max(0, ...row.map(c => c.ascent)), descent: Math.max(0, ...row.map(c => c.descent)) }))
  const baselines = rowBaselines(ctx, rows, node.rSpRule, node.rSp, style)
  const dy = alignBase(ctx, rows, baselines, node.baseJc, style)
  const out = emptyBox()
  cells.forEach((row, i) => row.forEach((cell, j) => {
    const jc = jcs[j] ?? 'center'
    const free = widths[j] - cell.width
    place(out, cell, xs[j] + (jc === 'left' ? 0 : jc === 'right' ? free : free / 2), baselines[i] + dy, ctx)
  }))
  out.width = columns === 0 ? 0 : xs[columns - 1] + widths[columns - 1]
  stack(out, rows, baselines, dy)
  return out
}
