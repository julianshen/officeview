/**
 * Matrices (`m:m`) and equation arrays (`m:eqArr`): rows of cells on shared baselines, with OMML's row and column
 * spacing rules (plan rulings 3–5) and `baseJc` placing the whole against the surrounding baseline. Cells are laid out
 * in text style (`displaystyle=false`, as MathML `mtable` does).
 */
import type { MathNode } from '../tree.js'
import type { Layout } from './layout.js'
import { place, type Ctx } from './style.js'
import { emptyBox, type Box, type Style } from './types.js'

type Matrix = Extract<MathNode, { kind: 'm' }>
type EqArr = Extract<MathNode, { kind: 'eqArr' }>
type Extent = { ascent: number; descent: number }

/** One em at a style, in caller units. */
const emAt = (ctx: Ctx, style: Style) => ctx.scale(style) * ctx.font.unitsPerEm

/**
 * Baselines (y down, the first at 0) for rows stacked by an OMML row-spacing rule, as Word sets them (measured in
 * Word 16.115 with STIX Two Math). A line is the math font's line height (hhea ascender + descender + lineGap). Rules
 * 0, 1, 2 and 4 are "n lines" (1, 1.5, 2, or rSp half-lines): baselines are at least n lines apart, so rows of
 * ordinary letters sit exactly that far apart, and taller rows keep lineGap + MathLeading, plus the lines beyond the
 * first, between their boxes. Rule 3 puts the baselines exactly rSp twips apart.
 */
export function rowBaselines(ctx: Ctx, rows: Extent[], rule: number, value: number, style: Style): number[] {
  const em = emAt(ctx, style), font = ctx.font
  const line = (font.ascender - font.descender + font.lineGap) / font.unitsPerEm * em
  const lines = rule === 1 ? 1.5 : rule === 2 ? 2 : rule === 4 ? value / 2 : 1
  const gap = Math.max(0, font.lineGap / font.unitsPerEm * em + ctx.k('MathLeading', style) + (lines - 1) * line)
  // rSp is in twips under rule 3 (Word sets rSp 480 at 24 pt)
  const pitch = ctx.twips(value)
  const out: number[] = []
  rows.forEach((row, i) => {
    if (i === 0) out.push(0)
    else out.push(rule === 3 ? out[i - 1] + pitch : out[i - 1] + Math.max(lines * line, rows[i - 1].descent + gap + row.ascent))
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
  // Every row counts: with an exact pitch a tall middle row can reach past the first and last rows.
  let top = Infinity, bottom = -Infinity
  rows.forEach((row, i) => {
    top = Math.min(top, baselines[i] - row.ascent)
    bottom = Math.max(bottom, baselines[i] + row.descent)
  })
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
  // A cell of a display equation's matrix is set in display style (Word sets a fraction there like a display fraction).
  const cellStyle: Style = { level: style.level, display: style.display, cramped: style.cramped, ...(style.block ? { block: true } : {}) }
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

/**
 * Equation arrays (`m:eqArr`, plan ruling 7). Each row is placed whole (so spacing across an alignment point is the
 * row's own), then cut at its alignment points into segments. A segment starts at its marked atom itself, so the
 * space before an alignment point stays in the segment before it and every row aligns at the marked atom, including
 * a row whose left side is empty (PR #142 review; this replaces the stage 3 ruling that gave that space to the new
 * segment). Segment columns alternate right- and left-aligned, starting right-aligned (amsmath `align`); a
 * row with no alignment point is centred over the array.
 */
export function equationArray(engine: Layout, node: EqArr, style: Style): Box {
  const ctx = engine.ctx
  const rowStyle: Style = { level: style.level, display: style.display, cramped: style.cramped, ...(style.block ? { block: true } : {}) }
  type Seg = { from: number; to: number; start: number; end: number }
  const rows = node.rows.map(nodes => {
    const atoms = engine.atoms(nodes, rowStyle)
    const box = engine.place(atoms, rowStyle)
    const cuts = atoms.flatMap((a, i) => (a.aln ? [i] : []))
    const aligned = cuts.length > 0
    const bounds = [0, ...cuts.filter(i => i > 0), atoms.length]
    if (aligned && cuts[0] === 0) bounds.splice(1, 0, 0)
    // Kids are one per atom, in order; a segment spans from the start of its first atom to the start of the next
    // segment's first atom (the row's end for the last).
    const startOf = (i: number) => (i <= 0 ? 0 : i >= atoms.length ? box.width : box.kids[i].x)
    const segs: Seg[] = []
    for (let k = 0; k + 1 < bounds.length; k++) {
      const from = bounds[k], to = bounds[k + 1]
      segs.push({ from, to, start: startOf(from), end: startOf(to) })
    }
    ctx.spend(segs.length)
    return { box, aligned, segs }
  })
  // Column widths from each aligned row's own segments: one pass over all segments.
  const colWidth: number[] = []
  for (const row of rows) if (row.aligned) row.segs.forEach((seg, k) => { colWidth[k] = Math.max(colWidth[k] ?? 0, seg.end - seg.start) })
  const columns = colWidth.length
  const colX: number[] = []
  for (let k = 0; k < columns; k++) colX.push(k === 0 ? 0 : colX[k - 1] + colWidth[k - 1])
  const alignedWidth = columns === 0 ? 0 : colX[columns - 1] + colWidth[columns - 1]
  const width = Math.max(alignedWidth, ...rows.filter(r => !r.aligned).map(r => r.box.width))
  const pad = (width - alignedWidth) / 2
  const extents = rows.map(r => ({ ascent: r.box.ascent, descent: r.box.descent }))
  const baselines = rowBaselines(ctx, extents, node.rSpRule, node.rSp, style)
  const dy = alignBase(ctx, extents, baselines, node.baseJc, style)
  const out = emptyBox()
  rows.forEach((row, i) => {
    const y = baselines[i] + dy
    // Each segment's horizontal shift; an unaligned row is one segment, centred.
    const shifts = row.aligned
      ? row.segs.map((seg, k) => pad + (k % 2 === 0 ? colX[k] + colWidth[k] - (seg.end - seg.start) : colX[k]) - seg.start)
      : [(width - row.box.width) / 2]
    // The segment whose start is the last at or before x (binary search; segment starts ascend).
    const segOf = (x: number) => {
      let lo = 0, hi = row.segs.length - 1
      while (lo < hi) {
        const mid = (lo + hi + 1) >> 1
        if (row.segs[mid].start <= x) lo = mid
        else hi = mid - 1
      }
      return lo
    }
    ctx.spend(row.box.kids.length)
    let left = Infinity, right = -Infinity
    // Kids are in atom order, so the segment holding each one only moves forward.
    let k = 0
    row.box.kids.forEach((kid, a) => {
      while (row.aligned && k + 1 < row.segs.length && a >= row.segs[k].to) k++
      const x = kid.x + shifts[row.aligned ? k : 0]
      out.kids.push({ box: kid.box, x, y: kid.y + y })
      left = Math.min(left, x)
      right = Math.max(right, x + kid.box.width)
    })
    if (!Number.isFinite(left)) left = right = shifts[0]
    if (ctx.wantParts) {
      ctx.spend(row.box.parts.length + 1)
      out.parts.push({ path: `r${i}`, x: left, y, width: right - left, ascent: row.box.ascent, descent: row.box.descent })
      for (const p of row.box.parts) {
        const shift = row.aligned ? shifts[segOf(p.x)] : shifts[0]
        out.parts.push({ ...p, path: `r${i}/${p.path}`, x: p.x + shift, y: p.y + y })
      }
    }
  })
  out.width = width
  stack(out, extents, baselines, dy)
  return out
}
