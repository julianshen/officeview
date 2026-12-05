/**
 * `layout`: a MathTree → one positioned box per equation, with a flat draw list. Geometry follows the OpenType MATH
 * table and MathML Core's algorithms, with OMML properties winning where they differ; spacing between atoms follows
 * TeX. Anything that cannot be laid out faithfully refuses; nothing here throws on a bad tree, option or font.
 */
import type { MathFont } from '../font/font'
import { DEFAULT_MATH_SETTINGS } from '../settings'
import type { MathNode, MathRow, MathTree } from '../tree'
import { Ctx } from './style'
import { emptyBox, LayoutError, type AtomClass, type Box, type DrawItem, type LayoutOptions, type LayoutPart, type LayoutRefusal, type MathBox, type MathLayout, type Style } from './types'

/** One atom of a row: a box, plus the part paths (relative to the row) whose rectangles include it. */
type Atom = { box: Box; chain: string[]; prefix: string; spacing: boolean }

const MINUS = 0x2212

export class Layout {
  constructor(readonly ctx: Ctx) {}

  /** Lays out a row as one box. */
  row(nodes: MathRow, style: Style): Box {
    return this.place(this.atoms(nodes, style), style)
  }

  atoms(nodes: MathRow, style: Style): Atom[] {
    const out: Atom[] = []
    nodes.forEach((node, i) => {
      const path = `${i}:${node.kind}`
      if (node.kind === 'run') {
        for (const box of this.run(node, style)) out.push({ box, chain: [path], prefix: path, spacing: true })
        return
      }
      const box = this.node(node, style)
      out.push({ box, chain: [path], prefix: `${path}.`, spacing: true })
    })
    return out
  }

  /** A run's atoms: one per code point. */
  run(node: Extract<MathNode, { kind: 'run' }>, style: Style): Box[] {
    const boxes: Box[] = []
    for (const ch of node.text) {
      let cp = ch.codePointAt(0)!
      if (cp === 0x2d) cp = MINUS
      boxes.push(this.ctx.glyphBox(this.ctx.glyphId(cp), style))
    }
    return boxes
  }

  node(node: Exclude<MathNode, { kind: 'run' }>, _style: Style): Box {
    throw new LayoutError('layout-unsupported', `${node.kind} is not laid out yet`)
  }

  /** Places atoms left to right on one baseline, adding inter-atom space, and builds the row's parts. */
  place(atoms: Atom[], _style: Style): Box {
    const row = emptyBox()
    const rects = new Map<string, { left: number; right: number; ascent: number; descent: number }>()
    let x = 0
    for (const atom of atoms) {
      const b = atom.box
      row.kids.push({ box: b, x, y: 0 })
      row.ascent = Math.max(row.ascent, b.ascent)
      row.descent = Math.max(row.descent, b.descent)
      if (this.ctx.wantParts) {
        for (const path of atom.chain) {
          const r = rects.get(path)
          if (r) {
            r.left = Math.min(r.left, x); r.right = Math.max(r.right, x + b.width)
            r.ascent = Math.max(r.ascent, b.ascent); r.descent = Math.max(r.descent, b.descent)
          } else rects.set(path, { left: x, right: x + b.width, ascent: b.ascent, descent: b.descent })
        }
        for (const p of b.parts) row.parts.push({ ...p, path: atom.prefix + p.path, x: p.x + x })
      }
      x += b.width
    }
    row.width = x
    const last = atoms[atoms.length - 1]
    row.italic = last ? last.box.italic : 0
    if (atoms.length === 1 && atoms[0].box.glyph) row.glyph = atoms[0].box.glyph
    if (this.ctx.wantParts) {
      const own: LayoutPart[] = [...rects].map(([path, r]) => ({ path, x: r.left, y: 0, width: r.right - r.left, ascent: r.ascent, descent: r.descent }))
      row.parts = [...own, ...row.parts]
    }
    return row
  }
}

/** Flattens a box tree into absolute draw items, iteratively. */
function flatten(root: Box): DrawItem[] {
  const items: DrawItem[] = []
  const stack: { box: Box; x: number; y: number }[] = [{ box: root, x: 0, y: 0 }]
  while (stack.length > 0) {
    const { box, x, y } = stack.pop()!
    for (const d of box.draws) items.push({ ...d, x: d.x + x, y: d.y + y })
    for (let i = box.kids.length - 1; i >= 0; i--) {
      const kid = box.kids[i]
      stack.push({ box: kid.box, x: x + kid.x, y: y + kid.y })
    }
  }
  return items
}

const FONT_METHODS = ['glyphForCodePoint', 'advance', 'outline', 'glyphBounds', 'italicCorrection', 'scriptVariant', 'mathKern', 'verticalConstruction', 'horizontalConstruction', 'topAccentAttachment'] as const

function validFont(font: unknown): font is MathFont {
  if (font === null || typeof font !== 'object') return false
  const f = font as Record<string, unknown>
  return typeof f.unitsPerEm === 'number' && f.unitsPerEm > 0 && typeof f.constants === 'object' && f.constants !== null &&
    FONT_METHODS.every(name => typeof f[name] === 'function')
}

export function layout(tree: MathTree, options: LayoutOptions): MathLayout | LayoutRefusal {
  if (options === null || typeof options !== 'object') return { refused: true, reason: 'invalid-option', detail: 'options must be an object' }
  const { font, fontSize } = options
  if (!validFont(font)) return { refused: true, reason: 'invalid-option', detail: 'font is not a loaded MathFont' }
  if (typeof fontSize !== 'number' || !Number.isFinite(fontSize) || fontSize <= 0) return { refused: true, reason: 'invalid-option', detail: `fontSize ${String(fontSize)}` }
  const display = options.display ?? tree.kind === 'oMathPara'
  const ctx = new Ctx(font, fontSize, options.settings ?? DEFAULT_MATH_SETTINGS, options.parts === true)
  const engine = new Layout(ctx)
  const style: Style = { level: 0, display, cramped: false }
  try {
    const lines = tree.equations.map(eq => {
      const box = engine.row(eq, style)
      const out: MathBox = { width: box.width, ascent: box.ascent, descent: box.descent, items: flatten(box), font }
      if (ctx.wantParts) out.parts = box.parts
      return out
    })
    return { display, jc: tree.jc, lines }
  } catch (error) {
    if (error instanceof LayoutError) return { refused: true, reason: error.reason, detail: error.detail }
    throw error
  }
}

export type { AtomClass }
