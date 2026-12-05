/**
 * `layout`: a MathTree → one positioned box per equation, with a flat draw list. Geometry follows the OpenType MATH
 * table and MathML Core's algorithms, with OMML properties winning where they differ; spacing between atoms follows
 * TeX. Anything that cannot be laid out faithfully refuses; nothing here throws on a bad tree, option or font.
 */
import type { MathFont } from '../font/font'
import { DEFAULT_MATH_SETTINGS } from '../settings'
import type { MathNode, MathRow, MathTree } from '../tree'
import { defaultItalic, styledCodePoint } from './alphanumeric'
import { charClass, interAtomSpace, resolveBins } from './classes'
import { accent, bar } from './decorations'
import { delimiter } from './delimiter'
import { fraction } from './fraction'
import { limit, naryHead } from './nary'
import { radical } from './radical'
import { scripts } from './scripts'
import { asSlot, Ctx } from './style'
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
      if (node.kind === 'func') {
        const name = this.slot('name', node.name, { ...style, upright: true })
        name.cls = 'op'
        name.edges = undefined
        out.push({ box: name, chain: [path], prefix: `${path}.`, spacing: true })
        out.push(...this.inline(path, 'base', this.atoms(node.base, style)))
        return
      }
      if (node.kind === 'nary') {
        const base = this.atoms(node.base, style)
        const extent = this.place(base, style)
        out.push({ box: naryHead(this, node, style, extent), chain: [path], prefix: `${path}.`, spacing: true })
        out.push(...this.inline(path, 'base', base))
        return
      }
      const box = this.node(node, style)
      out.push({ box, chain: [path], prefix: `${path}.`, spacing: true })
    })
    return out
  }

  /** A slot's atoms carried into the enclosing row (n-ary and function bases), keeping their part paths. */
  inline(path: string, slot: string, atoms: Atom[]): Atom[] {
    const prefix = `${path}.${slot}`
    return atoms.map(a => ({ ...a, chain: [path, prefix, ...a.chain.map(c => `${prefix}/${c}`)], prefix: `${prefix}/${a.prefix}` }))
  }

  /**
   * A run's atoms: one per code point, styled and classed. Normal text (`m:nor`) and embedded Word runs are one
   * ordinary atom, drawn upright from the math font with no spacing inside (stage 2 ruling 2).
   */
  run(node: Extract<MathNode, { kind: 'run' }>, style: Style): Box[] {
    if (node.style.nor || node.word) {
      const glyphs: Box[] = []
      for (const ch of node.text) glyphs.push(this.ctx.glyphBox(this.ctx.glyphId(ch.codePointAt(0)!), style))
      return [this.place(glyphs.map(box => ({ box, chain: [], prefix: '', spacing: false })), style)]
    }
    const boxes: Box[] = []
    for (const ch of node.text) {
      const source = ch.codePointAt(0)!
      const cp = source === 0x2d ? MINUS : source
      const sty = node.style.sty ?? (!style.upright && defaultItalic(cp) ? 'i' : 'p')
      const box = this.ctx.glyphBox(this.ctx.glyphId(styledCodePoint(cp, node.style.scr, sty)), style)
      box.cls = charClass(source)
      boxes.push(box)
    }
    return boxes
  }

  /** A row laid out as a named slot of its structure. */
  slot(name: string, nodes: MathRow, style: Style): Box {
    return asSlot(name, this.row(nodes, style), this.ctx)
  }

  node(node: Exclude<MathNode, { kind: 'run' }>, style: Style): Box {
    switch (node.kind) {
      case 'frac': return fraction(this, node, style)
      case 'sSub': case 'sSup': case 'sSubSup': return scripts(this, node, style)
      case 'rad': return radical(this, node, style)
      case 'd': return delimiter(this, node, style)
      case 'limLow': case 'limUpp': return limit(this, node, style)
      case 'acc': return accent(this, node, style)
      case 'bar': return bar(this, node, style)
      default: throw new LayoutError('layout-unsupported', `${node.kind} is not laid out yet`)
    }
  }

  /** Places atoms left to right on one baseline, adding inter-atom space, and builds the row's parts. */
  /** `names`: when given, each atom's internal parts keep their own paths and the atom gets that part name (if non-slot). */
  place(atoms: Atom[], style: Style, names?: string[]): Box {
    const row = emptyBox()
    const rects = new Map<string, { left: number; right: number; ascent: number; descent: number }>()
    const classes = resolveBins(atoms.map(a => a.box.edges ?? { left: a.box.cls, right: a.box.cls }))
    const mu = (this.ctx.scale(style) * this.ctx.font.unitsPerEm) / 18
    let x = 0
    for (const [i, atom] of atoms.entries()) {
      const b = atom.box
      if (i > 0 && atom.spacing && atoms[i - 1].spacing) x += interAtomSpace(classes[i - 1].right, classes[i].left, style.level > 0) * mu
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
        const name = names?.[i]
        if (name && !b.parts.some(p => p.path === name)) row.parts.push({ path: name, x, y: 0, width: b.width, ascent: b.ascent, descent: b.descent })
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
