/** Phantom (`m:phant`) and box (`m:box`): a base laid out as one atom, with its extents, drawing or spacing changed. */
import type { MathNode } from '../tree.js'
import type { Layout } from './layout.js'
import { asSlot, place } from './style.js'
import { emptyBox, type Box, type Style } from './types.js'

type Phant = Extract<MathNode, { kind: 'phant' }>
type BoxNode = Extract<MathNode, { kind: 'box' }>

/**
 * MathML Core `mphantom` / `mpadded`, with Word's reading of the flags: `show` off keeps the extents and draws
 * nothing; each zero flag drops that extent while the base still draws from the left edge; `transp` lets the
 * contents' first and last atoms decide the spacing around the phantom, which otherwise spaces as an ordinary atom.
 */
export function phantom(engine: Layout, node: Phant, style: Style): Box {
  const ctx = engine.ctx
  const atoms = engine.atoms(node.base, style)
  const base = asSlot('base', engine.place(atoms, style), ctx)
  const out = emptyBox()
  place(out, base, 0, 0, ctx)
  if (!node.show) out.kids = []
  out.width = node.zeroWid ? 0 : base.width
  out.ascent = node.zeroAsc ? 0 : base.ascent
  out.descent = node.zeroDesc ? 0 : base.descent
  if (node.transp && atoms.length > 0) {
    const first = atoms[0].box, last = atoms[atoms.length - 1].box
    out.edges = { left: first.edges?.left ?? first.cls, right: last.edges?.right ?? last.cls }
  }
  return out
}

/**
 * A box is one atom, like a TeX group: an ordinary atom, a binary operator when it emulates one (`opEmu`, as Word
 * treats it), and with a thin space before it when it is a differential (`diff`).
 */
export function boxed(engine: Layout, node: BoxNode, style: Style): Box {
  const ctx = engine.ctx
  const base = engine.slot('base', node.base, style)
  const out = emptyBox(node.opEmu ? 'bin' : 'ord')
  place(out, base, 0, 0, ctx)
  out.width = base.width
  out.ascent = base.ascent
  out.descent = base.descent
  out.italic = base.italic
  if (node.diff) out.edges = { left: 'op', right: 'ord' }
  return out
}
