/**
 * `layout`: a MathTree → one positioned box per equation, with a flat draw list. Geometry follows the OpenType MATH
 * table and MathML Core's algorithms, with OMML properties winning where they differ; spacing between atoms follows
 * TeX. Anything that cannot be laid out faithfully refuses; nothing here throws on a bad tree, option or font.
 */
import { isLoadedFont, type MathFont } from '../font/font.js'
import { DEFAULT_MATH_SETTINGS, settingsError, type MathSettings } from '../settings.js'
import type { MathNode, MathRow, MathTree } from '../tree.js'
import { defaultItalic, styledCodePoint } from './alphanumeric.js'
import { charClass, interAtomSpace, resolveBins } from './classes.js'
import { accent, bar } from './decorations.js'
import { delimiter } from './delimiter.js'
import { fraction } from './fraction.js'
import { borderBox } from './border.js'
import { breakOpportunities, fillLines, type LineSpec, type Opportunity } from './breaking.js'
import { boxed, phantom } from './group.js'
import { groupChar } from './group-char.js'
import { limit, naryHead } from './nary.js'
import { radical } from './radical.js'
import { preScripts, scripts } from './scripts.js'
import { equationArray, matrix } from './table.js'
import { asSlot, Ctx, place } from './style.js'
import { emptyBox, LAYOUT_LIMITS, LayoutError, type AtomClass, type Box, type DrawItem, type LayoutOptions, type LayoutPart, type LayoutRefusal, type MathBox, type MathLayout, type Style } from './types.js'

/** One atom of a row: a box, plus the part paths (relative to the row) whose rectangles include it. */
/** `top`: an atom of the row itself, not of an n-ary or function argument carried into it (a break candidate). */
export type Atom = { box: Box; chain: string[]; prefix: string; spacing: boolean; aln?: boolean; top?: boolean; brk?: { alnAt?: number } }
/** Where a run of atoms sits when it is carried into an enclosing row (n-ary and function bases). */
type Scope = { prefix: string; chain: string[] }

const MINUS = 0x2212
const NO_CHAIN: string[] = []
const NO_SCOPE: Scope = { prefix: '', chain: NO_CHAIN }

/** Combining marks (Unicode combining diacritical blocks): drawn on the glyph before them, not after it. */
const isCombining = (cp: number) =>
  (cp >= 0x300 && cp <= 0x36f) || (cp >= 0x1ab0 && cp <= 0x1aff) || (cp >= 0x1dc0 && cp <= 0x1dff) || (cp >= 0x20d0 && cp <= 0x20ff) || (cp >= 0xfe20 && cp <= 0xfe2f)

export class Layout {
  constructor(readonly ctx: Ctx) {}

  /** Lays out a row as one box. */
  row(nodes: MathRow, style: Style): Box {
    return this.place(this.atoms(nodes, style), style)
  }

  /**
   * A row's atoms, appended to `out`. Function and n-ary bases append their atoms to the same list (they share the
   * row's spacing), so nothing is copied per nesting level; part paths are built only when parts were asked for.
   */
  atoms(nodes: MathRow, style: Style, out: Atom[] = [], scope: Scope = NO_SCOPE, nested = false): Atom[] {
    const parts = this.ctx.wantParts
    const atom = (box: Box, path: string, prefix: string): Atom => {
      if (!parts) return { box, chain: NO_CHAIN, prefix: '', spacing: true, top: !nested }
      this.ctx.spend(scope.chain.length + 1)
      return { box, chain: [...scope.chain, scope.prefix + path], prefix: scope.prefix + prefix, spacing: true, top: !nested }
    }
    const inner = (path: string, slot: string): Scope => {
      if (!parts) return NO_SCOPE
      this.ctx.spend(scope.chain.length + 2)
      const at = scope.prefix + path
      return { prefix: `${at}.${slot}/`, chain: [...scope.chain, at, `${at}.${slot}`] }
    }
    nodes.forEach((node, i) => {
      const path = `${i}:${node.kind}`
      if (node.kind === 'run') {
        this.run(node, style).forEach((box, k) => {
          const a = atom(box, path, path)
          // An alignment point (m:aln) starts at the run's first atom.
          if (k === 0 && node.style.aln) a.aln = true
          if (k === 0 && node.style.brk) a.brk = node.style.brk
          out.push(a)
        })
        return
      }
      if (node.kind === 'func') {
        const name = this.slot('name', node.name, { ...style, upright: true })
        name.cls = 'op'
        name.edges = undefined
        out.push(atom(name, path, `${path}.`))
        this.atoms(node.base, style, out, inner(path, 'base'), true)
        return
      }
      if (node.kind === 'nary') {
        const at = out.length
        out.push(atom(emptyBox(), path, `${path}.`))
        this.atoms(node.base, style, out, inner(path, 'base'), true)
        let ascent = 0, descent = 0
        for (let j = at + 1; j < out.length; j++) {
          ascent = Math.max(ascent, out[j].box.ascent)
          descent = Math.max(descent, out[j].box.descent)
        }
        out[at].box = naryHead(this, node, style, { ascent, descent })
        return
      }
      const a = atom(this.node(node, style), path, `${path}.`)
      if (node.kind === 'box' && node.aln) a.aln = true
      if (node.kind === 'box' && node.brk) a.brk = node.brk
      out.push(a)
    })
    return out
  }

  /** A combining mark drawn on `base`: attachment points meet, raised over a tall base like an accent. */
  private attachMark(base: Box, cp: number, style: Style): Box {
    const ctx = this.ctx, font = ctx.font
    const mark = ctx.glyphBox(ctx.glyphId(cp), style)
    const ink = mark.glyph ? font.glyphBounds(mark.glyph.id) : undefined
    const baseAttach = base.glyph ? (font.topAccentAttachment(base.glyph.id) ?? font.advance(base.glyph.id) / 2) * base.glyph.scale : base.width / 2
    const markScale = mark.glyph?.scale ?? 0
    const markAttach = mark.glyph ? (font.topAccentAttachment(mark.glyph.id) ?? (ink ? (ink.xMin + ink.xMax) / 2 : 0)) * markScale : 0
    const above = !ink || ink.yMin >= 0
    const rise = above ? Math.max(0, base.ascent - ctx.k('AccentBaseHeight', style)) : 0
    const cluster = emptyBox(base.cls)
    place(cluster, base, 0, 0, ctx)
    place(cluster, mark, baseAttach - markAttach, -rise, ctx)
    cluster.width = base.width
    cluster.italic = base.italic
    cluster.glyph = base.glyph
    cluster.ascent = Math.max(base.ascent, mark.ascent + rise)
    cluster.descent = Math.max(base.descent, mark.descent - rise)
    return cluster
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
      if (isCombining(cp) && boxes.length > 0) {
        boxes[boxes.length - 1] = this.attachMark(boxes[boxes.length - 1], cp, style)
        continue
      }
      const sty = node.style.sty ?? (!style.upright && defaultItalic(cp) ? 'i' : 'p')
      const box = this.ctx.glyphBox(this.ctx.glyphId(styledCodePoint(cp, node.style.scr, sty)), style)
      // A literal run (m:lit, ECMA-376 §22.1.2.58) is plain characters, not operators.
      box.cls = node.style.lit ? 'ord' : charClass(source)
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
      case 'phant': return phantom(this, node, style)
      case 'box': return boxed(this, node, style)
      case 'borderBox': return borderBox(this, node, style)
      case 'groupChr': return groupChar(this, node, style)
      case 'sPre': return preScripts(this, node, style)
      case 'm': return matrix(this, node, style)
      case 'eqArr': return equationArray(this, node, style)
      default: throw new LayoutError('layout-unsupported', `${node.kind} is not laid out yet`)
    }
  }

  /** Places atoms left to right on one baseline, adding inter-atom space, and builds the row's parts. */
  /** `names`: when given, each atom's internal parts keep their own paths and the atom gets that part name (if non-slot). */
  place(atoms: Atom[], style: Style, names?: string[]): Box {
    this.ctx.spend(atoms.length)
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
        this.ctx.spend(atom.chain.length + b.parts.length)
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
      this.ctx.spend(own.length + row.parts.length)
      row.parts = own.concat(row.parts)
    }
    return row
  }
}

/**
 * Flattens a box tree into absolute draw items, iteratively. `emitted` is the count already emitted by earlier lines:
 * the draw-item limit holds for the whole output, which can exceed what was counted at creation when a box is drawn
 * twice (an operator repeated across a line break).
 */
function flatten(root: Box, emitted: number): DrawItem[] {
  const items: DrawItem[] = []
  const stack: { box: Box; x: number; y: number }[] = [{ box: root, x: 0, y: 0 }]
  while (stack.length > 0) {
    const { box, x, y } = stack.pop()!
    if (emitted + items.length + box.draws.length > LAYOUT_LIMITS.drawItems) throw new LayoutError('layout-too-large', `more than ${LAYOUT_LIMITS.drawItems} draw items`)
    for (const d of box.draws) items.push({ ...d, x: d.x + x, y: d.y + y })
    for (let i = box.kids.length - 1; i >= 0; i--) {
      const kid = box.kids[i]
      stack.push({ box: kid.box, x: x + kid.x, y: y + kid.y })
    }
  }
  return items
}

type Read = { font: MathFont; fontSize: number; display?: boolean; settings: MathSettings; parts: boolean; unitsPerPoint: number; width?: number }

const positive = (n: unknown): n is number => typeof n === 'number' && Number.isFinite(n) && n > 0

/** Reads and checks every option once, into plain values. Throws only from a caller's accessor. */
function readOptions(options: LayoutOptions): Read | LayoutRefusal {
  const refuse = (detail: string): LayoutRefusal => ({ refused: true, reason: 'invalid-option', detail })
  if (options === null || typeof options !== 'object') return refuse('options must be an object')
  const { font, fontSize, display, settings, parts, unitsPerPoint, width } = options
  if (!isLoadedFont(font)) return refuse('font is not a MathFont returned by loadFont')
  if (typeof fontSize !== 'number' || !Number.isFinite(fontSize) || fontSize <= 0) return refuse(`fontSize ${String(fontSize)}`)
  if (display !== undefined && typeof display !== 'boolean') return refuse('display must be a boolean')
  if (parts !== undefined && typeof parts !== 'boolean') return refuse('parts must be a boolean')
  if (unitsPerPoint !== undefined && !positive(unitsPerPoint)) return refuse(`unitsPerPoint ${String(unitsPerPoint)}`)
  if (width !== undefined && !positive(width)) return refuse(`width ${String(width)}`)
  let checked: MathSettings = DEFAULT_MATH_SETTINGS
  if (settings !== undefined) {
    const error = settingsError(settings)
    if (error) return refuse(error)
    checked = { ...settings }
  }
  const c = font.constants
  const smallest = (fontSize * Math.min(100, c.ScriptPercentScaleDown || 100, c.ScriptScriptPercentScaleDown || 100)) / 100 / font.unitsPerEm
  if (!(smallest > 0) || !Number.isFinite((fontSize * 100) / font.unitsPerEm)) return refuse(`fontSize ${fontSize} gives no usable scale`)
  return { font, fontSize, display, settings: checked, parts: parts === true, unitsPerPoint: unitsPerPoint ?? 1, width }
}

/**
 * Places unbroken display lines within the width by jc (plan ruling 13). With dispDef off, jc is undefined and the
 * margins are ignored: those lines start at 0 and the paragraph decides.
 */
function placeLines(lines: MathBox[], jc: MathTree['jc'], width: number, ctx: Ctx): void {
  const s = ctx.settings
  const use = s.dispDef && jc !== undefined
  let left = use ? ctx.twips(s.lMargin) : 0
  const right = use ? ctx.twips(s.rMargin) : 0
  if (width - left - right <= 0) left = 0
  const avail = Math.max(0, width - left - right)
  const widest = Math.max(0, ...lines.map(l => l.width))
  for (const line of lines) {
    switch (jc) {
      case 'left': line.x = left; break
      case 'right': line.x = width - right - line.width; break
      case 'center': line.x = left + (avail - line.width) / 2; break
      case 'centerGroup': line.x = left + (avail - widest) / 2; break
      default: line.x = 0
    }
  }
}

/** True when every number a caller will draw with is finite (a huge fontSize can overflow sums). */
function finiteBox(box: MathBox): boolean {
  if (![box.width, box.ascent, box.descent].every(Number.isFinite)) return false
  for (const i of box.items) {
    const ok = i.kind === 'glyph' ? Number.isFinite(i.x) && Number.isFinite(i.y) && i.scale > 0 && Number.isFinite(i.scale)
      : i.kind === 'line' ? [i.x, i.y, i.w, i.h, i.thickness].every(Number.isFinite)
        : [i.x, i.y, i.w, i.h].every(Number.isFinite)
    if (!ok) return false
  }
  return (box.parts ?? []).every(p => [p.x, p.y, p.width, p.ascent, p.descent].every(Number.isFinite))
}

/** The x of each break opportunity on a placed row (kids are one per atom). */
function breakXs(row: Box, opportunities: Opportunity[]): number[] {
  return opportunities.map(o => (o.kind === 'before' ? row.kids[o.index].x : row.kids[o.index].x + row.kids[o.index].box.width))
}

/**
 * A display equation as one or more lines (plan ruling 14). Without a width it is one line with its break
 * opportunities; with one, lines are filled greedily between the margins and placed: the first at lMargin,
 * continuations at lMargin + wrapIndent (or right-aligned with wrapRight, or under the alnAt-th operator of the first
 * line after a manual break). A single line is left for jc placement.
 */
function displayLines(engine: Layout, eq: MathRow, style: Style, equation: number, width: number | undefined, finish: (box: Box, equation: number) => MathBox): MathBox[] {
  const ctx = engine.ctx
  const s = ctx.settings
  const minus = ctx.font.glyphForCodePoint(MINUS)
  const atoms = engine.atoms(eq, style)
  const row = engine.place(atoms, style)
  const opportunities = breakOpportunities(atoms, s, minus)
  const whole = (): MathBox[] => {
    const line = finish(row, equation)
    line.breaks = breakXs(row, opportunities)
    return [line]
  }
  if (width === undefined || atoms.length === 0) return whole()
  let left = s.dispDef ? ctx.twips(s.lMargin) : 0
  const right = s.dispDef ? ctx.twips(s.rMargin) : 0
  if (width - left - right <= 0) left = 0
  const indent = s.dispDef ? ctx.twips(s.wrapIndent) : 0
  // With dispDef off the paragraph places continuations (Word): no indent and no right alignment.
  const wrapRight = s.dispDef && s.wrapRight
  const rowClasses = resolveBins(atoms.map(a => a.box.edges ?? { left: a.box.cls, right: a.box.cls }))
  // Under brkBin=repeat a minus is written by brkBinSub: its first character ends the line, the second starts the next.
  const operator = (o: Opportunity, end: boolean): Box => {
    const atom = atoms[o.index].box
    if (!o.minus || o.kind !== 'repeat') return atom
    const ch = s.brkBinSub[end ? 0 : 1] === '+' ? 0x2b : MINUS
    if (ch === MINUS) return atom
    const box = ctx.glyphBox(ctx.glyphId(ch), style)
    box.cls = 'bin'
    return box
  }
  /** The atoms of line n as it is placed, with its substituted and edge operators. */
  const lineAtomsOf = (spec: LineSpec, n: number): Atom[] => {
    const lineAtoms = atoms.slice(spec.from, spec.to)
    if (spec.brokenBy && spec.brokenBy.kind !== 'before') lineAtoms[lineAtoms.length - 1] = { ...lineAtoms[lineAtoms.length - 1], box: operator(spec.brokenBy, true) }
    if (spec.lead) lineAtoms.unshift({ ...atoms[spec.lead.index], box: operator(spec.lead, false) })
    // A binary operator that starts a continuation line stays binary on its right (Word), where TeX's Rule 5 would
    // make it ordinary for lack of a left operand.
    const leadIndex = spec.lead ? spec.lead.index : spec.from
    if (n > 0 && rowClasses[leadIndex].left === 'bin') lineAtoms[0] = { ...lineAtoms[0], box: { ...lineAtoms[0].box, edges: { left: 'ord', right: 'bin' } } }
    // Likewise one that ends a line keeps its binary space on its left.
    const last = lineAtoms.length - 1
    if (spec.brokenBy && spec.brokenBy.kind !== 'before' && rowClasses[spec.brokenBy.index].left === 'bin') lineAtoms[last] = { ...lineAtoms[last], box: { ...lineAtoms[last].box, edges: { left: 'bin', right: 'ord' } } }
    return lineAtoms
  }
  // The first line, placed once as soon as the fill has chosen it: alnAt aligns under its operators (1-based,
  // relations and binary operators of the row itself, classified on the whole row: an operator that ends the first
  // line is still an operator there), and the fill needs those x to measure an aligned continuation.
  let first: { spec: LineSpec; atoms: Atom[]; box: Box; operatorXs: number[] } | undefined
  const firstLine = (spec: LineSpec) => {
    if (first?.spec !== spec) {
      const lineAtoms = lineAtomsOf(spec, 0)
      const box = engine.place(lineAtoms, style)
      const operatorXs = lineAtoms.flatMap((a, i) => {
        const k = spec.from + i
        return a.top && (rowClasses[k].left === 'rel' || rowClasses[k].left === 'bin') ? [box.kids[i].x] : []
      })
      first = { spec, atoms: lineAtoms, box, operatorXs }
    }
    return first
  }
  /** x (from left) of line n when it is placed under the alnAt-th operator of the first line, else undefined. */
  const alignedX = (n: number, lines: readonly LineSpec[]) => {
    const by = n > 0 ? lines[n - 1].brokenBy : undefined
    return by?.forced && by.alnAt !== undefined ? firstLine(lines[0]).operatorXs[by.alnAt - 1] : undefined
  }
  // A continuation is filled against the width left after its offset: the alnAt alignment, else the indent.
  const avail = (n: number, lines: readonly LineSpec[]) => Math.max(0, width - left - right - (alignedX(n, lines) ?? (n > 0 && !wrapRight ? indent : 0)))
  // The fill measures each line as it will be placed: a repeated operator adds its width and the space after it; a
  // rewritten end operator changes by its width difference; edge operators keep their binary spacing (above).
  const kid = (i: number) => row.kids[i]
  const after = (i: number) => (i + 1 < atoms.length ? kid(i + 1).x - (kid(i).x + kid(i).box.width) : 0)
  const specs = fillLines(atoms.length, opportunities, i => kid(i).x, i => kid(i).x + kid(i).box.width,
    o => operator(o, false).width + after(o.index), avail, units => ctx.spend(units), o => (o.kind === 'before' ? 0 : operator(o, true).width - atoms[o.index].box.width))
  if (specs.length === 1) return whole()
  const placed = specs.map((spec, n) => {
    const { atoms: lineAtoms, box } = n === 0 ? firstLine(spec) : { atoms: lineAtomsOf(spec, n), box: undefined }
    const placedBox = box ?? engine.place(lineAtoms, style)
    const line = finish(placedBox, equation)
    line.breaks = breakXs(placedBox, breakOpportunities(lineAtoms, s, minus))
    return line
  })
  placed.forEach((line, i) => {
    const aligned = alignedX(i, specs)
    if (i === 0) line.x = left
    else if (aligned !== undefined) line.x = left + aligned
    else if (wrapRight) line.x = width - right - line.width
    else line.x = left + indent
  })
  return placed
}

export function layout(tree: MathTree, options: LayoutOptions): MathLayout | LayoutRefusal {
  let read: Read | LayoutRefusal
  try {
    read = readOptions(options)
  } catch (error) {
    return { refused: true, reason: 'invalid-option', detail: `options could not be read: ${error instanceof Error ? error.message : String(error)}` }
  }
  if ('refused' in read) return read
  if (tree === null || typeof tree !== 'object' || !Array.isArray(tree.equations)) return { refused: true, reason: 'invalid-option', detail: 'tree is not a MathTree' }
  const { font, fontSize } = read
  const display = read.display ?? tree.kind === 'oMathPara'
  const ctx = new Ctx(font, fontSize, read.settings, read.parts, read.unitsPerPoint)
  const engine = new Layout(ctx)
  const style: Style = { level: 0, display, cramped: false, ...(display ? { block: true } : {}) }
  try {
    // Justification is a display notion: an inline equation keeps the tree's jc as parsed (normally absent).
    const jc = display ? tree.jc ?? (read.settings.dispDef ? read.settings.defJc : undefined) : tree.jc
    let emitted = 0
    const finish = (box: Box, equation: number): MathBox => {
      const out: MathBox = { width: box.width, ascent: box.ascent, descent: box.descent, items: flatten(box, emitted), font, equation }
      emitted += out.items.length
      if (ctx.wantParts) out.parts = box.parts
      if (!finiteBox(out)) throw new LayoutError('invalid-option', `fontSize ${fontSize} gives non-finite geometry`)
      return out
    }
    const lines: MathBox[] = []
    const unbroken: MathBox[] = []
    tree.equations.forEach((eq, equation) => {
      if (!display) {
        lines.push(finish(engine.row(eq, style), equation))
        return
      }
      const broken = displayLines(engine, eq, style, equation, read.width, finish)
      if (broken.length === 1) unbroken.push(broken[0])
      lines.push(...broken)
    })
    if (display && read.width !== undefined) placeLines(unbroken, jc, read.width, ctx)
    // A unit conversion can overflow (a huge unitsPerPoint times a margin): never hand back a non-finite position.
    if (lines.some(l => l.x !== undefined && !Number.isFinite(l.x))) throw new LayoutError('invalid-option', `unitsPerPoint ${read.unitsPerPoint} gives non-finite placement`)
    return { display, jc, lines }
  } catch (error) {
    if (error instanceof LayoutError) return { refused: true, reason: error.reason, detail: error.detail }
    throw error
  }
}

export type { AtomClass }
