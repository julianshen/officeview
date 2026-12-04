/**
 * OMML → MathTree (ECMA-376 Part 1 §22.1). Elements are recognised by namespace URI and local name. Anything the
 * tree cannot represent faithfully refuses with a reason instead of being flattened or guessed: a refused equation
 * falls back to its caller's text, while a misread one would be drawn confidently wrong.
 */
import { OMML_LIMITS } from './limits'
import type { MathNode, MathRow, MathTree, ParseRefusal, RunStyle, WordRunProps } from './tree'
import { A_NS, M_NS, W_NS } from './xml/names'
import type { OmmlNodeLike } from './xml/node'
import { XML_LIMITS, readXml } from './xml/read'

/** Every element ECMA-376 Part 1 §22.1.2 defines. */
const KNOWN_MATH = new Set(('acc accPr aln alnScr argPr argSz bar barPr baseJc begChr borderBox borderBoxPr box boxPr brk brkBin brkBinSub ' +
  'cGp cGpRule chr count cSp ctrlPr d defJc deg degHide den diff dispDef dPr e endChr eqArr eqArrPr f fName fPr func funcPr groupChr ' +
  'groupChrPr grow hideBot hideLeft hideRight hideTop interSp intLim intraSp jc lim limLoc limLow limLowPr limUpp limUppPr lit lMargin ' +
  'm mathFont mathPr maxDist mc mcJc mcPr mcs mPr mr nary naryLim naryPr noBreak nor num objDist oMath oMathPara oMathParaPr opEmu ' +
  'phant phantPr plcHide pos postSp preSp r rad radPr rMargin rPr rSp rSpRule scr sepChr show shp smallFrac sPre sPrePr sSub sSubPr ' +
  'sSubSup sSubSupPr sSup sSupPr strikeBLTR strikeH strikeTLBR strikeV sty sub subHide sup supHide t transp type vertJc wrapIndent ' +
  'wrapRight zeroAsc zeroDesc zeroWid').split(' '))

/** Word markers that carry no content: allowed anywhere and ignored. */
const IGNORED_WORD = new Set(['bookmarkStart', 'bookmarkEnd', 'proofErr', 'permStart', 'permEnd', 'commentRangeStart', 'commentRangeEnd'])
/** Word run content that a math run cannot show faithfully. */
const UNSUPPORTED_RUN = new Set(['br', 'cr', 'drawing', 'object', 'pict', 'fldChar', 'instrText', 'footnoteReference', 'endnoteReference'])

class Refused {
  constructor(readonly reason: string, readonly detail: string) {}
}

function refuse(reason: string, detail: string): never {
  throw new Refused(reason, detail)
}

type Ns = 'm' | 'w' | 'a' | 'other'

function nsOf(node: OmmlNodeLike): Ns {
  const uri = node.namespaceURI ?? ''
  if (M_NS.includes(uri)) return 'm'
  if (W_NS.includes(uri)) return 'w'
  if (A_NS.includes(uri)) return 'a'
  return 'other'
}

function label(node: OmmlNodeLike): string {
  const ns = nsOf(node)
  return `${ns === 'other' ? `{${node.namespaceURI ?? ''}}` : `${ns}:`}${node.localName ?? ''}`
}

function children(node: OmmlNodeLike): OmmlNodeLike[] {
  return Array.from(node.childNodes ?? [])
}

function attr(node: OmmlNodeLike, uris: readonly string[], name: string): string | null {
  for (const uri of uris) {
    const value = node.getAttributeNS?.(uri, name)
    if (value != null) return value
  }
  return null
}

const isText = (node: OmmlNodeLike) => node.nodeType === 3 || node.nodeType === 4

/** Text of a text-bearing element (`m:t`, `w:t`): its text and CDATA children. */
function textContent(node: OmmlNodeLike): string {
  let out = ''
  for (const child of children(node)) if (isText(child)) out += child.nodeValue ?? ''
  return out
}

const ON = ['1', 'on', 'true']
const OFF = ['0', 'off', 'false']

/** Property readers over one `…Pr` element. */
class Props {
  private readonly byName = new Map<string, OmmlNodeLike>()

  constructor(pr: OmmlNodeLike | undefined) {
    for (const child of pr ? children(pr) : []) {
      if (child.nodeType !== 1 || nsOf(child) !== 'm') continue
      const name = child.localName ?? ''
      if (!KNOWN_MATH.has(name)) refuse('unknown-element', `${label(child)} in ${label(pr!)}`)
      if (!this.byName.has(name)) this.byName.set(name, child)
    }
  }

  get(name: string): OmmlNodeLike | undefined {
    return this.byName.get(name)
  }

  onOff(name: string, absent: boolean): boolean {
    const node = this.byName.get(name)
    if (!node) return absent
    const value = attr(node, M_NS, 'val')
    if (value === null || ON.includes(value)) return true
    if (OFF.includes(value)) return false
    return refuse('invalid-property', `m:${name} val="${value}"`)
  }

  choice<T extends string>(name: string, allowed: readonly T[], absent: T, noVal: T = absent): T {
    const node = this.byName.get(name)
    if (!node) return absent
    const value = attr(node, M_NS, 'val')
    if (value === null) return noVal
    if ((allowed as readonly string[]).includes(value)) return value as T
    return refuse('invalid-property', `m:${name} val="${value}"`)
  }

  optionalChoice<T extends string>(name: string, allowed: readonly T[]): T | undefined {
    return this.byName.has(name) ? this.choice(name, allowed, allowed[0]) : undefined
  }

  /** A character property: absent → `absent`; present without `val` → '' (the character is absent). */
  char(name: string, absent: string): string {
    const node = this.byName.get(name)
    if (!node) return absent
    return attr(node, M_NS, 'val') ?? ''
  }

  int(name: string, absent: number): number {
    const node = this.byName.get(name)
    const value = node ? attr(node, M_NS, 'val') : null
    if (value === null) return absent
    if (/^-?\d{1,9}$/.test(value)) return Number(value)
    return refuse('invalid-property', `m:${name} val="${value}"`)
  }

  brk(): { alnAt?: number } | undefined {
    const node = this.byName.get('brk')
    if (!node) return undefined
    const value = attr(node, M_NS, 'alnAt')
    if (value === null) return {}
    if (/^\d{1,3}$/.test(value)) return { alnAt: Number(value) }
    return refuse('invalid-property', `m:brk alnAt="${value}"`)
  }
}

const SCR = ['roman', 'script', 'fraktur', 'double-struck', 'sans-serif', 'monospace'] as const
const STY = ['p', 'b', 'i', 'bi'] as const
const TOP_BOT = ['top', 'bot'] as const
const Y_ALIGN = ['top', 'center', 'bottom'] as const

function runStyle(pr: OmmlNodeLike | undefined): RunStyle {
  const props = new Props(pr)
  const style: RunStyle = { scr: props.choice('scr', SCR, 'roman'), nor: props.onOff('nor', false), lit: props.onOff('lit', false), aln: props.onOff('aln', false) }
  const sty = props.optionalChoice('sty', STY)
  if (sty) style.sty = sty
  const brk = props.brk()
  if (brk) style.brk = brk
  return style
}

/** A Word on/off property (`w:b`, `w:i`): absent → undefined; no `w:val` → on. */
function wordOnOff(node: OmmlNodeLike | undefined): boolean | undefined {
  if (!node) return undefined
  const value = attr(node, W_NS, 'val')
  if (value === null || ON.includes(value)) return true
  if (OFF.includes(value)) return false
  return undefined
}

function wordProps(rPr: OmmlNodeLike | undefined): WordRunProps {
  const props: WordRunProps = {}
  const byName = new Map<string, OmmlNodeLike>()
  for (const child of rPr ? children(rPr) : []) if (child.nodeType === 1 && nsOf(child) === 'w' && !byName.has(child.localName ?? '')) byName.set(child.localName ?? '', child)
  const font = byName.get('rFonts') && attr(byName.get('rFonts')!, W_NS, 'ascii')
  if (font) props.font = font
  const bold = wordOnOff(byName.get('b'))
  if (bold !== undefined) props.bold = bold
  const italic = wordOnOff(byName.get('i'))
  if (italic !== undefined) props.italic = italic
  const size = byName.get('sz') && attr(byName.get('sz')!, W_NS, 'val')
  if (size && /^\d{1,5}$/.test(size)) props.sizeHalfPt = Number(size)
  const color = byName.get('color') && attr(byName.get('color')!, W_NS, 'val')
  if (color) props.color = color
  return props
}

/** `w:sym` as text. A private-use symbol-font code point cannot be mapped to Unicode, so it refuses. */
function symbol(node: OmmlNodeLike): string {
  const value = attr(node, W_NS, 'char') ?? ''
  const cp = /^[0-9a-fA-F]{1,6}$/.test(value) ? parseInt(value, 16) : NaN
  if (!Number.isInteger(cp) || cp === 0 || cp > 0x10ffff || (cp >= 0xd800 && cp <= 0xdfff)) refuse('unsupported-run-content', `w:sym char="${value}"`)
  if (cp >= 0xf000 && cp <= 0xf0ff) refuse('symbol-font', `w:sym char="${value}" font="${attr(node, W_NS, 'font') ?? ''}"`)
  return String.fromCodePoint(cp)
}

class Parser {
  private nodes = 0
  private text = 0

  /** Every element visit goes through here, so depth is checked before any recursion. */
  private enter(depth: number): void {
    if (depth > XML_LIMITS.depth) refuse('xml-depth', `element nesting deeper than ${XML_LIMITS.depth}`)
  }

  private count(): void {
    if (++this.nodes > OMML_LIMITS.nodes) refuse('too-many-nodes', `more than ${OMML_LIMITS.nodes} math nodes`)
  }

  private addText(text: string): string {
    this.text += text.length
    if (this.text > OMML_LIMITS.textLength) refuse('text-too-long', `more than ${OMML_LIMITS.textLength} code units of text`)
    return text
  }

  tree(root: OmmlNodeLike): MathTree {
    this.enter(1)
    const name = root.nodeType === 1 && nsOf(root) === 'm' ? root.localName : undefined
    if (name === 'oMath') return { kind: 'oMath', equations: [this.row(root, 1, 0)] }
    if (name !== 'oMathPara') return refuse('not-math', `root is ${root.nodeType === 1 ? label(root) : `node type ${root.nodeType}`}`)
    const equations: MathRow[] = []
    let jc: MathTree['jc']
    for (const child of children(root)) {
      if (this.skippable(child, root)) continue
      this.enter(2)
      if (nsOf(child) === 'm' && child.localName === 'oMath') equations.push(this.row(child, 2, 0))
      else if (nsOf(child) === 'm' && child.localName === 'oMathParaPr') {
        const props = new Props(child)
        jc = props.get('jc') ? props.choice('jc', ['left', 'right', 'center', 'centerGroup'] as const, 'centerGroup') : undefined
      } else this.misplaced(child, root)
    }
    return jc ? { kind: 'oMathPara', jc, equations } : { kind: 'oMathPara', equations }
  }

  /** Whitespace text, comments and ignorable Word markers. Non-whitespace text outside a run refuses. */
  private skippable(child: OmmlNodeLike, parent: OmmlNodeLike): boolean {
    if (isText(child)) {
      if (/^[ \t\r\n]*$/.test(child.nodeValue ?? '')) return true
      return refuse('foreign-element', `text outside a run in ${label(parent)}`)
    }
    if (child.nodeType !== 1) return true
    return nsOf(child) === 'w' && IGNORED_WORD.has(child.localName ?? '')
  }

  private misplaced(child: OmmlNodeLike, parent: OmmlNodeLike): never {
    const ns = nsOf(child)
    if (ns === 'm') return refuse('unknown-element', KNOWN_MATH.has(child.localName ?? '') ? `${label(child)} is not allowed in ${label(parent)}` : `${label(child)} is not an Office Math element`)
    return refuse('foreign-element', `${label(child)} in ${label(parent)}`)
  }

  /** The content of an argument or equation: runs and structures. */
  private row(container: OmmlNodeLike, depth: number, mathDepth: number): MathRow {
    const out: MathRow = []
    this.rowInto(out, container, depth, mathDepth)
    return out
  }

  private rowInto(out: MathRow, container: OmmlNodeLike, depth: number, mathDepth: number): void {
    for (const child of children(container)) {
      if (this.skippable(child, container)) continue
      this.enter(depth + 1)
      const name = child.localName ?? ''
      const ns = nsOf(child)
      if (ns === 'm') {
        if (name === 'r') out.push(this.mathRun(child, depth + 1))
        else if (name === 'argPr' || name === 'ctrlPr') continue
        else if (STRUCTURES.has(name)) out.push(this.structure(child, depth + 1, mathDepth + 1))
        else this.misplaced(child, container)
      } else if (ns === 'w') {
        if (name === 'r') out.push(this.wordRun(child, depth + 1))
        else if (name === 'ins' || name === 'moveTo') this.rowInto(out, child, depth + 1, mathDepth)
        else if (name === 'del' || name === 'moveFrom') continue
        else this.misplaced(child, container)
      } else this.misplaced(child, container)
    }
  }

  /** Text a run-content element contributes; `null` when hidden; refuses content a math run cannot show. */
  private runToken(child: OmmlNodeLike, run: OmmlNodeLike): string | null {
    const name = child.localName ?? ''
    if (nsOf(child) !== 'w') return this.misplaced(child, run)
    switch (name) {
      case 't': return textContent(child)
      case 'tab': return '\t'
      case 'sym': return symbol(child)
      case 'noBreakHyphen': return '‑'
      case 'softHyphen': return ''
      case 'delText': return null
      default:
        if (UNSUPPORTED_RUN.has(name)) return refuse('unsupported-run-content', `w:${name} in ${label(run)}`)
        return this.misplaced(child, run)
    }
  }

  private mathRun(run: OmmlNodeLike, depth: number): MathNode {
    this.count()
    let text = ''
    let rPr: OmmlNodeLike | undefined
    for (const child of children(run)) {
      if (this.skippable(child, run)) continue
      this.enter(depth + 1)
      const ns = nsOf(child)
      if (ns === 'm' && child.localName === 't') text += textContent(child)
      else if (ns === 'm' && child.localName === 'rPr') rPr ??= child
      else if ((ns === 'w' || ns === 'a') && child.localName === 'rPr') continue
      else text += this.runToken(child, run) ?? ''
    }
    return { kind: 'run', text: this.addText(text), style: runStyle(rPr) }
  }

  private wordRun(run: OmmlNodeLike, depth: number): MathNode {
    this.count()
    let text = ''
    let rPr: OmmlNodeLike | undefined
    for (const child of children(run)) {
      if (this.skippable(child, run)) continue
      this.enter(depth + 1)
      if (nsOf(child) === 'w' && child.localName === 'rPr') rPr ??= child
      else text += this.runToken(child, run) ?? ''
    }
    return { kind: 'run', text: this.addText(text), style: runStyle(undefined), word: wordProps(rPr) }
  }

  /**
   * Splits a structure's children into its property element and named argument slots. A missing required slot is
   * `missing-argument`; a repeated single slot, or any other math element, is `unknown-element`.
   */
  private slots(node: OmmlNodeLike, depth: number, prName: string | null, allowed: readonly string[]): { props: Props; slots: Map<string, OmmlNodeLike[]> } {
    let pr: OmmlNodeLike | undefined
    const slots = new Map<string, OmmlNodeLike[]>(allowed.map(name => [name, []]))
    for (const child of children(node)) {
      if (this.skippable(child, node)) continue
      this.enter(depth + 1)
      const name = child.localName ?? ''
      if (nsOf(child) === 'm' && name === prName && !pr) pr = child
      else if (nsOf(child) === 'm' && slots.has(name)) slots.get(name)!.push(child)
      else if (nsOf(child) === 'm' && name === 'ctrlPr') continue
      else this.misplaced(child, node)
    }
    return { props: new Props(pr), slots }
  }

  private structure(node: OmmlNodeLike, depth: number, mathDepth: number): MathNode {
    if (mathDepth > OMML_LIMITS.mathDepth) refuse('math-depth', `math structures nested deeper than ${OMML_LIMITS.mathDepth}`)
    this.count()
    const kind = node.localName as string
    const spec = STRUCTURE_SLOTS[kind]
    const { props, slots } = this.slots(node, depth, `${kind}Pr`, spec)
    const one = (name: string): MathRow => {
      const found = slots.get(name)!
      if (!found.length) refuse('missing-argument', `${label(node)} has no m:${name}`)
      if (found.length > 1) refuse('unknown-element', `${label(node)} has more than one m:${name}`)
      return this.row(found[0], depth + 1, mathDepth)
    }
    const many = (name: string): OmmlNodeLike[] => {
      const found = slots.get(name)!
      if (!found.length) refuse('missing-argument', `${label(node)} has no m:${name}`)
      return found
    }
    switch (kind) {
      case 'f': return { kind: 'frac', type: props.choice('type', ['bar', 'skw', 'lin', 'noBar'] as const, 'bar'), num: one('num'), den: one('den') }
      case 'sSup': return { kind: 'sSup', base: one('e'), sup: one('sup') }
      case 'sSub': return { kind: 'sSub', base: one('e'), sub: one('sub') }
      case 'sSubSup': return { kind: 'sSubSup', alnScr: props.onOff('alnScr', false), base: one('e'), sub: one('sub'), sup: one('sup') }
      case 'sPre': return { kind: 'sPre', sub: one('sub'), sup: one('sup'), base: one('e') }
      case 'rad': return { kind: 'rad', degHide: props.onOff('degHide', false), deg: one('deg'), base: one('e') }
      case 'd': return {
        kind: 'd', begChr: props.char('begChr', '('), sepChr: props.char('sepChr', '|'), endChr: props.char('endChr', ')'),
        grow: props.onOff('grow', true), shp: props.choice('shp', ['centered', 'match'] as const, 'centered'),
        items: many('e').map(e => this.row(e, depth + 1, mathDepth)),
      }
      case 'nary': {
        const limLoc = props.optionalChoice('limLoc', ['undOvr', 'subSup'] as const)
        return {
          kind: 'nary', chr: props.char('chr', '∫'), ...(limLoc ? { limLoc } : { limLoc: undefined }), grow: props.onOff('grow', false),
          subHide: props.onOff('subHide', false), supHide: props.onOff('supHide', false), sub: one('sub'), sup: one('sup'), base: one('e'),
        }
      }
      case 'func': return { kind: 'func', name: one('fName'), base: one('e') }
      case 'acc': return { kind: 'acc', chr: props.char('chr', '̂'), base: one('e') }
      case 'bar': return { kind: 'bar', pos: props.choice('pos', TOP_BOT, 'bot'), base: one('e') }
      case 'box': {
        const brk = props.brk()
        return {
          kind: 'box', opEmu: props.onOff('opEmu', false), noBreak: props.onOff('noBreak', false), diff: props.onOff('diff', false),
          aln: props.onOff('aln', false), ...(brk ? { brk } : {}), base: one('e'),
        }
      }
      case 'borderBox': return {
        kind: 'borderBox', hideTop: props.onOff('hideTop', false), hideBot: props.onOff('hideBot', false), hideLeft: props.onOff('hideLeft', false),
        hideRight: props.onOff('hideRight', false), strikeH: props.onOff('strikeH', false), strikeV: props.onOff('strikeV', false),
        strikeBLTR: props.onOff('strikeBLTR', false), strikeTLBR: props.onOff('strikeTLBR', false), base: one('e'),
      }
      case 'groupChr': return {
        kind: 'groupChr', chr: props.char('chr', '⏟'), pos: props.choice('pos', TOP_BOT, 'bot'),
        vertJc: props.choice('vertJc', TOP_BOT, 'top', 'bot'), base: one('e'),
      }
      case 'limLow': case 'limUpp': return { kind, base: one('e'), lim: one('lim') }
      case 'm': return this.matrix(props, many('mr'), depth, mathDepth)
      case 'eqArr': {
        const rows = many('e')
        if (rows.length > OMML_LIMITS.eqArrRows) refuse('eqarr-too-large', `${rows.length} rows`)
        return {
          kind: 'eqArr', baseJc: props.choice('baseJc', Y_ALIGN, 'center'), maxDist: props.onOff('maxDist', false), objDist: props.onOff('objDist', false),
          rSpRule: props.int('rSpRule', 0), rSp: props.int('rSp', 0), rows: rows.map(e => this.row(e, depth + 1, mathDepth)),
        }
      }
      case 'phant': return {
        kind: 'phant', show: props.onOff('show', true), zeroWid: props.onOff('zeroWid', false), zeroAsc: props.onOff('zeroAsc', false),
        zeroDesc: props.onOff('zeroDesc', false), transp: props.onOff('transp', false), base: one('e'),
      }
    }
    return refuse('unknown-element', label(node))
  }

  private matrix(props: Props, rowNodes: OmmlNodeLike[], depth: number, mathDepth: number): MathNode {
    if (rowNodes.length > OMML_LIMITS.matrixRows) refuse('matrix-too-large', `${rowNodes.length} rows`)
    const cellRows = rowNodes.map(mr => {
      const cells = this.slots(mr, depth + 1, null, ['e']).slots.get('e')!
      if (!cells.length) refuse('missing-argument', `${label(mr)} has no m:e`)
      if (cells.length > OMML_LIMITS.matrixColumns) refuse('matrix-too-large', `${cells.length} columns`)
      return cells
    })
    const cellCount = cellRows.reduce((sum, cells) => sum + cells.length, 0)
    if (cellCount > OMML_LIMITS.matrixCells) refuse('matrix-too-large', `${cellCount} cells`)
    const columns: { count: number; mcJc: 'left' | 'center' | 'right' }[] = []
    const mcs = props.get('mcs')
    for (const mc of mcs ? children(mcs) : []) {
      if (mc.nodeType !== 1 || nsOf(mc) !== 'm') continue
      if (mc.localName !== 'mc') this.misplaced(mc, mcs!)
      const mcPr = children(mc).find(child => child.nodeType === 1 && nsOf(child) === 'm' && child.localName === 'mcPr')
      const column = new Props(mcPr)
      columns.push({ count: column.int('count', 1), mcJc: column.choice('mcJc', ['left', 'center', 'right'] as const, 'center') })
    }
    return {
      kind: 'm', baseJc: props.choice('baseJc', Y_ALIGN, 'center'), plcHide: props.onOff('plcHide', false),
      rSpRule: props.int('rSpRule', 0), rSp: props.int('rSp', 0), cGpRule: props.int('cGpRule', 0), cGp: props.int('cGp', 0), cSp: props.int('cSp', 0),
      columns, rows: cellRows.map(cells => cells.map(e => this.row(e, depth + 2, mathDepth))),
    }
  }
}

const STRUCTURE_SLOTS: Record<string, readonly string[]> = {
  acc: ['e'], bar: ['e'], box: ['e'], borderBox: ['e'], d: ['e'], eqArr: ['e'], f: ['num', 'den'], func: ['fName', 'e'],
  groupChr: ['e'], limLow: ['e', 'lim'], limUpp: ['e', 'lim'], m: ['mr'], nary: ['sub', 'sup', 'e'], phant: ['e'],
  rad: ['deg', 'e'], sPre: ['sub', 'sup', 'e'], sSub: ['e', 'sub'], sSubSup: ['e', 'sub', 'sup'], sSup: ['e', 'sup'],
}
const STRUCTURES = new Set(Object.keys(STRUCTURE_SLOTS))

/** Parses an `m:oMath` or `m:oMathPara` (string or node) into a MathTree, or refuses with a reason. Never throws. */
export function parse(input: string | OmmlNodeLike): MathTree | ParseRefusal {
  let root: OmmlNodeLike
  if (typeof input === 'string') {
    const read = readXml(input)
    if ('refused' in read) return read
    root = read
  } else root = input
  try {
    return new Parser().tree(root)
  } catch (error) {
    if (error instanceof Refused) return { refused: true, reason: error.reason, detail: error.detail }
    throw error
  }
}
