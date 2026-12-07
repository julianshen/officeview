/**
 * Linear text for an Office Math (OMML) equation, close to UnicodeMath: `E=mc^2`, `(a+b)/c`, `∑_(i=1)^n i`.
 * Word paragraphs show it in place of the equation until equations are drawn (spec
 * docs/superpowers/specs/2026-12-02-omml-equations-design.md, stage 0). Search, copy and screen readers read it.
 *
 * An argument is wrapped in parentheses unless its text is a single code point. Elements this file does not know
 * contribute their children's text in order; property elements (`…Pr`) never contribute. Past
 * OMML_TEXT_DEPTH_LIMIT nested elements the rest of the subtree is read flat, without recursion, so hostile nesting
 * stays bounded and keeps its text.
 */
import { attrs, getChild, getChildren, orderedChildren, orderedElementNamespaceUri, textOf, type XmlNode } from '../core/xml'

export const OMML_TEXT_DEPTH_LIMIT = 64

const OFF = new Set(['0', 'off', 'false'])

/** The `val` of a property child, or `fallback` when the child or its value is absent. An empty `val` stays empty. */
function prop(node: XmlNode | undefined, pr: string, name: string, fallback: string): string {
  const value = attrs(getChild(getChild(node, pr), name)).val
  return value === undefined ? fallback : String(value)
}

/** An OOXML on/off property: absent → `fallback`; present with no `val` → on; `0`, `off`, `false` → off. */
function flag(node: XmlNode | undefined, pr: string, name: string, fallback: boolean): boolean {
  const child = getChild(getChild(node, pr), name)
  if (!child) return fallback
  const value = attrs(child).val
  return value === undefined || !OFF.has(String(value))
}

function wrap(text: string): string {
  return [...text].length <= 1 ? text : `(${text})`
}

/** `w:sym` as text: its `char` hex code point, or `''` when invalid. */
export function symbolText(node: XmlNode): string {
  const value = attrs(node).char ?? ''
  const cp = /^[0-9a-f]{1,6}$/i.test(value) ? parseInt(value, 16) : NaN
  return Number.isInteger(cp) && cp <= 0x10ffff && !(cp >= 0xd800 && cp <= 0xdfff) ? String.fromCodePoint(cp) : ''
}

/** The text a leaf token contributes (math or Word run content), or undefined when `name` is not a token. */
function token(name: string, node: XmlNode): string | undefined {
  switch (name) {
    case 't': return textOf(node)
    case 'tab': return '\t'
    case 'br': case 'cr': return '\n'
    case 'sym': return symbolText(node)
    case 'noBreakHyphen': return '\u2011'
    case 'softHyphen': return ''
    default: return undefined
  }
}

/** Content that is not shown: tracked deletions and moves away, and a phantom whose `show` is off. */
function hidden(name: string, node: XmlNode): boolean {
  return name === 'del' || name === 'moveFrom' || name === 'delText' || (name === 'phant' && !flag(node, 'phantPr', 'show', true))
}

/**
 * How an equation is read. `stage0`: Word's linear text, which Word shows in place of an equation (a hidden n-ary
 * limit is still read). `shown`: only what the equation package draws (`m:subHide` / `m:supHide` / `m:degHide` drop
 * their part), for text recorded beside an equation drawn as paths.
 */
type Reading = 'stage0' | 'shown'

/** The parts of `node` a `shown` reading drops: an n-ary's hidden limits, a radical's hidden degree. */
function hiddenPart(reading: Reading, name: string, parent: XmlNode, child: string): boolean {
  if (reading !== 'shown') return false
  if (name === 'nary') return (child === 'sub' && flag(parent, 'naryPr', 'subHide', false)) || (child === 'sup' && flag(parent, 'naryPr', 'supHide', false))
  if (name === 'rad') return child === 'deg' && flag(parent, 'radPr', 'degHide', false)
  return false
}

/** The visible tokens below `node` (an element named `name`, or a container: `''`), in document order, read with an explicit stack. */
function flat(node: XmlNode, reading: Reading, name = ''): string {
  let out = ''
  const stack: Array<[string, XmlNode]> = [[name, node]]
  while (stack.length) {
    const [name, current] = stack.pop()!
    const text = token(name, current)
    if (text !== undefined) { out += text; continue }
    if (name.endsWith('Pr') || hidden(name, current)) continue
    const children = orderedChildren(current).filter(([child]) => child !== '#text' && !hiddenPart(reading, name, current, child))
    for (let i = children.length - 1; i >= 0; i--) stack.push(children[i])
  }
  return out
}

function children(node: XmlNode | undefined): Array<[string, XmlNode]> {
  return orderedChildren(node).filter(([name]) => name !== '#text' && !name.endsWith('Pr'))
}

function raw(node: XmlNode | undefined, depth: number, reading: Reading): string {
  if (!node) return ''
  if (depth > OMML_TEXT_DEPTH_LIMIT) return flat(node, reading)
  let out = ''
  for (const [name, child] of children(node)) out += element(name, child, depth + 1, reading)
  return out
}

function element(name: string, node: XmlNode, depth: number, reading: Reading): string {
  const text = token(name, node)
  if (text !== undefined) return text
  if (hidden(name, node)) return ''
  if (depth > OMML_TEXT_DEPTH_LIMIT) return flat(node, reading, name)
  const part = (child: string) => hiddenPart(reading, name, node, child) ? '' : raw(getChild(node, child), depth, reading)
  const arg = (child: string) => wrap(part(child))
  switch (name) {
    case 'f': {
      const type = prop(node, 'fPr', 'type', 'bar')
      return `${arg('num')}${type === 'noBar' ? '¦' : '/'}${arg('den')}`
    }
    case 'sSup': return `${arg('e')}^${arg('sup')}`
    case 'sSub': return `${arg('e')}_${arg('sub')}`
    case 'sSubSup': return `${arg('e')}_${arg('sub')}^${arg('sup')}`
    case 'sPre': return `_${arg('sub')}^${arg('sup')}${arg('e')}`
    case 'rad': {
      const degree = flag(node, 'radPr', 'degHide', false) ? '' : part('deg')
      return degree ? `√(${degree}&${part('e')})` : `√${arg('e')}`
    }
    case 'd': {
      const open = prop(node, 'dPr', 'begChr', '('), separator = prop(node, 'dPr', 'sepChr', '|'), close = prop(node, 'dPr', 'endChr', ')')
      return open + getChildren(node, 'e').map(e => raw(e, depth, reading)).join(separator) + close
    }
    case 'nary': {
      const sub = part('sub'), sup = part('sup')
      return `${prop(node, 'naryPr', 'chr', '∫')}${sub ? `_${wrap(sub)}` : ''}${sup ? `^${wrap(sup)}` : ''} ${part('e')}`
    }
    case 'func': return `${part('fName')} ${arg('e')}`
    case 'acc': return arg('e') + prop(node, 'accPr', 'chr', '̂')
    case 'bar': return arg('e') + (prop(node, 'barPr', 'pos', 'top') === 'bot' ? '̲' : '̅')
    case 'groupChr': return prop(node, 'groupChrPr', 'chr', '⏟') + arg('e')
    case 'limLow': return `${part('e')}┬${arg('lim')}`
    case 'limUpp': return `${part('e')}┴${arg('lim')}`
    case 'm': return `■(${getChildren(node, 'mr').map(row => getChildren(row, 'e').map(e => raw(e, depth, reading)).join('&')).join('@')})`
    case 'eqArr': return `█(${getChildren(node, 'e').map(e => raw(e, depth, reading)).join('@')})`
    case 'phant': return part('e')
    default: return raw(node, depth, reading)
  }
}

/** The linear text of an `oMath` or `oMathPara` node; `''` when it has no text. Display equations are joined by `\n`. */
export function ommlLinearText(node: XmlNode): string {
  return linearText(node, 'stage0')
}

function linearText(node: XmlNode, reading: Reading): string {
  const equations = getChildren(node, 'oMath')
  if (equations.length) return equations.map(equation => raw(equation, 0, reading)).join('\n')
  return raw(node, 0, reading)
}

/**
 * The letterlike symbols that stand in the holes of the Mathematical Alphanumeric Symbols block (script, fraktur and
 * double-struck letters Unicode had encoded before it, and italic h).
 */
const MATH_LETTERLIKE = new Set([0x210E, 0x212C, 0x2130, 0x2131, 0x210B, 0x2110, 0x2112, 0x2133, 0x211B, 0x212F, 0x210A, 0x2134,
  0x212D, 0x210C, 0x2111, 0x211C, 0x2128, 0x2102, 0x210D, 0x2115, 0x2119, 0x211A, 0x211D, 0x2124])

/** `text` with each Mathematical Alphanumeric Symbol (U+1D400–U+1D7FF, and the holes' letterlike symbols) as its plain letter or digit. */
function foldMathAlphanumerics(text: string): string {
  let out = ''
  for (const ch of text) {
    const cp = ch.codePointAt(0)!
    out += (cp >= 0x1D400 && cp <= 0x1D7FF) || MATH_LETTERLIKE.has(cp) ? ch.normalize('NFKC') : ch
  }
  return out
}

/**
 * The text recorded for an equation drawn as paths (search, copy, screen readers): its linear text with only what is
 * drawn, so a hidden n-ary limit or radical degree is not served, and with PowerPoint's and Excel's math letters
 * (𝑐𝑚, 𝑥) as plain letters and digits, so a search for "cm" finds them. The drawing reads the equation itself, never
 * this text. A Word equation shown as linear text (no `officeMath`, or refused) keeps `ommlLinearText`, which is what
 * is shown in its place.
 */
export function drawnEquationText(node: XmlNode): string {
  return foldMathAlphanumerics(linearText(node, 'shown'))
}

/**
 * `drawnEquationText` of a Word equation drawn as paths: its own `m:oMath`, the `equation`-th of its `m:oMathPara`
 * when it is a display equation (the parser's `DocxMath`), so each equation of a paragraph records its own text.
 */
export function wordDrawnEquationText(math: { node: XmlNode; display: boolean; equation: number }): string {
  const equation = math.display ? getChildren(math.node, 'oMath')[math.equation] : math.node
  return equation ? drawnEquationText(equation) : ''
}

/** The Office Math namespaces (ECMA-376 transitional and ISO strict). */
export const OFFICE_MATH_NS: ReadonlySet<string> = new Set(['http://schemas.openxmlformats.org/officeDocument/2006/math', 'http://purl.oclc.org/ooxml/officeDocument/math'])
const EQUATION_RPR_DEPTH_LIMIT = 128

/**
 * The equation's own run properties element: the first `rPr` outside the math namespace (Word's `w:rPr`, DrawingML's
 * `a:rPr`) under one of its `m:r` runs or its `m:ctrlPr`, in document order. A `m:rPr` (math properties, same local
 * name) is not one. Where the reader records no namespaces, an `rPr` holding `sty` or `scr` is the math one.
 */
export function equationRPr(equation: XmlNode): XmlNode | undefined {
  const ownRPr = (holder: XmlNode): XmlNode | undefined => getChildren(holder, 'rPr').find(rPr => {
    const uri = orderedElementNamespaceUri(rPr)
    return uri === undefined ? !getChildren(rPr, 'sty').length && !getChildren(rPr, 'scr').length : !OFFICE_MATH_NS.has(uri)
  })
  const first = (node: XmlNode, depth: number): XmlNode | undefined => {
    if (depth >= EQUATION_RPR_DEPTH_LIMIT) return undefined
    for (const [name, child] of orderedChildren(node)) {
      if (name === '#text') continue
      const rPr = name === 'r' || name === 'ctrlPr' ? ownRPr(child) : undefined
      if (rPr) return rPr
      if (name === 'r') continue
      const found = first(child, depth + 1)
      if (found) return found
    }
    return undefined
  }
  return first(equation, 0)
}
