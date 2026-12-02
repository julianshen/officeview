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
import { attrs, getChild, getChildren, orderedChildren, textOf, type XmlNode } from '../core/xml'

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

/** Every `t` and `tab` below `node`, in document order, read with an explicit stack. */
function flat(node: XmlNode): string {
  let out = ''
  const stack: Array<[string, XmlNode]> = [['', node]]
  while (stack.length) {
    const [name, current] = stack.pop()!
    if (name === 't') { out += textOf(current); continue }
    if (name === 'tab') { out += '\t'; continue }
    if (name.endsWith('Pr')) continue
    const children = orderedChildren(current).filter(([child]) => child !== '#text')
    for (let i = children.length - 1; i >= 0; i--) stack.push(children[i])
  }
  return out
}

function children(node: XmlNode | undefined): Array<[string, XmlNode]> {
  return orderedChildren(node).filter(([name]) => name !== '#text' && !name.endsWith('Pr'))
}

function raw(node: XmlNode | undefined, depth: number): string {
  if (!node) return ''
  if (depth > OMML_TEXT_DEPTH_LIMIT) return flat(node)
  let out = ''
  for (const [name, child] of children(node)) out += element(name, child, depth + 1)
  return out
}

function element(name: string, node: XmlNode, depth: number): string {
  if (depth > OMML_TEXT_DEPTH_LIMIT) return flat(node)
  const part = (child: string) => raw(getChild(node, child), depth)
  const arg = (child: string) => wrap(part(child))
  switch (name) {
    case 'r': {
      let out = ''
      for (const [tag, child] of orderedChildren(node)) {
        if (tag === 't') out += textOf(child)
        else if (tag === 'tab') out += '\t'
      }
      return out
    }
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
      return open + getChildren(node, 'e').map(e => raw(e, depth)).join(separator) + close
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
    case 'm': return `■(${getChildren(node, 'mr').map(row => getChildren(row, 'e').map(e => raw(e, depth)).join('&')).join('@')})`
    case 'eqArr': return `█(${getChildren(node, 'e').map(e => raw(e, depth)).join('@')})`
    case 'phant': return flag(node, 'phantPr', 'show', true) ? part('e') : ''
    default: return raw(node, depth)
  }
}

/** The linear text of an `oMath` or `oMathPara` node; `''` when it has no text. Display equations are joined by `\n`. */
export function ommlLinearText(node: XmlNode): string {
  const equations = getChildren(node, 'oMath')
  if (equations.length) return equations.map(equation => raw(equation, 0)).join('\n')
  return raw(node, 0)
}
