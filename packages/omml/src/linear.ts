/**
 * Linear text for a MathTree, close to UnicodeMath (`E=mc^2`, `(a+b)/c`, `∑_(i=1)^n i`). It reproduces officeview's
 * stage 0 rules, so search, copy and screen-reader text stay the same when officeview switches to this package.
 * An argument is wrapped in parentheses unless its text is a single code point.
 */
import type { MathNode, MathRow, MathTree } from './tree.js'

function wrap(text: string): string {
  return [...text].length <= 1 ? text : `(${text})`
}

function row(nodes: MathRow): string {
  let out = ''
  for (const node of nodes) out += element(node)
  return out
}

const arg = (nodes: MathRow) => wrap(row(nodes))

function element(node: MathNode): string {
  switch (node.kind) {
    case 'run': return node.text
    case 'frac': return `${arg(node.num)}${node.type === 'noBar' ? '¦' : '/'}${arg(node.den)}`
    case 'sSup': return `${arg(node.base)}^${arg(node.sup)}`
    case 'sSub': return `${arg(node.base)}_${arg(node.sub)}`
    case 'sSubSup': return `${arg(node.base)}_${arg(node.sub)}^${arg(node.sup)}`
    case 'sPre': return `_${arg(node.sub)}^${arg(node.sup)}${arg(node.base)}`
    case 'rad': {
      const degree = node.degHide ? '' : row(node.deg)
      return degree ? `√(${degree}&${row(node.base)})` : `√${arg(node.base)}`
    }
    case 'd': return node.begChr + node.items.map(row).join(node.sepChr) + node.endChr
    case 'nary': {
      const sub = node.subHide ? '' : row(node.sub)
      const sup = node.supHide ? '' : row(node.sup)
      return `${node.chr}${sub ? `_${wrap(sub)}` : ''}${sup ? `^${wrap(sup)}` : ''} ${row(node.base)}`
    }
    case 'func': return `${row(node.name)} ${arg(node.base)}`
    case 'acc': return arg(node.base) + node.chr
    case 'bar': return arg(node.base) + (node.pos === 'bot' ? '̲' : '̅')
    case 'groupChr': return node.chr + arg(node.base)
    case 'limLow': return `${row(node.base)}┬${arg(node.lim)}`
    case 'limUpp': return `${row(node.base)}┴${arg(node.lim)}`
    case 'm': return `■(${node.rows.map(cells => cells.map(row).join('&')).join('@')})`
    case 'eqArr': return `█(${node.rows.map(row).join('@')})`
    case 'phant': return node.show ? row(node.base) : ''
    case 'box': case 'borderBox': return row(node.base)
  }
}

/** The linear text of a tree; display equations are joined by `\n`. */
export function toLinearText(tree: MathTree): string {
  return tree.equations.map(row).join('\n')
}
