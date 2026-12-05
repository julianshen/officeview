/**
 * toMathML: a test aid (not a package export) that writes a MathTree as MathML Core, so Chromium can render the same
 * equation next to ours on the review sheet. It classifies characters with layout's own charClass and styles them
 * with layout's own alphanumeric mapping, so the two renderings start from the same atoms.
 */
import { styledCodePoint, defaultItalic } from '../../src/layout/alphanumeric'
import { charClass } from '../../src/layout/classes'
import type { MathNode, MathRow, MathTree } from '../../src/tree'
import { escapeHtml as esc } from './html'
/** Combining accents → the spacing characters MathML expects in an accent `mo`. */
const SPACING: Record<string, string> = { '̀': '`', '́': '´', '̂': 'ˆ', '̃': '˜', '̄': '¯', '̅': '‾', '̆': '˘', '̇': '˙', '̈': '¨', '̌': 'ˇ', '⃗': '→' }

function run(node: Extract<MathNode, { kind: 'run' }>, upright: boolean): string {
  if (node.style.nor || node.word) return `<mtext>${esc(node.text)}</mtext>`
  if (upright && !node.style.sty) return `<mi>${esc(node.text)}</mi>`
  let out = ''
  for (const ch of node.text) {
    const cp = ch.codePointAt(0)!
    const cls = charClass(cp)
    // A literal run's operators are plain characters (layout spaces them as ordinary atoms).
    if (cls !== 'ord') { out += `<mo${node.style.lit ? ' lspace="0" rspace="0"' : ''}>${esc(cp === 0x2d ? '−' : ch)}</mo>`; continue }
    const sty = node.style.sty ?? (defaultItalic(cp) ? 'i' : 'p')
    const mapped = String.fromCodePoint(styledCodePoint(cp, node.style.scr, sty))
    out += cp >= 0x30 && cp <= 0x39 ? `<mn>${mapped}</mn>` : `<mi mathvariant="normal">${esc(mapped)}</mi>`
  }
  return out
}

function row(nodes: MathRow, upright = false): string {
  return `<mrow>${nodes.map(n => node(n, upright)).join('')}</mrow>`
}

function node(n: MathNode, upright: boolean): string {
  switch (n.kind) {
    case 'run': return run(n, upright)
    case 'frac':
      if (n.type === 'lin') return `<mrow>${row(n.num)}<mo>/</mo>${row(n.den)}</mrow>`
      if (n.type === 'skw') return `<mrow><msup>${row(n.num)}<mrow/></msup><mo>∕</mo><msub><mrow/>${row(n.den)}</msub></mrow>`
      return `<mfrac${n.type === 'noBar' ? ' linethickness="0"' : ''}>${row(n.num)}${row(n.den)}</mfrac>`
    case 'sSup': return `<msup>${row(n.base, upright)}${row(n.sup)}</msup>`
    case 'sSub': return `<msub>${row(n.base, upright)}${row(n.sub)}</msub>`
    case 'sSubSup': return `<msubsup>${row(n.base, upright)}${row(n.sub)}${row(n.sup)}</msubsup>`
    case 'rad': return n.degHide || n.deg.length === 0 ? `<msqrt>${row(n.base)}</msqrt>` : `<mroot>${row(n.base)}${row(n.deg)}</mroot>`
    case 'd': {
      const attrs = `${n.grow ? '' : ' stretchy="false"'}${n.shp === 'match' ? ' symmetric="false"' : ''}`
      const fence = (c: string) => (c ? `<mo${attrs}>${esc(c)}</mo>` : '')
      return `<mrow>${fence(n.begChr)}${n.items.map(i => row(i)).join(fence(n.sepChr))}${fence(n.endChr)}</mrow>`
    }
    case 'nary': {
      const op = `<mo largeop="true" movablelimits="false"${n.grow ? '' : ' stretchy="false"'}>${esc(n.chr)}</mo>`
      const integral = /[∫-∳⨋-⨜]/u.test(n.chr)
      const under = (n.limLoc ?? (integral ? 'subSup' : 'undOvr')) === 'undOvr'
      const lo = n.subHide ? undefined : row(n.sub), hi = n.supHide ? undefined : row(n.sup)
      const head = lo && hi ? `<${under ? 'munderover' : 'msubsup'}>${op}${lo}${hi}</${under ? 'munderover' : 'msubsup'}>`
        : lo ? `<${under ? 'munder' : 'msub'}>${op}${lo}</${under ? 'munder' : 'msub'}>`
        : hi ? `<${under ? 'mover' : 'msup'}>${op}${hi}</${under ? 'mover' : 'msup'}>` : op
      return `<mrow>${head}${row(n.base)}</mrow>`
    }
    case 'func': return `<mrow>${row(n.name, true)}<mo>&#x2061;</mo>${row(n.base)}</mrow>`
    case 'acc': return `<mover accent="true">${row(n.base, upright)}<mo>${esc(SPACING[n.chr] ?? n.chr)}</mo></mover>`
    case 'bar': return n.pos === 'top' ? `<mover>${row(n.base, upright)}<mo>‾</mo></mover>` : `<munder>${row(n.base, upright)}<mo>_</mo></munder>`
    case 'limLow': return `<munder>${row(n.base, upright)}${row(n.lim)}</munder>`
    case 'limUpp': return `<mover>${row(n.base, upright)}${row(n.lim)}</mover>`
    default: throw new Error(`toMathML: ${n.kind} is not in stage 2`)
  }
}

export function toMathML(tree: MathTree, display: boolean): string {
  return tree.equations.map(eq => `<math display="${display ? 'block' : 'inline'}">${row(eq)}</math>`).join('')
}
