/**
 * Atom classes and TeX's inter-atom spacing (TeXbook ch. 18, Rule 20), the spacing authority for layout. The same
 * classification decides mi / mo / mn in the test aid toMathML, so the review sheet compares like with like.
 */
import type { AtomClass } from './types'

export type { AtomClass }

const BIN = new Set([...'+−±∓×÷·∗∘∙⋅∪∩∧∨∖⊕⊖⊗⊘⊙⋆*-'].map(c => c.codePointAt(0)!))
const REL = new Set([...'=<>≤≥≠≈≡≅∼≃∝≪≫⊂⊃⊆⊇∈∉∋→←↔⇒⇐⇔↦∣∥⊥≺≻≔:'].map(c => c.codePointAt(0)!))
const OPEN = new Set([...'([{⟨⌈⌊'].map(c => c.codePointAt(0)!))
const CLOSE = new Set([...')]}⟩⌉⌋!'].map(c => c.codePointAt(0)!))
const PUNCT = new Set([...',;'].map(c => c.codePointAt(0)!))

export function charClass(cp: number): AtomClass {
  if (BIN.has(cp)) return 'bin'
  if (REL.has(cp)) return 'rel'
  if (OPEN.has(cp)) return 'open'
  if (CLOSE.has(cp)) return 'close'
  if (PUNCT.has(cp)) return 'punct'
  return 'ord'
}

const ORDER: AtomClass[] = ['ord', 'op', 'bin', 'rel', 'open', 'close', 'punct', 'inner']
/** Rows: left atom; columns: right atom. Negative = that many mu but only outside script style; 0 also stands for impossible pairs. */
const TABLE = [
  [0, 3, -4, -5, 0, 0, 0, -3],
  [3, 3, 0, -5, 0, 0, 0, -3],
  [-4, -4, 0, 0, -4, 0, 0, -4],
  [-5, -5, 0, 0, -5, 0, 0, -5],
  [0, 0, 0, 0, 0, 0, 0, 0],
  [0, 3, -4, -5, 0, 0, 0, -3],
  [-3, -3, 0, -3, -3, -3, -3, -3],
  [-3, 3, -4, -5, -3, 0, -3, -3],
]

/** Space between two atoms in mu (1/18 em of the current style). */
export function interAtomSpace(left: AtomClass, right: AtomClass, script: boolean): 0 | 3 | 4 | 5 {
  const v = TABLE[ORDER.indexOf(left)][ORDER.indexOf(right)]
  if (v < 0) return script ? 0 : (-v as 3 | 4 | 5)
  return v as 0 | 3
}

/** TeX Rules 5 and 6: a bin with nothing binary to do is an ord. */
export function resolveBins(classes: AtomClass[]): AtomClass[] {
  const out = [...classes]
  for (let i = 0; i < out.length; i++) {
    if (out[i] !== 'bin') continue
    const prev = i === 0 ? undefined : out[i - 1]
    if (prev === undefined || prev === 'op' || prev === 'bin' || prev === 'rel' || prev === 'open' || prev === 'punct') out[i] = 'ord'
  }
  for (let i = 0; i < out.length; i++) {
    if (out[i] !== 'bin') continue
    const next = out[i + 1]
    if (next === undefined || next === 'rel' || next === 'close' || next === 'punct') out[i] = 'ord'
  }
  return out
}
