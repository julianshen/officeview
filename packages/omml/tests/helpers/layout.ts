/** Shared helpers for layout tests: the bundled STIX font, OMML → layout, and part lookup. */
import { layout, loadFont, parse, type LayoutOptions, type LayoutPart, type MathBox, type MathFont, type MathLayout } from '../../src/index'
import { fontBytes } from './font'

let cached: MathFont | undefined
export function stix(): MathFont {
  if (!cached) {
    const font = loadFont(fontBytes())
    if ('refused' in font) throw new Error(`STIX refused: ${font.reason}`)
    cached = font
  }
  return cached
}

export const NS = 'xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math"'
/** A math run; `sty` defaults to absent. */
export const r = (text: string, sty?: 'p' | 'b' | 'i' | 'bi') => `<m:r>${sty ? `<m:rPr><m:sty m:val="${sty}"/></m:rPr>` : ''}<m:t xml:space="preserve">${text}</m:t></m:r>`
export const oMath = (body: string) => `<m:oMath ${NS}>${body}</m:oMath>`

type Opts = Partial<LayoutOptions>

export function tryLayout(omml: string, options: Opts = {}): MathLayout | { refused: true; reason: string; detail: string } {
  const tree = parse(omml)
  if ('refused' in tree) throw new Error(`parse refused: ${tree.reason} ${tree.detail}`)
  return layout(tree, { font: stix(), fontSize: 1000, parts: true, ...options })
}

export function lay(omml: string, options: Opts = {}): MathLayout {
  const out = tryLayout(omml, options)
  if ('refused' in out) throw new Error(`layout refused: ${out.reason} ${out.detail}`)
  return out
}

/** The first line's box for a body inside one m:oMath. */
export const box = (body: string, options: Opts = {}): MathBox => lay(oMath(body), options).lines[0]

export function part(b: MathBox, path: string): LayoutPart {
  const found = b.parts?.find(p => p.path === path)
  if (!found) throw new Error(`no part ${path}; have ${b.parts?.map(p => p.path).join(', ')}`)
  return found
}

export const reason = (omml: string, options: Opts = {}) => {
  const out = tryLayout(omml, options)
  return 'refused' in out ? out.reason : 'ok'
}

/** Font-unit constant scaled to fontSize 1000 at level 0 (STIX unitsPerEm is 1000, so equal to the constant). */
export const k = (name: string) => stix().constants[name]
export const glyphOf = (cp: number) => stix().glyphForCodePoint(cp)
