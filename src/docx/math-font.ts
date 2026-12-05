/**
 * The math font and what decides it is needed: the bundled STIX Two Math is fetched on the first document that holds
 * an equation (never for one without), and shared by every document after.
 */
import { DEFAULT_MATH_SETTINGS, draw, layout, loadFont, parseMathSettings, type MathFont, type MathSettings } from '@officeview/omml'
import { stixTwoMathUrl } from '@officeview/omml/stix-two-math'
import type { DocxDocument } from './types'
import { ommlNode, parseEquation } from './omml'

/**
 * What layout needs to draw equations: the loaded font, the document's `m:mathPr`, and the package's functions. The
 * functions travel here, not as imports of layout, so the math package stays out of the eagerly loaded viewer code.
 */
export type DocxMathContext = {
  font: MathFont
  settings: MathSettings
  parse: typeof parseEquation
  layout: typeof layout
  draw: typeof draw
}

export type MathFontReader = () => Promise<ArrayBuffer | Uint8Array>

/** The bundled font, fetched from where the package says it lives. */
const readBundledFont: MathFontReader = async () => {
  const response = await fetch(stixTwoMathUrl().href)
  if (!response.ok) throw new Error(`the math font could not be fetched (${response.status})`)
  return response.arrayBuffer()
}

const loads = new Map<MathFontReader, Promise<MathFont>>()

/** The math font read by `read` (default: the bundled one), loaded once per reader. A failed load is not remembered. */
export function loadMathFont(read: MathFontReader = readBundledFont): Promise<MathFont> {
  const known = loads.get(read)
  if (known) return known
  const loading = read().then((bytes) => {
    const font = loadFont(bytes)
    if ('refused' in font) throw new Error(`the math font was refused: ${font.reason} (${font.detail})`)
    return font
  })
  loads.set(read, loading)
  loading.catch(() => { if (loads.get(read) === loading) loads.delete(read) })
  return loading
}

/** The math context for a document: its font plus its `m:mathPr` (the package's defaults when it has none). */
export function mathContextOf(doc: DocxDocument, font: MathFont): DocxMathContext {
  const settings = doc.mathPr ? parseMathSettings(ommlNode(doc.mathPr, 'mathPr')) : DEFAULT_MATH_SETTINGS
  return { font, settings, parse: parseEquation, layout, draw }
}
