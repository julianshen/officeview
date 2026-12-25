import type { ShapedText, ShapeStyle, TextShaper } from '../core/shaping/types'

/**
 * The one cell font string: the static, interactive and worker painters and
 * auto-fit measurement all build it here, so what is measured is what is
 * painted (a bare "Calibri" resolves to a different fallback face on hosts
 * without it). See render.ts for why the stack is explicit.
 */
export const CELL_FONT_STACK = '"Calibri", Carlito, Arial, Helvetica, "Liberation Sans", sans-serif'

/** The font-family list for a cell face: an authored name goes ahead of the
 * stack (so a missing face still falls back deterministically); Calibri and an
 * absent name are the stack itself. */
export function cellFontFamily(name: string | undefined): string {
  const face = cellFace(name)
  return isCalibriFace(face) ? CELL_FONT_STACK : `"${face}", ${CELL_FONT_STACK}`
}

/** Whether a cell paints in Calibri, its own or the default (an absent name): the
 * only face whose Excel layout metrics the renderer carries (render.ts calibriWidth).
 * Family names match case-insensitively, as in CSS. */
export function isCalibriFace(name: string | undefined): boolean {
  const face = cellFace(name)
  return !face || face.toLowerCase() === 'calibri'
}

/** A cell's face name as the font string carries it (CSS-unsafe characters dropped); the shaper is asked for this name. */
export const cellFace = (name: string | undefined) => name?.replace(/["\\;{}]/g, '').trim()

/** The canvas font string of a cell style at `sizePt`. */
export function cellFontString(style: { bold?: boolean; italic?: boolean; fontName?: string } | undefined, sizePt: number): string {
  return `${style?.italic ? 'italic ' : ''}${style?.bold ? 'bold ' : ''}${sizePt}pt ${cellFontFamily(style?.fontName)}`
}

/**
 * The shaper's view of a cell font string built by `cellFontString` (its inverse): the cell's own face, size and
 * variant. Excel sets cell text without pair kerning or ligatures, so both are off for Latin, Greek and Cyrillic.
 * Undefined for a string this module did not build.
 */
export function cellShapeStyle(font: string): ShapeStyle | undefined {
  const parts = /^(italic )?(bold )?([\d.]+)pt "([^"]*)"/.exec(font)
  return parts ? { fontFamily: parts[4], fontSizePt: Number(parts[3]), bold: !!parts[2], italic: !!parts[1], simpleFeatures: CELL_FEATURES } : undefined
}
/** As drawing text sets a run with no `kern` (text-paint `shapedDrawingText`), so a cell's plain and laid-out text agree. */
const CELL_FEATURES = 'kern=0,liga=0,clig=0,hlig=0,dlig=0,calt=0'

/** `text` in a cell font string, shaped; undefined when the shaper cannot set all of it (the canvas then does). */
export function shapedCellText(shaper: TextShaper | undefined, font: string, text: string): ShapedText | undefined {
  const style = shaper && cellShapeStyle(font)
  // Tab, line feed, form feed and carriage return are spaces to `fillText`; a font would draw its missing glyph.
  return style ? shaper!.shape(text.replace(/[\t\n\f\r]/g, ' '), style) : undefined
}

/** Mixed narrow and wide glyphs, so two different faces measure differently. */
const FACE_PROBE = 'mmmmmmmmmmlli1WQ@#0.'
/** Per realm (main thread, each worker): a face's availability does not change per cell. */
const faceAvailability = new Map<string, boolean>()

/**
 * Whether an authored cell face draws as itself on this canvas backend, rather than
 * through the fallback stack: measured once per face (cached), by checking that the
 * face measures the same ahead of two different generics (a missing face takes each
 * generic's width). A backend whose generics measure alike gives no signal and reports
 * unavailable, so the caller keeps its fallback behaviour. A face that only becomes
 * available later in the session (a loading web font) keeps its first answer.
 */
export function cellFaceAvailable(ctx: CanvasRenderingContext2D, name: string | undefined): boolean {
  const face = cellFace(name)
  if (!face) return false
  let known = faceAvailability.get(face)
  if (known === undefined) faceAvailability.set(face, known = probeFace(ctx, face))
  return known
}

function probeFace(ctx: CanvasRenderingContext2D, face: string): boolean {
  if (typeof ctx.measureText !== 'function') return false
  const previous = ctx.font
  try {
    const width = (stack: string) => { ctx.font = `40px ${stack}`; return ctx.measureText(FACE_PROBE).width }
    const mono = width('monospace'), serif = width('serif')
    if (!(mono > 0) || !(serif > 0) || mono === serif) return false
    return width(`"${face}", monospace`) === width(`"${face}", serif`)
  } catch { return false } finally { ctx.font = previous }
}
