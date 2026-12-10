/**
 * `loadFont`: an OpenType font with a MATH table and CFF outlines, read into a `MathFont`. Bad bytes refuse with a
 * reason; nothing here or on a returned font throws.
 */
import { outlineBounds, type GlyphBounds } from './bounds.js'
import { CffRefusal, readCff, type CffFont } from './cff.js'
import { drawGlyph, type GlyphOutline } from './charstring.js'
import { readCmap, type CodePointMap } from './cmap.js'
import { readSsty } from './gsub.js'
import { readMathTable, type GlyphConstruction, type MathKernCorner, type MathTable } from './math-table.js'
import { FontReadError, Reader } from './reader.js'
import { readDirectory, type TableDirectory } from './sfnt.js'

export type FontRefusal = {
  refused: true
  reason: 'font-malformed' | 'font-collection' | 'font-too-large' | 'no-math-table' | 'outline-format' | 'cff-cid' | 'missing-table'
  detail: string
}

export const FONT_MAX_BYTES = 33_554_432

export interface MathFont {
  readonly unitsPerEm: number
  readonly ascender: number
  readonly descender: number
  /** hhea lineGap, font units: with the ascender and descender, the font's line height. */
  readonly lineGap: number
  readonly numGlyphs: number
  /** The glyph for a Unicode code point; 0 when absent. */
  glyphForCodePoint(cp: number): number
  /** Advance width in font units; 0 for a glyph id out of range. */
  advance(glyphId: number): number
  /** The glyph's outline in font units, y up; cached per glyph. A glyph that cannot be read refuses. */
  outline(glyphId: number): GlyphOutline | FontRefusal
  /** Exact bounds including curve extrema; undefined for an empty or unreadable glyph. */
  glyphBounds(glyphId: number): GlyphBounds | undefined
  /** Every MathConstants field, keyed by its OpenType name (e.g. `AxisHeight`). */
  readonly constants: Readonly<Record<string, number>>
  readonly minConnectorOverlap: number
  /** 0 when absent. */
  italicCorrection(glyphId: number): number
  topAccentAttachment(glyphId: number): number | undefined
  isExtendedShape(glyphId: number): boolean
  /** The kern at `height` for a corner: kern i applies for heights in [height i-1, height i). 0 when absent. */
  mathKern(glyphId: number, corner: MathKernCorner, height: number): number
  verticalConstruction(glyphId: number): GlyphConstruction | undefined
  horizontalConstruction(glyphId: number): GlyphConstruction | undefined
  /** The `ssty` alternate for script level 1 or 2, or `glyphId` when there is none. */
  scriptVariant(glyphId: number, level: 1 | 2): number
}

class Refusal {
  constructor(readonly reason: FontRefusal['reason'], readonly detail: string) {}
}

function need(tables: TableDirectory, tag: string): Reader {
  const table = tables.get(tag)
  if (!table) throw new Refusal('missing-table', `no ${tag} table`)
  return table
}

class LoadedFont implements MathFont {
  private readonly outlines = new Map<number, GlyphOutline | FontRefusal>()
  private readonly bounds = new Map<number, GlyphBounds | undefined>()

  constructor(
    readonly unitsPerEm: number,
    readonly ascender: number,
    readonly descender: number,
    readonly lineGap: number,
    readonly numGlyphs: number,
    private readonly advances: Uint16Array,
    private readonly cmap: CodePointMap,
    private readonly cff: CffFont,
    private readonly math: MathTable,
    private readonly ssty: Map<number, [number, number]>,
  ) {
    this.constants = math.constants
    this.minConnectorOverlap = math.minConnectorOverlap
  }

  readonly constants: Readonly<Record<string, number>>
  readonly minConnectorOverlap: number

  italicCorrection(glyphId: number): number {
    return this.math.italicCorrections.get(glyphId) ?? 0
  }

  topAccentAttachment(glyphId: number): number | undefined {
    return this.math.topAccentAttachments.get(glyphId)
  }

  isExtendedShape(glyphId: number): boolean {
    return this.math.extendedShapes.has(glyphId)
  }

  mathKern(glyphId: number, corner: MathKernCorner, height: number): number {
    const kern = this.math.kerns.get(glyphId)?.[corner]
    if (!kern) return 0
    let i = 0
    while (i < kern.heights.length && height >= kern.heights[i]) i++
    return kern.kerns[i]
  }

  verticalConstruction(glyphId: number): GlyphConstruction | undefined {
    return this.math.vertical.get(glyphId)
  }

  horizontalConstruction(glyphId: number): GlyphConstruction | undefined {
    return this.math.horizontal.get(glyphId)
  }

  scriptVariant(glyphId: number, level: 1 | 2): number {
    const pair = this.ssty.get(glyphId)
    return pair ? pair[level - 1] : glyphId
  }

  glyphForCodePoint(cp: number): number {
    return Number.isInteger(cp) && cp >= 0 && cp <= 0x10ffff ? this.cmap(cp) : 0
  }

  advance(glyphId: number): number {
    return Number.isInteger(glyphId) && glyphId >= 0 && glyphId < this.numGlyphs ? this.advances[glyphId] : 0
  }

  outline(glyphId: number): GlyphOutline | FontRefusal {
    let outline = this.outlines.get(glyphId)
    if (!outline) {
      if (!Number.isInteger(glyphId) || glyphId < 0 || glyphId >= this.numGlyphs) outline = { refused: true, reason: 'font-malformed', detail: `glyph ${glyphId} out of range` }
      else {
        try {
          outline = drawGlyph(this.cff, glyphId)
        } catch (error) {
          if (!(error instanceof FontReadError)) throw error
          outline = { refused: true, reason: 'font-malformed', detail: `glyph ${glyphId}: ${error.message}` }
        }
      }
      this.outlines.set(glyphId, outline)
    }
    return outline
  }

  glyphBounds(glyphId: number): GlyphBounds | undefined {
    if (!this.bounds.has(glyphId)) {
      const outline = this.outline(glyphId)
      this.bounds.set(glyphId, 'refused' in outline ? undefined : outlineBounds(outline))
    }
    return this.bounds.get(glyphId)
  }
}

function load(bytes: Uint8Array): MathFont {
  if (bytes.length > FONT_MAX_BYTES) throw new Refusal('font-too-large', `${bytes.length} bytes`)
  const file = new Reader(bytes)
  if (file.length >= 4 && file.tag(0) === 'ttcf') throw new Refusal('font-collection', 'TrueType collection')
  const tables = readDirectory(file)
  if (!tables.has('MATH')) throw new Refusal('no-math-table', 'the font has no MATH table')
  if (!tables.has('CFF ')) {
    if (tables.has('glyf') || tables.has('CFF2')) throw new Refusal('outline-format', tables.has('glyf') ? 'TrueType outlines' : 'CFF2 outlines')
    throw new Refusal('missing-table', 'no CFF table')
  }
  const head = need(tables, 'head'), hhea = need(tables, 'hhea'), hmtx = need(tables, 'hmtx'), maxp = need(tables, 'maxp'), cmap = need(tables, 'cmap')
  const unitsPerEm = head.u16(18)
  if (unitsPerEm < 16 || unitsPerEm > 16384) throw new FontReadError(`unitsPerEm ${unitsPerEm}`)
  const numGlyphs = maxp.u16(4)
  const hMetrics = hhea.u16(34)
  if (hMetrics < 1 || hMetrics > numGlyphs) throw new FontReadError(`numberOfHMetrics ${hMetrics} of ${numGlyphs} glyphs`)
  const advances = new Uint16Array(numGlyphs)
  for (let g = 0; g < numGlyphs; g++) advances[g] = g < hMetrics ? hmtx.u16(g * 4) : advances[hMetrics - 1]
  const cff = readCff(need(tables, 'CFF '))
  const math = readMathTable(need(tables, 'MATH'))
  const ssty = readSsty(tables.get('GSUB'))
  return new LoadedFont(unitsPerEm, hhea.i16(4), hhea.i16(6), hhea.i16(8), numGlyphs, advances, readCmap(cmap, numGlyphs), cff, math, ssty)
}

/** A byte view of the input; a buffer that cannot be viewed (detached) is malformed input. */
function view(bytes: Uint8Array | ArrayBuffer): Uint8Array {
  if (bytes instanceof Uint8Array) return bytes
  try {
    return new Uint8Array(bytes)
  } catch (error) {
    throw new FontReadError(`the font buffer cannot be read: ${error instanceof Error ? error.message : String(error)}`)
  }
}

const LOADED = new WeakSet<object>()

/** True only for a font `loadFont` returned: layout trusts its geometry, so a look-alike object is refused. */
export function isLoadedFont(font: unknown): font is MathFont {
  return typeof font === 'object' && font !== null && LOADED.has(font)
}

/** Reads a math font. Returns a refusal for anything it cannot read faithfully; never throws. */
export function loadFont(bytes: Uint8Array | ArrayBuffer): MathFont | FontRefusal {
  try {
    const font = load(view(bytes))
    LOADED.add(font)
    return font
  } catch (error) {
    if (error instanceof Refusal) return { refused: true, reason: error.reason, detail: error.detail }
    if (error instanceof CffRefusal) return { refused: true, reason: error.reason, detail: error.message }
    if (error instanceof FontReadError) return { refused: true, reason: 'font-malformed', detail: error.message }
    throw error
  }
}
