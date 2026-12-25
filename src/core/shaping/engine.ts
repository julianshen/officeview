/**
 * The HarfBuzz shaper. Loaded on demand (`loadShaper` in ./index): importing this module fetches and starts the
 * HarfBuzz WebAssembly, so nothing reachable from the eager viewer code may import it.
 *
 * A piece of text is split into runs of one direction (Unicode bidi), one script and one font (the run's own, or
 * the first fallback that has the characters), each run is shaped by HarfBuzz with the text around it as context,
 * and the runs are placed in visual order. Glyphs are drawn as outlines, so the drawn text is exactly the measured
 * text in every browser and without the font being installed.
 */
import * as hb from 'harfbuzzjs'
import bidiFactory from 'bidi-js'
import { graphemes } from '../text-recording'
import { isIgnorable, isSimpleScript, needsBidi, scriptOf } from './script'
import { visualOrder } from './bidi-order'
import type { ShapeDirection, ShapedText, ShapeStyle, ShaperFontBox, ShapingDiagnostic, ShapingFontSource, ShapingOptions, TextShaper } from './types'

const PX_PER_PT = 96 / 72
/** The slant of an italic made from an upright font, and the stroke that thickens a bold made from a regular one. */
const SYNTHETIC_SLANT = 0.2
const SYNTHETIC_BOLD_EM = 1 / 28
/** Shaped pieces and glyph outlines kept per shaper. */
const SHAPE_CACHE = 20000
/** Glyphs the shape cache may hold in all: a layout that measures ever longer prefixes of a long line fills few entries with many glyphs. */
const SHAPE_CACHE_GLYPHS = 1_000_000
const OUTLINE_CACHE = 8192
/** Fonts and bytes one shaper accepts; more are refused with a diagnostic. */
export const SHAPING_LIMITS = { faces: 128, bytesPerFace: 64 * 1024 * 1024 } as const

/** A glyph outline in em units, y up: `ops` holds one of M L Q C Z per command, `at` its coordinates in order. */
interface Outline { ops: string; at: Float32Array }

interface LoadedFace {
  face: hb.Face
  font: hb.Font
  upem: number
  /** hhea ascender, descender (positive) and line gap, em. */
  box: { ascent: number; descent: number; gap: number }
  colour: boolean
  /** The face has an OpenType SVG table: its text is left to the canvas. */
  svg: boolean
  covered: Map<number, boolean>
  outlines: Map<number, Outline>
}

interface Family { regular?: LoadedFace; bold?: LoadedFace; italic?: LoadedFace; boldItalic?: LoadedFace }
type Variant = keyof Family

/** A face as a run uses it: the loaded font and what has to be synthesised for the variant asked for. */
interface UsedFace { loaded: LoadedFace; slant: boolean; embolden: boolean }

/** `gaps[i]` is how many spaced clusters come before glyph `i` on the line: its share of the letter spacing. */
interface Part { used: UsedFace; ids: number[]; xs: number[]; ys: number[]; gaps: number[] }

/** Shaped text in em units; `width` (px) is filled in per size by the public wrapper. */
interface Shaped extends ShapedText { parts: Part[]; em: number; sizePx: number; spaced: number; trackPx: number; source?: ShapeSource }

/** What a shape was made from: enough to shape it again for its cluster edges, which the cache does not keep. */
interface ShapeSource { text: string; style: ShapeStyle; direction: ShapeDirection | Uint8Array; primary: UsedFace }
/** Numbers a cluster in a `clusters` list: first unit, end unit, then the pen (em) and spaced-cluster count at its
 * left and at its right, then 1 when it reads right to left. */
const CLUSTER_FIELDS = 7

const variantOf = (bold: boolean | undefined, italic: boolean | undefined): Variant => bold ? italic ? 'boldItalic' : 'bold' : italic ? 'italic' : 'regular'
const familyKey = (family: string): string => family.trim().replace(/^["']|["']$/g, '').toLocaleLowerCase('en-US')

function readInt16(bytes: Uint8Array, offset: number): number {
  const value = (bytes[offset] << 8) | bytes[offset + 1]
  return value & 0x8000 ? value - 0x10000 : value
}

/** Where each table of the (first) font in the file lies, read from its directory. Empty when the directory is cut short. */
function tableDirectory(bytes: Uint8Array): Map<string, { offset: number; length: number }> {
  const u32 = (at: number): number => ((bytes[at] << 24) | (bytes[at + 1] << 16) | (bytes[at + 2] << 8) | bytes[at + 3]) >>> 0
  const tables = new Map<string, { offset: number; length: number }>()
  let start = 0
  if (bytes.length >= 16 && String.fromCharCode(bytes[0], bytes[1], bytes[2], bytes[3]) === 'ttcf') start = u32(12)
  if (start + 12 > bytes.length) return tables
  const count = (bytes[start + 4] << 8) | bytes[start + 5]
  for (let i = 0, at = start + 12; i < count && at + 16 <= bytes.length; i++, at += 16) {
    const offset = u32(at + 8), length = u32(at + 12)
    if (offset + length <= bytes.length) tables.set(String.fromCharCode(bytes[at], bytes[at + 1], bytes[at + 2], bytes[at + 3]), { offset, length })
  }
  return tables
}

function loadFace(data: ArrayBuffer | Uint8Array): LoadedFace {
  const bytes = data instanceof Uint8Array ? data : new Uint8Array(data)
  if (bytes.byteLength > SHAPING_LIMITS.bytesPerFace) throw new Error('font file too large')
  // A font file starts with a known SFNT tag; anything else (WOFF, a web page) is refused before HarfBuzz reads it.
  const tag = bytes.length >= 4 ? String.fromCharCode(bytes[0], bytes[1], bytes[2], bytes[3]) : ''
  if (tag !== '\u0000\u0001\u0000\u0000' && tag !== 'OTTO' && tag !== 'true' && tag !== 'ttcf') throw new Error('not a TrueType or OpenType font')
  // The directory is read from the file itself: harfbuzzjs's Face.referenceTable never releases the blob it takes,
  // which would keep every font's memory for the life of the page.
  const tables = tableDirectory(bytes)
  // HarfBuzz opens a cut-short file as an empty face. One with no character map or no outlines can set no text.
  if (!tables.has('cmap') || !tables.has('hhea') || !(tables.has('glyf') || tables.has('CFF ') || tables.has('CFF2'))) throw new Error('font file is incomplete')
  const face = new hb.Face(new hb.Blob(bytes))
  const upem = face.upem
  if (!(upem > 0)) throw new Error('font has no units per em')
  const font = new hb.Font(face)
  const hhea = tables.get('hhea')!
  const extents = font.hExtents()
  const box = hhea.length >= 10
    ? { ascent: readInt16(bytes, hhea.offset + 4) / upem, descent: -readInt16(bytes, hhea.offset + 6) / upem, gap: readInt16(bytes, hhea.offset + 8) / upem }
    : { ascent: extents.ascender / upem, descent: -extents.descender / upem, gap: extents.lineGap / upem }
  // SVG colour glyphs cannot be told apart per glyph without reading the SVG index, so such a face is never shaped.
  return { face, font, upem, box, colour: face.hasColorLayers() || face.hasColorPaint() || face.hasColorPng(), svg: tables.has('SVG '), covered: new Map(), outlines: new Map() }
}

function covers(loaded: LoadedFace, cluster: string): boolean {
  for (const char of cluster) {
    if (isIgnorable(char)) continue
    const codePoint = char.codePointAt(0)!
    let has = loaded.covered.get(codePoint)
    if (has === undefined) {
      has = !!loaded.font.nominalGlyph(codePoint)
      loaded.covered.set(codePoint, has)
    }
    if (!has) return false
  }
  return true
}

function outlineOf(loaded: LoadedFace, glyph: number, limit = OUTLINE_CACHE): Outline {
  const known = loaded.outlines.get(glyph)
  if (known) return known
  const commands = loaded.font.glyphToJson(glyph)
  let ops = ''
  const at: number[] = []
  for (const command of commands) {
    ops += command.type
    for (const value of command.values) at.push(value / loaded.upem)
  }
  const outline = { ops, at: Float32Array.from(at) }
  if (loaded.outlines.size >= limit) loaded.outlines.delete(loaded.outlines.keys().next().value!)
  loaded.outlines.set(glyph, outline)
  return outline
}

function parseFeatures(list: string | undefined): hb.Feature[] {
  if (!list) return []
  const out: hb.Feature[] = []
  for (const item of list.split(',')) {
    const feature = item.trim() ? hb.Feature.fromString(item.trim()) : undefined
    if (feature) out.push(feature)
  }
  return out
}

/** A run of one bidi level in logical order, as [start, end) UTF-16 offsets. */
interface LevelRun { start: number; end: number; level: number }

/** Bounds on what one shaper keeps. A viewer that accounts for its memory gives its own, smaller than the defaults. */
export interface ShaperCacheLimits {
  /** Shaped texts kept. */
  entries?: number
  /** Glyphs those texts may hold in all, plus the UTF-16 units of their cache keys (the text and its style). */
  glyphs?: number
  /** Glyph outlines kept per font. */
  outlines?: number
}

export interface ShaperInit {
  options?: ShapingOptions
  /** Cache bounds; the defaults suit a paged document, which is painted once and released. */
  cache?: ShaperCacheLimits
  /** The document's embedded fonts (already permission-checked SFNT), offered after the host's own. */
  embedded?: Array<{ family: string; variant: 'regular' | 'bold' | 'italic' | 'boldItalic'; bytes: Uint8Array }>
}

export interface CreatedShaper {
  shaper: TextShaper
  diagnostics: ShapingDiagnostic[]
  /** Bytes of the font files the shaper took: each is copied into the engine's memory until `dispose`. */
  fontBytes: number
  /** Font files taken (a family's regular, bold, italic and bold italic count one each). */
  faces: number
}

export function createShaper(init: ShaperInit = {}): CreatedShaper {
  const options = init.options ?? {}
  const diagnostics: ShapingDiagnostic[] = []
  const families = new Map<string, Family>()
  let faces = 0, fontBytes = 0
  const maxEntries = Math.max(1, init.cache?.entries ?? SHAPE_CACHE), maxGlyphs = Math.max(1, init.cache?.glyphs ?? SHAPE_CACHE_GLYPHS)
  const maxOutlines = Math.max(1, init.cache?.outlines ?? OUTLINE_CACHE)
  const add = (family: string, variant: Variant, data: ArrayBuffer | Uint8Array) => {
    const key = familyKey(family)
    const entry = families.get(key) ?? {}
    // The first font given for a family and variant wins: the host's fonts come before the document's.
    if (entry[variant]) return
    if (faces >= SHAPING_LIMITS.faces) { diagnostics.push({ kind: 'shaping-font-refused', family, message: `more than ${SHAPING_LIMITS.faces} fonts` }); return }
    try {
      entry[variant] = loadFace(data)
      families.set(key, entry)
      faces++
      fontBytes += data.byteLength
    } catch (error) {
      diagnostics.push({ kind: 'shaping-font-refused', family, message: error instanceof Error ? error.message : String(error) })
    }
  }
  for (const source of (options.fonts ?? []) as ShapingFontSource[]) add(source.family, variantOf(source.bold, source.italic), source.data)
  // Families the host gave fonts for, before the document's own are added.
  const hostFamilies = new Set(families.keys())
  if (options.embedded !== false) for (const face of init.embedded ?? []) add(face.family, face.variant, face.bytes)

  const aliases = new Map(Object.entries(options.aliases ?? {}).map(([from, to]) => [familyKey(from), familyKey(to)]))
  const familyOf = (name: string): Family | undefined => {
    const key = familyKey(name)
    // The host's choices come before the document's: its own font for the family, then its alias, and only then a
    // font the document embeds under that name. A document cannot override a substitution the host asked for.
    if (hostFamilies.has(key)) return families.get(key)
    return families.get(aliases.get(key) ?? '') ?? families.get(key)
  }
  const useFace = (name: string, bold: boolean, italic: boolean): UsedFace | undefined => {
    const family = familyOf(name)
    if (!family) return undefined
    const exact = family[variantOf(bold, italic)]
    if (exact) return { loaded: exact, slant: false, embolden: false }
    // The nearest font the family has; what it lacks is synthesised when drawn, as a browser does.
    const sameWeight = bold ? family.bold : family.regular
    if (sameWeight) return { loaded: sameWeight, slant: italic, embolden: false }
    const sameSlant = italic ? family.italic ?? family.boldItalic : family.regular ?? family.bold
    if (sameSlant) return { loaded: sameSlant, slant: false, embolden: bold && sameSlant !== family.bold && sameSlant !== family.boldItalic }
    const any = family.regular ?? family.bold ?? family.italic ?? family.boldItalic
    return any ? { loaded: any, slant: italic && any !== family.italic && any !== family.boldItalic, embolden: bold && any !== family.bold && any !== family.boldItalic } : undefined
  }
  const FACE_MEMO = 1024
  const used = new Map<string, UsedFace | undefined>()
  const faceFor = (name: string, bold: boolean, italic: boolean): UsedFace | undefined => {
    const key = `${familyKey(name)}|${bold ? 1 : 0}${italic ? 1 : 0}`
    // Names come from the document: the memo is bounded, and a dropped answer is found again.
    if (!used.has(key)) { if (used.size >= FACE_MEMO) used.clear(); used.set(key, useFace(name, bold, italic)) }
    return used.get(key)
  }

  const bidi = bidiFactory()
  const buffer = new hb.Buffer()
  const featureLists = new Map<string, hb.Feature[]>()
  const featuresFor = (list: string): hb.Feature[] => {
    let parsed = featureLists.get(list)
    if (!parsed) { parsed = parseFeatures(list); featureLists.set(list, parsed) }
    return parsed
  }
  const cache = new Map<string, Shaped | null>()
  let disposed = false
  let cachedGlyphs = 0
  const glyphsOf = (shaped: Shaped | null | undefined): number => shaped ? shaped.parts.reduce((sum, part) => sum + part.ids.length, 0) : 0

  /** Shape in em units. Null when some character has no font here or a glyph is a colour glyph. */
  const shapeEm = (text: string, style: ShapeStyle, direction: ShapeDirection | Uint8Array, primary: UsedFace, clusters?: number[]): Shaped | null => {
    const fallbacks = (options.fallback ?? []).map(name => faceFor(name, style.bold, style.italic)).filter((face): face is UsedFace => !!face)
    // 1. Direction: runs of one embedding level.
    // Levels the caller resolved over the whole paragraph are taken as they are: the text is a piece of it.
    let levels: Uint8Array | undefined
    if (typeof direction !== 'string') levels = direction
    else if (direction === 'rtl' || needsBidi(text)) levels = bidi.getEmbeddingLevels(text, direction).levels
    // 2. Script and font: each grapheme cluster takes the first font that has all of it.
    interface Item extends LevelRun { used: UsedFace; script: string }
    const items: Item[] = []
    for (const cluster of graphemes(text)) {
      const level = levels ? levels[cluster.start] : 0
      let own = 'Zyyy'
      for (const char of cluster.text) { own = scriptOf(char.codePointAt(0)!); if (own !== 'Zyyy') break }
      let face: UsedFace | undefined = covers(primary.loaded, cluster.text) ? primary : fallbacks.find(candidate => covers(candidate.loaded, cluster.text))
      const last = items[items.length - 1]
      // Text that draws nothing (a joiner alone) and has no glyph anywhere stays with the font around it.
      if (!face && [...cluster.text].every(isIgnorable)) face = last?.used ?? primary
      if (!face) return null
      // Common characters (digits, punctuation, spaces) continue the script before them.
      if (last && last.level === level && last.used === face && (own === 'Zyyy' || last.script === 'Zyyy' || own === last.script)) {
        last.end = cluster.start + cluster.text.length
        if (last.script === 'Zyyy') last.script = own
      } else items.push({ start: cluster.start, end: cluster.start + cluster.text.length, level, used: face, script: own })
    }
    // 3. Shape each run with the whole text as context, placed left to right in visual order.
    const parts: Part[] = []
    // Letter spacing follows each cluster that advances; a cluster of marks or of characters that draw nothing has none.
    let pen = 0, spaced = 0
    for (const item of visualOrder(items)) {
      const { loaded } = item.used
      buffer.reset()
      buffer.addText(text, item.start, item.end - item.start)
      buffer.setDirection(item.level & 1 ? hb.Direction.RTL : hb.Direction.LTR)
      if (style.lang) buffer.setLanguage(style.lang)
      buffer.guessSegmentProperties()
      const features = [style.features, isSimpleScript(item.script) ? style.simpleFeatures : undefined].filter(Boolean).join(',')
      hb.shape(loaded.font, buffer, featuresFor(features))
      const glyphs = buffer.getGlyphInfosAndPositions()
      const part: Part = { used: item.used, ids: [], xs: [], ys: [], gaps: [] }
      let cluster = -1, clusterAdvance = 0
      // A cluster ends where the next one of its run starts, in text order.
      // Looked up per cluster, so built once: a long cell has tens of thousands of clusters.
      let ends: Map<number, number> | undefined
      if (clusters) {
        const starts = [...new Set(glyphs.map(glyph => glyph.cluster))].sort((a, b) => a - b)
        ends = new Map(starts.map((start, k) => [start, starts[k + 1] ?? item.end]))
      }
      let open = -1
      const close = (): void => { if (clusters && open >= 0) { clusters[open + 4] = pen; clusters[open + 5] = spaced + (clusterAdvance > 0 ? 1 : 0) } }
      for (const glyph of glyphs) {
        if (glyph.cluster !== cluster) {
          close()
          if (clusterAdvance > 0) spaced++; cluster = glyph.cluster; clusterAdvance = 0
          if (clusters) { open = clusters.length; clusters.push(cluster, ends!.get(cluster) ?? item.end, pen, spaced, pen, spaced, item.level & 1) }
        }
        clusterAdvance += glyph.xAdvance ?? 0
        if (loaded.svg) return null
        if (loaded.colour && (loaded.face.glyphHasColorPaint(glyph.codepoint) || loaded.face.getGlyphColorLayers(glyph.codepoint).length || loaded.font.getGlyphColorPng(glyph.codepoint))) return null
        part.ids.push(glyph.codepoint)
        part.xs.push(pen + (glyph.xOffset ?? 0) / loaded.upem)
        part.ys.push((glyph.yOffset ?? 0) / loaded.upem)
        part.gaps.push(spaced)
        pen += (glyph.xAdvance ?? 0) / loaded.upem
      }
      close()
      if (clusterAdvance > 0) spaced++
      parts.push(part)
    }
    return { parts, em: pen, spaced, width: 0, sizePx: 0, trackPx: 0 }
  }

  const levelsOf = (text: string, direction: ShapeDirection): Uint8Array | undefined =>
    direction === 'rtl' || needsBidi(text) ? bidi.getEmbeddingLevels(text, direction).levels : undefined

  const shape = (text: string, style: ShapeStyle, direction: ShapeDirection | Uint8Array = 'ltr'): ShapedText | undefined => {
    // Levels that do not cover the text are not for it.
    if (typeof direction !== 'string' && direction.length !== text.length) direction = 'ltr'
    const primary = faceFor(style.fontFamily, style.bold, style.italic)
    if (!primary) return undefined
    const key = `${familyKey(style.fontFamily)}|${style.bold ? 1 : 0}${style.italic ? 1 : 0}|${typeof direction === 'string' ? direction : `L${direction.join('')}`}|${style.features ?? ''}|${style.simpleFeatures ?? ''}|${style.lang ?? ''}|${text}`
    let shaped = cache.get(key)
    if (shaped === undefined) {
      shaped = shapeEm(text, style, direction, primary)
      // An entry costs its glyphs plus the UTF-16 units of its key, which holds the text: text no font here can set
      // has no glyphs, and would otherwise be kept at any length.
      const cost = glyphsOf(shaped) + key.length
      cachedGlyphs += cost
      // Oldest out, by entries and by what they hold; an entry too large for the budget alone is not kept.
      while (cache.size && (cache.size >= maxEntries || cachedGlyphs > maxGlyphs)) {
        const oldest = cache.keys().next().value!
        cachedGlyphs -= glyphsOf(cache.get(oldest)) + oldest.length
        cache.delete(oldest)
      }
      if (cachedGlyphs <= maxGlyphs) cache.set(key, shaped)
      else cachedGlyphs -= cost
    }
    if (!shaped) return undefined
    // Spacing is added to the cached shape, as advances are scaled: the glyphs chosen do not depend on either.
    const sizePx = style.fontSizePt * PX_PER_PT, trackPx = (style.letterSpacingPt ?? 0) * PX_PER_PT
    return { parts: shaped.parts, em: shaped.em, spaced: shaped.spaced, sizePx, trackPx, width: Math.max(0, shaped.em * sizePx + shaped.spaced * trackPx), source: { text, style, direction, primary } } as Shaped
  }

  /** Cluster edges are wanted by search and selection only: the text is shaped again for them, and nothing is kept. */
  const carets = (shaped: ShapedText): Float32Array | undefined => {
    const { source, sizePx, trackPx } = shaped as Shaped
    if (!source || disposed) return undefined
    const clusters: number[] = []
    if (!shapeEm(source.text, source.style, source.direction, source.primary, clusters)) return undefined
    const edges = new Float32Array(source.text.length * 2)
    for (let c = 0; c < clusters.length; c += CLUSTER_FIELDS) {
      const start = clusters[c], end = clusters[c + 1], rtl = clusters[c + 6] === 1
      const left = clusters[c + 2] * sizePx + clusters[c + 3] * trackPx, right = clusters[c + 4] * sizePx + clusters[c + 5] * trackPx
      const pieces = graphemes(source.text.slice(start, end)), share = (right - left) / (pieces.length || 1)
      pieces.forEach((piece, k) => {
        const lead = rtl ? right - k * share : left + k * share, trail = rtl ? lead - share : lead + share
        for (let unit = start + piece.start; unit < start + piece.start + piece.text.length; unit++) { edges[unit * 2] = lead; edges[unit * 2 + 1] = trail }
      })
    }
    return edges
  }

  const paint = (ctx: CanvasRenderingContext2D, text: ShapedText, x: number, y: number, mode: 'fill' | 'stroke' = 'fill'): void => {
    const { parts, sizePx, trackPx } = text as Shaped
    for (const part of parts) {
      const { loaded, slant, embolden } = part.used
      ctx.beginPath()
      for (let i = 0; i < part.ids.length; i++) {
        const outline = outlineOf(loaded, part.ids[i], maxOutlines)
        const ox = x + part.xs[i] * sizePx + part.gaps[i] * trackPx, oy = y - part.ys[i] * sizePx
        const at = outline.at
        // Font units are y up; an italic made from an upright font leans each point by its height.
        const px = (k: number): number => ox + (at[k] + (slant ? at[k + 1] * SYNTHETIC_SLANT : 0)) * sizePx
        const py = (k: number): number => oy - at[k + 1] * sizePx
        let k = 0
        for (const op of outline.ops) {
          if (op === 'M') { ctx.moveTo(px(k), py(k)); k += 2 }
          else if (op === 'L') { ctx.lineTo(px(k), py(k)); k += 2 }
          else if (op === 'Q') { ctx.quadraticCurveTo(px(k), py(k), px(k + 2), py(k + 2)); k += 4 }
          else if (op === 'C') { ctx.bezierCurveTo(px(k), py(k), px(k + 2), py(k + 2), px(k + 4), py(k + 4)); k += 6 }
          else ctx.closePath()
        }
      }
      if (mode === 'stroke') { ctx.stroke(); continue }
      ctx.fill()
      if (embolden) {
        ctx.save()
        ctx.strokeStyle = ctx.fillStyle
        ctx.lineWidth = sizePx * SYNTHETIC_BOLD_EM
        ctx.lineJoin = 'round'
        ctx.stroke()
        ctx.restore()
      }
    }
  }

  const fontBox = (style: Pick<ShapeStyle, 'fontFamily' | 'bold' | 'italic' | 'fontSizePt'>): ShaperFontBox | undefined => {
    const face = faceFor(style.fontFamily, style.bold, style.italic)
    if (!face) return undefined
    const sizePx = style.fontSizePt * PX_PER_PT, { box } = face.loaded
    return { ascent: box.ascent * sizePx, descent: box.descent * sizePx, gap: box.gap * sizePx }
  }

  const inkBox = (text: ShapedText): { ascent: number; descent: number } => {
    const { parts, sizePx } = text as Shaped
    let ascent = 0, descent = 0
    for (const part of parts) {
      for (let i = 0; i < part.ids.length; i++) {
        const extents = part.used.loaded.font.glyphExtents(part.ids[i])
        if (!extents || (!extents.width && !extents.height)) continue
        const top = part.ys[i] + extents.yBearing / part.used.loaded.upem
        const bottom = top + extents.height / part.used.loaded.upem
        ascent = Math.max(ascent, top)
        descent = Math.max(descent, -bottom)
      }
    }
    return { ascent: ascent * sizePx, descent: descent * sizePx }
  }

  const shaper: TextShaper = {
    covers: style => !!faceFor(style.fontFamily, style.bold, style.italic),
    shape, paint, carets, fontBox, inkBox, levels: levelsOf,
    dispose: () => { disposed = true; families.clear(); used.clear(); cache.clear(); cachedGlyphs = 0; featureLists.clear() },
  }
  return { shaper, diagnostics, fontBytes, faces }
}
