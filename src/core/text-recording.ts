/** Optional recording protocol for renderers that know their logical source text. */
export const RECORD_TEXT = Symbol('officeview.recordText')
export interface LogicalTextSource {
  readonly text: string
  /** Paragraphs from one paint body share a scope and retain source order. */
  readonly scope?: object
  readonly order?: number
}
export interface LogicalTextRange {
  source: LogicalTextSource; start: number; end: number
  /** Optional physical viewport. Full source remains recorded; visible bands
   * and hit candidates are intersected with this caller-space rectangle. */
  clip?: { x: number; y: number; width: number; height: number;
    transform?: { a: number; b: number; c: number; d: number; e: number; f: number } }
  /** Optional measured ink in local alphabetic-baseline coordinates. */
  ink?: { ascent: number; descent: number }
  /** A source-ordered visual wrap/column can contain differently rotated runs. */
  line?: number
  /** Visual progression of a logical line, independent of individual glyph axes. */
  flow?: 'vertical'
  run?: number
  /** Absolute UTF-16 boundaries in the paragraph source. */
  graphemeBoundaries?: readonly number[]
  /** Appearance passes may paint offset ink while indexing this canonical band.
   * x/y are text coordinates under `transform` (or the current transform when
   * omitted); font, alignment and baseline are those of the recording call. */
  canonical?: {
    x: number; y: number; width: number
    transform?: { a: number; b: number; c: number; d: number; e: number; f: number }
  }
  /** Optional mapped visual geometry for curved ink (warp): the ink's mapped
   * polygon plus per-grapheme-cluster mapped centers, both in the recording
   * transform's coordinate space. Same logical record — never extra records;
   * search/highlights/hits may use it while copy stays canonical. */
  visual?: {
    polygon: ReadonlyArray<[number, number]>
    clusters?: ReadonlyArray<[number, number]>
    /** Small convex mesh cells covering the mapped band. Hit testing uses
     * this cell union (robust to global polygon winding on folded bands). */
    cells?: ReadonlyArray<readonly [[number, number], [number, number], [number, number], [number, number]]>
    /** Mesh triangles covering the mapped band (authoritative for containment;
     * triangles stay convex even when quads twist). */
    tris?: ReadonlyArray<readonly [[number, number], [number, number], [number, number]]>
    /** Per-grapheme-cluster mapped band bounds [x, y, width, height] in the
     * same order as `clusters`: the axis-aligned bound of the mapped mesh
     * cells for that cluster's own source interval. Highlights union these
     * (intersected with the viewport) instead of centering nominal font bands
     * on the cluster centers. Minimal type extension for the highlight
     * coverage fix: paint computes it where glyph advances are known. */
    bands?: ReadonlyArray<readonly [number, number, number, number]>
  }
}
/**
 * `logical` absent records source-less text, exactly as an intercepted `fillText` would but with a known width.
 * `prefixOf` names the paragraph source that source-less text introduces (a list item's marker): the index keeps it a
 * line of its own, and copy reads it just before that source's first line.
 * `edges` places each UTF-16 unit of `text` when the painter knows (shaped text, `TextShaper.carets`): the x of its
 * leading and of its trailing edge, from the text's left edge, in the units of `width`. Without them a unit is
 * placed in proportion to `width`.
 */
export type RecordText = (text: string, x: number, y: number, width: number, logical?: LogicalTextRange, prefixOf?: LogicalTextSource, edges?: ArrayLike<number>) => void
/** A text band's width and, when the painter knew them, the edges of each UTF-16 unit in it (`RecordText`). */
export interface UnitEdges { width: number; edges?: ArrayLike<number> }

/**
 * The stretches of a span's band that units [from, to) of its text cover, as fractions of its width, left to right.
 * One stretch in proportion to the width without edges; with them, the units' own extents, which are several
 * stretches when the range crosses a change of direction.
 */
export function spanRangeStretches(p: UnitEdges, units: number, from: number, to: number): Array<[number, number]> {
  const edges = p.edges
  if (!edges || edges.length !== units * 2 || !(p.width > 0)) { const len = units || 1; return [[from / len, to / len]] }
  const pieces: Array<[number, number]> = []
  for (let i = Math.max(0, from); i < Math.min(units, to); i++) {
    const a = edges[i * 2], b = edges[i * 2 + 1]
    pieces.push([Math.min(a, b), Math.max(a, b)])
  }
  pieces.sort((a, b) => a[0] - b[0])
  const out: Array<[number, number]> = []
  for (const piece of pieces) {
    const last = out[out.length - 1]
    if (last && piece[0] <= last[1] + 1e-3) last[1] = Math.max(last[1], piece[1])
    else out.push([piece[0], piece[1]])
  }
  return out.map(([left, right]) => [Math.max(0, left / p.width), Math.min(1, right / p.width)])
}

/**
 * The offset in a span's text (0 to `units`) whose caret is nearest `at`, a distance from the band's left edge in
 * the placement's units. In proportion to the width without edges; `rightToLeft` then reads the band from its right.
 */
export function spanOffsetAt(p: UnitEdges, units: number, at: number, rightToLeft = false): number {
  const edges = p.edges
  if (!edges || edges.length !== units * 2 || !units) {
    const ratio = p.width > 0 ? (rightToLeft ? p.width - at : at) / p.width : 0
    return Math.max(0, Math.min(units, Math.round(ratio * units)))
  }
  // The unit under the point, else the one nearest it.
  let best = 0, bestGap = Infinity
  for (let i = 0; i < units; i++) {
    const left = Math.min(edges[i * 2], edges[i * 2 + 1]), right = Math.max(edges[i * 2], edges[i * 2 + 1])
    const gap = at < left ? left - at : at > right ? at - right : 0
    if (gap < bestGap) { bestGap = gap; best = i }
    if (gap === 0 && right > left) break
  }
  const lead = edges[best * 2], trail = edges[best * 2 + 1]
  if (Math.abs(at - lead) <= Math.abs(at - trail)) return best
  // Past the unit: after every unit that shares its edges (the rest of its grapheme).
  let end = best + 1
  while (end < units && edges[end * 2] === lead && edges[end * 2 + 1] === trail) end++
  return end
}

/** Optional grouping hook: a painter about to paint one paragraph (DOCX) or
 * one cell (XLSX) calls `ctx[RECORD_GROUP]?.(key)`; `key` is the same object
 * for every line/segment of that paragraph or cell within one paint and
 * distinct otherwise. `undefined` ends the group. The library's own
 * recording context does not define it. */
export const RECORD_GROUP = Symbol('officeview.recordGroup')
export type RecordGroup = (key: object | undefined) => void
/** Optional decoration-ownership hook. A painter opens one scope per
 * decorated stretch of text: `ctx[PAINT_DECORATION]?.('text')` before each
 * piece of that text and `?.('line')` before each of its underline /
 * strike-through lines (alternating, in paint order), then `?.(false)` to
 * end the scope (in a finally). The server's occlusion observer uses it to
 * tie a decoration to the runs it decorates; the library's own recording
 * context does not define it. */
export const PAINT_DECORATION = Symbol('officeview.paintDecoration')
export type PaintDecoration = (phase: 'text' | 'line' | false) => void
/** Optional hook for text drawn as paths (Word equations under officeMath).
 * For each drawn line the painter calls `ctx[PAINT_MATH](line, draw)` when
 * the hook is defined, and `draw()` itself otherwise; the hook calls `draw`
 * (which paints the line's glyphs) exactly once. `line` gives the drawn box
 * in current user space and the paint it was drawn with. A broken display
 * equation calls it once per line with one `equation` key: line 0 carries
 * the text, the others `''`. The server's occlusion observer records the
 * text as one run that is servable only when every line of the equation
 * stays visible: on the same surface, or, for an equation broken across
 * pages, on the page with its first line once the following pages' lines
 * are proven visible too; the library's own recording
 * context does not define it. */
export const PAINT_MATH = Symbol('officeview.paintMath')
export interface PaintMathLine {
  text: string
  x: number; y: number; width: number; height: number
  paint: unknown
  /** Shared by every line of one broken display equation; absent for a one-line equation. */
  equation?: object
  line: number
  lines: number
}
export type PaintMath = (line: PaintMathLine, draw: () => void) => void
export type TextRecordingContext = CanvasRenderingContext2D & { [RECORD_TEXT]?: RecordText; [RECORD_GROUP]?: RecordGroup; [PAINT_DECORATION]?: PaintDecoration; [PAINT_MATH]?: PaintMath }

/** UTF-16 boundaries, shared by layout and public selection carets. */
type GraphemeSegmenter = { segment(text: string): Iterable<{ segment: string; index: number }> }
type GraphemeSegmenterCtor = new (locale?: string, options?: { granularity: string }) => GraphemeSegmenter
// Constructing a segmenter is costly (ICU setup) and text layout calls this per
// run, so one instance is kept per host constructor; segment() is stateless.
const PRINTABLE_ASCII = /^[\x20-\x7e]*$/
let segmenterCache: { ctor: GraphemeSegmenterCtor; segmenter: GraphemeSegmenter } | null = null
export function graphemes(text: string): Array<{ text: string; start: number }> {
  // Intl.Segmenter is present in supported browsers/Node; the fallback retains
  // combining marks and ZWJ sequences even on an older JS host.
  // Printable ASCII has no extending or joining code points (and no CR LF
  // pair): every character is its own cluster, as UAX #29 segments it.
  if (PRINTABLE_ASCII.test(text)) {
    const out = new Array<{ text: string; start: number }>(text.length)
    for (let i = 0; i < text.length; i++) out[i] = { text: text[i], start: i }
    return out
  }
  const Segmenter = (Intl as unknown as { Segmenter?: GraphemeSegmenterCtor }).Segmenter
  if (Segmenter) {
    if (segmenterCache?.ctor !== Segmenter) segmenterCache = { ctor: Segmenter, segmenter: new Segmenter(undefined, { granularity: 'grapheme' }) }
    return [...segmenterCache.segmenter.segment(text)].map(s => ({ text: s.segment, start: s.index }))
  }
  const out: Array<{ text: string; start: number }> = []
  let offset = 0, joined = false, regionalCount = 0
  for (const char of text) {
    const regional = /\p{Regional_Indicator}/u.test(char)
    if (out.length && (joined || char === '\u200d' || /[\p{M}\p{Emoji_Modifier}\u{E0020}-\u{E007F}]/u.test(char) || regional && regionalCount % 2 === 1)) out[out.length - 1].text += char
    else out.push({ text: char, start: offset })
    joined = char === '\u200d'; regionalCount = regional ? regionalCount + 1 : 0; offset += char.length
  }
  return out
}
export function snapGrapheme(text: string, offset: number, edge: 'nearest' | 'floor' | 'ceil' = 'nearest'): number {
  const at = Math.max(0, Math.min(text.length, offset))
  for (const cluster of graphemes(text)) {
    const end = cluster.start + cluster.text.length
    if (at > cluster.start && at < end) return edge === 'floor' ? cluster.start : edge === 'ceil' ? end : at - cluster.start <= end - at ? cluster.start : end
  }
  return at
}
