/**
 * DOCX layout + paint. Coordinates are CSS px (96dpi): 1pt = 96/72 px.
 * Text measurement uses a real Canvas2D measureText (via a provided measure
 * function) so widths match what we paint.
 */
import { paintChartPlaceholder } from '../drawing/content-paint'
import type { DocxMathBox, DocxMathContext, DocxMathLayout } from './math-types'
import { blocksHaveMath, documentParagraphs } from './math-blocks'
import { wordDrawnEquationText } from './math-text'
import type { XmlNode } from '../core/xml'
import { PAGE_BREAK, firstLineWithoutMarker, type DocxBlock, type DocxDocument, type DocxFloating, type DocxImage, type DocxInline, type DocxListMarkerFormat, type DocxMath, type DocxParagraph, type DocxSection, type DocxTable, type DocxTableCell, type DocxTableRow, type DocxTextRun, type TableCellBorder } from './types'
import { paintDrawing } from './drawing'
import type { ContentImageAsset, ContentPaintAssets } from '../drawing/content'
import { fontFamilyCss, hasComplexScript } from './styles'
import { AUTO_SPACE_EM, autoSpaceBetween, breaksBetween, eastAsianUnits, endsWithHangingMark, isEastAsianBreakable, isEastAsianScript, isEastAsianText, scriptStretches, unsqueezed } from './east-asian'
import { AT_LEAST_EXTRA_ABOVE, AUTO_EXTRA_ABOVE, ESTIMATED_LINE_PX_PER_PT, ESTIMATED_PARAGRAPH_SHARE, lineMetrics, singleLineHeightPx } from './line-metrics'
import { withFallbackFonts } from '../core/fonts/fallback'
import type { FontResolver } from '../core/fonts/register'
import { emuToPx } from '../core/geometry'
import { twipsToPx } from '../core/geometry'
import { resolveColor } from '../core/color'
import { paintWatermark, type ResolvedWatermark, type WatermarkOptions } from '../core/watermark'
import { layoutTextBody } from '../drawing/text-layout'
import { clusterOrientation } from '../drawing/vertical-orientation'
import { graphemes, PAINT_DECORATION, PAINT_MATH, RECORD_GROUP, RECORD_TEXT, type LogicalTextRange, type LogicalTextSource, type TextRecordingContext } from '../core/text-recording'
import type { DrawingTextParagraph, LocalAffine, TextDirection } from '../drawing/text'
import type { TextShaper } from '../core/shaping/types'
import { visualOrder } from '../core/shaping/bidi-order'
import { runFeatures, shapedFor, withShaper } from './shaped-measure'

export interface RunStyle {
  fontFamily: string
  fontSizePt: number
  bold: boolean
  italic: boolean
  /** Word's OpenType settings for the run (`runFeatures`); read only when text is shaped. */
  features?: string
  /**
   * The embedding level of each UTF-16 unit of the text this style is measured and drawn with, when its paragraph
   * holds right-to-left text and a shaper resolved it (`MeasureFn.levels`). Absent for text that is all left to right.
   */
  levels?: Uint8Array
}

export type MeasureFn = ((text: string, style: RunStyle) => number) & {
  metrics?: (style: RunStyle, text?: string) => { ascent: number; descent: number; normalHeight?: number }
  /** The font's own ascent and descent (canvas `fontBoundingBox`), px; undefined where the canvas has none. A shaped font also gives its line gap. */
  fontBox?: (style: RunStyle) => { ascent: number; descent: number; gap?: number } | undefined
  /**
   * A shaper's bidi levels for a paragraph's text, one per UTF-16 unit; undefined when it is left to right throughout.
   * With it, lines are ordered by the Unicode bidirectional algorithm; without it, a right-to-left paragraph's pieces
   * are only reversed.
   */
  levels?: (text: string, rtl: boolean) => Uint8Array | undefined
}

export interface Segment {
  /**
   * The space before this piece that no character makes, px, already in `penOffset`: the gap between East Asian text and
   * a Latin letter or digit (`w:autoSpaceDE`, `DN`), and what a justified line of East Asian text adds.
   */
  gapBeforePx?: number
  text: string
  run: DocxTextRun
  style: RunStyle
  widthPx: number
  /**
   * Pen advance (px) accumulated before this segment, including any inline
   * image widths. Relative to `line.xPx + alignOffset`; lets the painter place
   * text after inline images correctly.
   */
  penOffset?: number
  /** Absolute page-space affine for direction-rotated glyphs. Absent means ordinary horizontal flow paint at the accumulated pen. */
  transform?: LocalAffine
  logical?: LogicalTextRange
  /** An equation (or one line of a display equation) drawn in place of `text`. When drawn, `text` is what it shows
   * (`wordDrawnEquationText`: no hidden limit), recorded for search, copy and screen readers. */
  math?: DocxMathBox
  /** Paints `math`: the package's `draw`, carried from the math context so this module imports no math code. */
  drawMath?: DocxMathContext['draw']
  /** The colour `math` is drawn in: the equation's own (`DocxMath.runProps`), else the run's. */
  mathColor?: string
  /** One line of a broken display equation: `equation` is shared by all its lines (line 0 carries the text). */
  mathLine?: { equation: object; line: number; lines: number }
  /** A word broken at a soft hyphen: `text` ends with the painted '-', which `logical` leaves out of the source. */
  softHyphen?: true
  /** The width a justified line adds after this gap (px); it widens the gap's recorded band, never its paint. */
  justifyPx?: number
}

/** White space as UAX #9 rule L1 means it (Bidi_Class WS): a no-break space is not, though `trim` removes it. */
const BIDI_SPACES = /^[ \u1680\u2000-\u200a\u2028\u205f\u3000]*$/
/** How many `BIDI_SPACES` characters end `text`; scanned from the end, so a long run inside the text costs nothing. */
function trailingBidiSpaces(text: string): number {
  let at = text.length
  while (at > 0 && BIDI_SPACES.test(text[at - 1])) at--
  return text.length - at
}

function shiftedImageClip(clip: ImageBox['clip'], x: number, y: number): ImageBox['clip'] {
  return clip ? { ...clip, xPx: clip.xPx + x, yPx: clip.yPx + y } : undefined
}

/** Shift a line vertically, keeping direction-rotated segment placements glued to it. */
function shiftLineY(line: LineBox, dy: number): LineBox {
  if (dy === 0) return line
  return {
    ...line,
    yPx: line.yPx + dy,
    baselinePx: line.baselinePx === undefined ? undefined : line.baselinePx + dy,
    inlineImages: line.inlineImages?.map((box) => ({ ...box, yPx: box.yPx + dy, clip: shiftedImageClip(box.clip, 0, dy) })),
    segs: line.segs.map((seg) =>
      seg.transform ? { ...seg, transform: { ...seg.transform, f: seg.transform.f + dy } } : seg
    ),
  }
}

export interface LineBox {
  yPx: number
  xPx: number
  widthPx: number
  segs: Segment[]
  align: DocxParagraph['align']
  /** true for the last line of its paragraph (no justification stretch). */
  isParagraphEnd: boolean
  heightPx: number
  /** Width of the content area this line flows in (page column or table cell). */
  contentWidthPx: number
  /** The width of a closing mark standing past the right margin at the line's end (`w:overflowPunct`): part of `widthPx`, outside what is aligned. */
  hangPx?: number
  /**
   * List marker drawn before the text (first line only): `widthPx` from its left edge to the text's. `pieces` are its
   * stretches of one font, side by side; without them it takes the look of the line's first run.
   */
  marker?: { text: string; widthPx: number; pieces?: { text: string; style: RunStyle; widthPx: number }[]; color?: string }
  inlineImages?: Array<{ image: DocxImage; xPx: number; yPx: number; widthPx: number; heightPx: number; clip?: ImageBox['clip'] }>
  baselinePx?: number
  logical?: LogicalTextRange
  defaultStyle?: RunStyle
  bidi?: boolean
  /** Identity shared by every line of one laid-out paragraph (RECORD_GROUP key). */
  paragraph?: object
}

export interface PageLayout {
  widthPx: number
  heightPx: number
  lines: LineBox[]
  /** Tables painted beneath the text lines. */
  tables: TableBox[]
  /** Inline images in flow order. */
  images: ImageBox[]
  header?: HFBlock
  footer?: HFBlock
  /** Footnotes positioned on this page. */
  footnotes?: {
    lines: LineBox[]
    separator?: { xPx: number; yPx: number; widthPx: number }
  }
  /** Endnotes positioned on this page (typically final page). */
  endnotes?: {
    lines: LineBox[]
    separator?: { xPx: number; yPx: number; widthPx: number }
  }
  /** In a document with footnotes: the bottom of the page's content area, where its footnote area ends. */
  contentBottomPx?: number
  /** Repeating-content overflow or bounded field convergence limitations. */
  diagnostics?: Array<'repeated-content-overflow' | 'field-layout-nonconvergence' | 'footnote-overflow' | 'endnote-overflow' | 'math-linear-fallback'>
}

/** Page header or footer content, positioned in page-relative px. */
export interface HFBlock {
  paragraphs: DocxParagraph[]
  blocks?: DocxBlock[]
  footer?: boolean
  /** Physical section margins, independent of story/paragraph/cell origins. */
  margins?: { top: number; bottom: number; left: number; right: number }
  clipTopPx?: number
  clipBottomPx?: number
  imageIndex?: Map<CollectedDocImage, number>
  yPx: number
  xPx: number
  widthPx: number
  defaults: { fontFamily: string; fontSizePt: number }
  /** Set only when these blocks hold an equation, so that layout at paint time draws it like the body. */
  math?: DocxMathContext
}

/** Image placed on a page. Coordinates are page-relative px. */
export interface ImageBox {
  xPx: number
  yPx: number
  widthPx: number
  heightPx: number
  /** Index into the document's decoded image list (set by the caller). */
  imageIndex: number
  drawing?: DocxImage['drawing']
  /** The chart card painted when this selected fallback picture fails to decode (spec 6.3). */
  chartFallback?: DocxImage['chartFallback']
  /** Physical cell viewport for directional inline images that exceed its bounds. */
  clip?: { xPx: number; yPx: number; widthPx: number; heightPx: number }
  /** Set for floating (wp:anchor) images: drawn behind text and out of flow. */
  repeated?: 'header' | 'footer'
  floating?: {
    behindDoc: boolean
    relativeHeight: number
    wrap: 'none' | 'square' | 'tight' | 'through' | 'topAndBottom'
    /** The sides of the picture text may use; absent means both. */
    wrapText?: DocxFloating['wrapText']
    /** The space text keeps from the picture, px; absent means the default gap at the sides and none above or below. */
    distPx?: { top: number; bottom: number; left: number; right: number }
  }
}

/** Rect geometry for one table cell (page-relative, after layout). */
export interface TableCellBox {
  xPx: number
  yPx: number
  widthPx: number
  heightPx: number
  fill?: string
  borders?: { left?: string; right?: string; top?: string; bottom?: string; tl2br?: string; tr2bl?: string }
  borderSpecs?: Partial<Record<'left' | 'right' | 'top' | 'bottom' | 'tl2br' | 'tr2bl', TableCellBorder>>
}

export interface TableRowBox {
  yPx: number
  heightPx: number
  cells: TableCellBox[]
}

export interface TableBox {
  xPx: number
  yPx: number
  widthPx: number
  rows: TableRowBox[]
}

/** What an equation line leaves between its equations' ink and the neighbouring lines, in em of the text size. */
const MATH_LINE_CLEARANCE_EM = 0.1
/** Exact line spacing keeps the layout's original baseline: 1.35 × 0.8 of the size, in px per pt, below the top. */
const EXACT_BASELINE_EM = 1.35 * 0.8
const TAB_STOP_PX = twipsToPx(720) // 0.5 inch

/** Build a measure function on any 2D context, memoized by style key. */
export function createMeasurer(ctx: CanvasRenderingContext2D, familyCss: (family: string) => string = fontFamilyCss): MeasureFn {
  const cache = new Map<string, number>()
  const measure: MeasureFn = (text, style) => {
    const key = `${text}\u0000${style.fontFamily}|${style.fontSizePt}|${style.bold ? 1 : 0}|${style.italic ? 1 : 0}`
    const hit = cache.get(key)
    if (hit !== undefined) return hit
    ctx.font = fontCss(style, familyCss)
    const w = ctx.measureText(unsqueezed(text)).width
    cache.set(key, w)
    return w
  }
  measure.metrics = (style, text = 'Mg') => {
    ctx.font = fontCss(style, familyCss)
    const m = ctx.measureText(text)
    return { ascent: m.actualBoundingBoxAscent, descent: m.actualBoundingBoxDescent,
      normalHeight: (m.fontBoundingBoxAscent ?? (m as TextMetrics & { emHeightAscent?: number }).emHeightAscent ?? m.actualBoundingBoxAscent) + (m.fontBoundingBoxDescent ?? (m as TextMetrics & { emHeightDescent?: number }).emHeightDescent ?? m.actualBoundingBoxDescent) }
  }
  const boxes = new Map<string, { ascent: number; descent: number } | undefined>()
  measure.fontBox = (style) => {
    const font = fontCss(style, familyCss)
    if (boxes.has(font)) return boxes.get(font)
    ctx.font = font
    const m = ctx.measureText('Mg')
    const box = m.fontBoundingBoxAscent === undefined || m.fontBoundingBoxDescent === undefined
      ? undefined
      : { ascent: m.fontBoundingBoxAscent, descent: m.fontBoundingBoxDescent }
    boxes.set(font, box)
    return box
  }
  return measure
}

export function fontCss(s: RunStyle, familyCss: (family: string) => string = fontFamilyCss): string {
  const parts: string[] = []
  if (s.italic) parts.push('italic')
  if (s.bold) parts.push('bold')
  parts.push(`${s.fontSizePt}pt`)
  parts.push(familyCss(s.fontFamily))
  return parts.join(' ')
}

/** The document's default text style: what a line without runs of its own is set in. */
function defaultRunStyle(defaults: { fontFamily: string; fontSizePt: number }): RunStyle {
  return { fontFamily: defaults.fontFamily, fontSizePt: defaults.fontSizePt, bold: false, italic: false }
}

/** The document's default run style and tab distance; `openType` false when its settings turn OpenType features off. */
type LayoutDefaults = { fontFamily: string; fontSizePt: number; openType?: boolean; tabStopTwips?: number; expandLineBreaks?: boolean }

function runStyleOf(run: DocxTextRun, defaults: LayoutDefaults): RunStyle {
  const baseSize = run.fontSizePt ?? defaults.fontSizePt
  const fontSizePt = run.vertAlign === 'superscript' || run.vertAlign === 'subscript' ? Math.max(6, baseSize * 0.7) : baseSize
  return {
    fontFamily: run.fontFamily ?? defaults.fontFamily,
    fontSizePt,
    bold: !!run.bold,
    italic: !!run.italic,
    features: runFeatures(run, fontSizePt, defaults.openType),
  }
}

/**
 * The style and colour an equation is drawn in: the run's, under the equation's own properties (`DocxMath.runProps`).
 * Super/subscript scale it like text (×0.7, 6 pt floor), through `runStyleOf`.
 */
function mathStyleOf(run: DocxTextRun, defaults: { fontFamily: string; fontSizePt: number }): { style: RunStyle; color?: string } {
  const props = run.math?.runProps
  return { style: runStyleOf(props ? { ...run, ...props } : run, defaults), color: props?.color ?? run.color }
}

export interface Token {
  kind: 'text' | 'break' | 'tab' | 'image' | 'math'
  text: string
  run: DocxTextRun
  style: RunStyle
  image?: DocxImage
  math?: DocxMathBox
  /** The colour `math` is drawn in (the equation's own, else the run's). */
  mathColor?: string
  /** A display equation line, on a line of its own; `placed` when the package's jc placed it (its `x` holds). */
  display?: { placed: boolean; jc?: DocxMathLayout['jc'] }
  /** Which line of its display equation this is (`Segment.mathLine`). */
  mathLine?: Segment['mathLine']
  /** Offset of the token's first source character in its paragraph's source text (`paragraphSourceText`). */
  sourceStart: number
  /** A break between the lines of one display equation: not a manual line break, so not in the source. */
  sourceless?: true
}

/**
 * What a token contributes to its paragraph's searchable text: text without soft hyphens, a tab as `\t`, a manual
 * line break as `\n`, an equation's drawn text (once, on a display equation's first line), an inline picture as U+FFFC.
 */
function tokenSourceText(token: Omit<Token, 'sourceStart'>): string {
  switch (token.kind) {
    case 'text': return token.text.replace(/\u00AD/g, '')
    case 'tab': return '\t'
    case 'break': return token.sourceless ? '' : '\n'
    case 'math': return token.text
    case 'image': return '\uFFFC'
  }
}

/**
 * The part of a line's height that a multiple of single spacing adds below its text, px. Word lets it pass the bottom
 * of the page: a line stands on the page where its text fits (seen in a Word for Mac PDF, issue #259).
 */
const spacingBelow = new WeakMap<LineBox, number>()
/** Where a line's text ends: what must fit on the page. */
const textBottomOf = (line: LineBox): number => line.yPx + line.heightPx - (spacingBelow.get(line) ?? 0)

/** For a line ended by a line break: the source offset just after that break. */
const lineBreakEnds = new WeakMap<LineBox, number>()

/** A paragraph's searchable text, from its tokens: every painted piece's `logical` range indexes it. */
export function paragraphSourceText(tokens: Token[]): string {
  return tokens.map(tokenSourceText).join('')
}

const mathLayouts = new WeakMap<DocxMathContext, WeakMap<XmlNode, Map<string, DocxMathLayout | null>>>()

/**
 * The package's layout of an equation element at `fontSizePt`: inline, or display within `width` px. Undefined when
 * the package refuses it (its runs then keep their linear text). Remembered per math context, element, size and width:
 * layout repeats for every pass and every page.
 */
function laidOutMath(math: DocxMathContext, equation: DocxMath, fontSizePt: number, width?: number): DocxMathLayout | undefined {
  let byNode = mathLayouts.get(math)
  if (!byNode) mathLayouts.set(math, byNode = new WeakMap())
  let byKey = byNode.get(equation.node)
  if (!byKey) byNode.set(equation.node, byKey = new Map())
  const key = width === undefined ? `inline ${fontSizePt}` : `display ${fontSizePt} ${width}`
  const known = byKey.get(key)
  if (known !== undefined) return known ?? undefined
  const laid = math.layoutEquation(equation.node, equation.name, { fontSize: fontSizePt * (96 / 72), unitsPerPoint: 96 / 72, display: width !== undefined, ...(width === undefined ? {} : { width }) })
  byKey.set(key, laid ?? null)
  return laid
}

/** The laid-out box of an inline equation, or undefined when the package refuses it or it is not one line. */
function inlineMathBox(math: DocxMathContext, equation: DocxMath, fontSizePt: number): DocxMathBox | undefined {
  const laid = laidOutMath(math, equation, fontSizePt)
  return laid?.lines.length === 1 ? laid.lines[0] : undefined
}

/**
 * The lines of each display equation in `para`, by run, laid out once per `m:oMathPara` within `width` px. An element
 * the package refuses, or one where a run finds no line for its equation, is left out: all its runs keep their
 * linear text.
 */
function displayMathLines(para: DocxParagraph, defaults: { fontFamily: string; fontSizePt: number }, math: DocxMathContext, width: number): Map<DocxTextRun, { lines: DocxMathBox[]; placed: boolean; jc?: DocxMathLayout['jc'] }> {
  const byNode = new Map<XmlNode, DocxTextRun[]>()
  for (const run of para.inline?.flatMap(item => item.kind === 'image' ? [] : [item.run]) ?? para.runs) {
    if (!run.math?.display) continue
    const runs = byNode.get(run.math.node)
    if (runs) runs.push(run)
    else byNode.set(run.math.node, [run])
  }
  const out = new Map<DocxTextRun, { lines: DocxMathBox[]; placed: boolean; jc?: DocxMathLayout['jc'] }>()
  for (const runs of byNode.values()) {
    // The whole oMathPara is laid out at its first run's size: Word writes one size for all of an oMathPara's runs.
    const laid = laidOutMath(math, runs[0].math!, mathStyleOf(runs[0], defaults).style.fontSizePt, width)
    if (!laid) continue
    const linesOf = runs.map(run => laid.lines.filter(line => line.equation === run.math!.equation))
    // A text-less equation may lay out to no line (nothing to draw); one with text must have its lines.
    if (linesOf.some((lines, i) => lines.length === 0 && runs[i].text.length > 0)) continue
    // Without a jc (m:dispDef off and none authored) the package leaves the placement to the paragraph.
    runs.forEach((run, i) => out.set(run, { lines: linesOf[i], placed: laid.jc !== undefined, jc: laid.jc }))
  }
  return out
}

/** Text-less equations (`DocxInline` math items) the package refused, by math context: nothing marks them on a line. */
const refusedTextless = new WeakMap<DocxMathContext, WeakSet<DocxTextRun>>()
/** The paragraph behind a line's `paragraph` token, kept only for paragraphs holding a text-less equation. */
const textlessParagraphs = new WeakMap<object, DocxParagraph>()

/**
 * Word sets each character of a run in the font of its script (`w:rFonts`). For a run set in its East Asian font: the
 * style its Latin characters take, when the run names another font for them.
 */
function latinStyleBeside(run: DocxTextRun, style: RunStyle): RunStyle | undefined {
  const latin = run.runFonts?.ascii ?? run.runFonts?.hAnsi
  if (!latin || run.runFonts?.eastAsia !== style.fontFamily || latin === style.fontFamily) return undefined
  return { ...style, fontFamily: latin }
}

function tokenize(para: DocxParagraph, defaults: { fontFamily: string; fontSizePt: number }, math?: DocxMathContext, displayWidth?: number): Token[] {
  const tokens: Token[] = []
  let sourceAt = 0
  /** Adds a token at the next offset of the paragraph's source text. */
  const push = (token: Omit<Token, 'sourceStart'>): void => {
    tokens.push({ ...token, sourceStart: sourceAt })
    sourceAt += tokenSourceText(token).length
  }
  const display = math && displayWidth !== undefined && (para.runs.some(run => run.math?.display) || para.inline?.some(item => item.kind === 'math' && item.run.math?.display)) ? displayMathLines(para, defaults, math, displayWidth) : undefined
  const inline = para.inline ?? [
    ...para.runs.map((run) => ({ kind: 'text' as const, run })),
    ...para.images.map((image) => ({ kind: 'image' as const, image }))
  ]
  for (const item of inline) {
    if (item.kind === 'image') {
      if (!item.image.floating)
        push({
          kind: 'image',
          image: item.image,
          text: '',
          run: { text: '' },
          style: runStyleOf({ text: '' }, defaults)
        })
      continue
    }
    const run = item.run
    const style = runStyleOf(run, defaults)
    if (run.breakBefore) push({ kind: 'break', text: '', run, style })
    if (run.text.length === 0 && item.kind !== 'math') continue
    // An inline equation is one unbreakable token; a refused one falls through to the stage 0 linear text below.
    const drawn = math && run.math ? mathStyleOf(run, defaults) : undefined
    const box = math && drawn && run.math && !run.math.display ? inlineMathBox(math, run.math, drawn.style.fontSizePt) : undefined
    // An equation drawn as paths records only what is drawn (a hidden n-ary limit is not); its linear text is what a
    // refused one shows in its place, below.
    if (box && drawn && run.math) {
      push({ kind: 'math', text: wordDrawnEquationText(run.math), run, style: drawn.style, math: box, mathColor: drawn.color })
      continue
    }
    // A display equation: one token per line, each on a line of its own. Only the first carries the drawn text, so
    // search and copy find it once.
    const lines = display?.get(run)
    if (lines && drawn && run.math) {
      const text = wordDrawnEquationText(run.math)
      lines.lines.forEach((line, i) => {
        if (i > 0) push({ kind: 'break', text: '', run, style, sourceless: true })
        push({ kind: 'math', text: i === 0 ? text : '', run, style: drawn.style, math: line, mathColor: drawn.color, display: { placed: lines.placed, jc: lines.jc }, mathLine: { equation: lines, line: i, lines: lines.lines.length } })
      })
      continue
    }
    // A text-less equation that is not drawn shows nothing; remembered so its page can say it fell back.
    if (item.kind === 'math') {
      if (math) {
        let refused = refusedTextless.get(math)
        if (!refused) refusedTextless.set(math, refused = new WeakSet())
        refused.add(run)
      }
      continue
    }
    const chunks = run.text.split(/([\t\n\f])/)
    for (const chunk of chunks) {
      if (chunk === '\t') push({ kind: 'tab', text: '', run, style })
      else if (chunk === '\n') push({ kind: 'break', text: '', run, style })
      // The body flow splits a paragraph at its manual page breaks (splitAtPageBreaks); anywhere else (a table cell,
      // header, footer or note) Word ignores one, not even breaking the line (measured in a cell, Word 16.115).
      else if (chunk === PAGE_BREAK) continue
      else if (chunk.length > 0) {
        const latin = latinStyleBeside(run, style)
        if (!latin) push({ kind: 'text', text: chunk, run, style })
        else for (const stretch of scriptStretches(chunk)) push({ kind: 'text', text: stretch.text, run, style: stretch.eastAsian ? style : latin })
      }
    }
  }
  return tokens
}

/** A list marker in stretches of one font: Word takes the font of each character by its script. */
function markerPieces(text: string, format: DocxListMarkerFormat, measure: MeasureFn, defaults: LayoutDefaults): { text: string; style: RunStyle; widthPx: number }[] {
  const fonts = format.run.runFonts, style = runStyleOf({ text, ...format.run }, defaults)
  const pieces: { text: string; style: RunStyle; widthPx: number }[] = []
  for (const ch of text) {
    const family = (hasComplexScript(ch) && fonts?.cs ? fonts.cs : isEastAsianScript(ch.codePointAt(0)!) || (format.eastAsianMarks && ch > '\u00ff') ? fonts?.eastAsia : ch < '\u0080' ? fonts?.ascii ?? fonts?.hAnsi : fonts?.hAnsi ?? fonts?.ascii) ?? style.fontFamily
    const last = pieces[pieces.length - 1]
    if (last?.style.fontFamily === family) last.text += ch
    else pieces.push({ text: ch, style: { ...style, fontFamily: family }, widthPx: 0 })
  }
  for (const piece of pieces) piece.widthPx = measure(piece.text, piece.style)
  return pieces
}

/**
 * Where a paragraph's first line starts, from its left indent, and the list marker before it. As in Word the marker
 * stands at the first line's own start (the left indent less its hanging part) and is part of the line: the text
 * follows after a tab, which goes to the left indent, or to the next default tab stop when the marker reaches past it.
 */
function firstLineStart(para: DocxParagraph, measure: MeasureFn, defaults: LayoutDefaults): { indent: number; marker?: LineBox['marker'] } {
  const start = twipsToPx(para.indentFirstLineTwips ?? 0), format = para.listMarkerFormat
  // the marker of a right-to-left item stands in a gutter beside the text, which takes the place of the hanging part
  if (para.listMarker && format && para.bidi) return { indent: Math.max(0, start) }
  if (!para.listMarker || !format || continuedParts.has(para)) return { indent: start }
  const pieces = markerPieces(para.listMarker, format, measure, defaults)
  const width = pieces.reduce((sum, piece) => sum + piece.widthPx, 0)
  const from = start - (format.align === 'right' ? width : format.align === 'center' ? width / 2 : 0), to = from + width
  let indent = to
  if (format.suffix === 'space') indent += measure(' ', pieces[pieces.length - 1].style)
  else if (!format.suffix) {
    const left = twipsToPx(para.indentLeftTwips ?? 0), stop = twipsToPx(defaults.tabStopTwips ?? 720)
    indent = to < 0 ? 0 : (Math.floor((left + to) / stop + 1e-6) + 1) * stop - left
  }
  return { indent, marker: { text: para.listMarker, widthPx: indent - from, pieces, ...(format.run.color ? { color: format.run.color } : {}) } }
}

/**
 * The gutter of a list marker whose format is not known: its width, reserved so wrapped lines align with the first
 * line. A marker with a format stands in the paragraph's indents instead (`firstLineStart`).
 */
function markerGutterOf(para: DocxParagraph, measure: MeasureFn, defaults: { fontFamily: string; fontSizePt: number }): number {
  if (!para.listMarker || (para.listMarkerFormat && !para.bidi)) return 0
  const markerStyle: RunStyle = {
    fontFamily: para.runs[0]?.fontFamily ?? defaults.fontFamily,
    fontSizePt: para.runs[0]?.fontSizePt ?? defaults.fontSizePt,
    bold: !!para.runs[0]?.bold,
    italic: !!para.runs[0]?.italic
  }
  return measure(`${para.listMarker} `, markerStyle)
}

/**
 * The searchable text of a paragraph laid out in `parts` (one body paragraph split at its manual page breaks): the
 * parts' texts one after the other, as `layoutParagraph` records them with `source.start` continuing from each part's
 * `sourceEnd`. Each part is tokenized at the width `layoutParagraph` lays it out in.
 */
function partsSourceText(parts: DocxParagraph[], measure: MeasureFn, defaults: { fontFamily: string; fontSizePt: number }, contentWidth: number, math: DocxMathContext | undefined): string {
  return parts.map(part => {
    const usable = contentWidth - twipsToPx(part.indentLeftTwips ?? 0) - twipsToPx(part.indentRightTwips ?? 0) - markerGutterOf(part, measure, defaults)
    return paragraphSourceText(tokenize(part, defaults, math, usable))
  }).join('')
}

/**
 * Lay one paragraph into lines. Returns laid lines and the y after the
 * paragraph (including after-spacing).
 */
function layoutParagraph(
  para: DocxParagraph,
  measure: MeasureFn,
  opts: {
    contentX: number
    contentWidth: number
    startY: number
    defaults: LayoutDefaults
    /**
     * Free horizontal bands at a given y range, after subtracting floating
     * objects. Undefined/empty means "no float here, use the full column".
     */
    floatBands?: (yTop: number, yBottom: number) => Array<{ x: number; width: number }> | undefined
    /** Where a line spanning yTop..yBottom must move down to, to clear the floats text may not sit beside. */
    clearBelow?: (yTop: number, yBottom: number) => number | undefined
    /** The nearest bottom (distB included) of the floats text wraps beside on yTop..yBottom: where the bands change. */
    floatEdge?: (yTop: number, yBottom: number) => number | undefined
    /** Draw inline equations (set once the math font is loaded); without it they stay linear text. */
    math?: DocxMathContext
    /**
     * The source this paragraph's pieces record into, and the offset its text starts at there (a paragraph laid out
     * in parts shares one). Without it the paragraph gets a source of its own, starting at 0.
     */
    source?: { source: LogicalTextSource; start: number }
    /**
     * Lay out only the rest of the paragraph, as continuation lines (no first-line indent, no list marker): text from
     * source offset `textFrom` on, and inline pictures after the first `imagesFrom`. A continued footnote re-wraps this
     * way on a page whose column differs.
     */
    resume?: { textFrom: number; imagesFrom: number }
  }
): { lines: LineBox[]; endY: number; sourceEnd: number } {
  const lines: LineBox[] = []
  const paragraph = {}
  if (para.inline?.some(item => item.kind === 'math')) textlessParagraphs.set(paragraph, para)
  const { contentX, contentWidth, startY, defaults } = opts
  const indentLeft = twipsToPx(para.indentLeftTwips ?? 0)
  const indentRight = twipsToPx(para.indentRightTwips ?? 0)
  const { indent: firstLineIndent, marker: placedMarker } = firstLineStart(para, measure, defaults)
  const markerGutter = markerGutterOf(para, measure, defaults)
  const fullUsable = contentWidth - indentLeft - indentRight - markerGutter
  // Nothing is laid out, but the paragraph's text still takes its place in a shared source.
  if (fullUsable <= 0) return { lines, endY: startY, sourceEnd: (opts.source?.start ?? 0) + paragraphSourceText(tokenize(para, defaults, opts.math, fullUsable)).length }

  // A right-to-left paragraph placed by reversing its pieces says so when it mixes directions. With a shaper its lines
  // are ordered by the bidi algorithm instead, so a report left by an earlier layout without one is withdrawn.
  const reportReversal = (): void => {
    if (!para.bidi || para.diagnostics?.some(d => d.feature === 'bidi-mixed-run-order')) return
    const hasRtl = para.runs.some(r => /[\u0590-\u05ff\u0600-\u06ff\u0700-\u074f\u0750-\u077f\u0780-\u07bf\u08a0-\u08ff]/.test(r.text))
    const hasLtr = para.runs.some(r => /[A-Za-z]/.test(r.text))
    if (hasRtl && hasLtr) {
      para.diagnostics ??= []
      para.diagnostics.push({
        kind: 'unsupported-text-alignment',
        feature: 'bidi-mixed-run-order',
        message: 'Mixed LTR/RTL runs within BiDi paragraph rendered with segment reversal; full Unicode BiDi algorithm deferred'
      })
    }
  }
  if (!measure.levels) reportReversal()
  else if (para.diagnostics?.some(d => d.feature === 'bidi-mixed-run-order')) para.diagnostics = para.diagnostics.filter(d => d.feature !== 'bidi-mixed-run-order')

  // Per-line band: a floating image narrows the column on the lines it spans.
  // Recomputed at each line start (Word snaps wrapping to line granularity).
  // The paragraph mark's style: the text metrics of a line that holds no text.
  const markStyle = runStyleOf({ ...para.paragraphMark } as DocxTextRun, defaults)
  let paragraphSingle: number | undefined
  /** The tallest single line any of the paragraph's runs makes (the mark's when it has no text), px. */
  const paragraphSingleHeight = (): number => {
    if (paragraphSingle === undefined) {
      paragraphSingle = 0
      for (const run of para.runs) if (run.text) paragraphSingle = Math.max(paragraphSingle, singleLineHeightPx(runStyleOf(run, defaults), measure))
      if (paragraphSingle === 0) paragraphSingle = singleLineHeightPx(markStyle, measure)
    }
    return paragraphSingle
  }
  /** The size the original estimate sized a paragraph by: its largest explicit text-run size, else the mark's, pt. */
  const estimatedParagraphSizePt = (): number => {
    let max = 0
    for (const run of para.runs) if (run.text) max = Math.max(max, run.fontSizePt ?? 0)
    return max > 0 ? max : para.paragraphMark?.fontSizePt ?? defaults.fontSizePt
  }
  const lineHeightEstimate = (): number => {
    const rule = para.lineSpacing?.rule
    if (rule === 'exact') return twipsToPx(para.lineSpacing!.value)
    if (rule === 'atLeast') return Math.max(twipsToPx(para.lineSpacing!.value), paragraphSingleHeight())
    return paragraphSingleHeight() * (rule === 'auto' ? para.lineSpacing!.value / 240 : 1)
  }
  let lineX = contentX
  // The first line is drawn shifted by its indent, so it has that much less room (more, with a hanging indent). A
  // display equation is placed by the package across the full width, without the indent.
  const firstUsable = para.runs.some(run => run.math?.display) ? fullUsable : Math.max(1, fullUsable - firstLineIndent)
  /** The room of the line about to start, before any float narrows it. */
  const openUsable = (): number => firstLine ? firstUsable : fullUsable
  let lineUsable = opts.resume ? fullUsable : firstUsable
  /** The room of the line about to start in a gap `bandWidth` wide beside a float. */
  const bandUsable = (bandWidth: number): number => Math.min(openUsable(), bandWidth - indentLeft - indentRight - markerGutter - Math.max(0, fullUsable - openUsable()))
  /**
   * Beside a float with room on both sides, Word fills the gap on the left and goes on in the gap on the right at the
   * same height (measured in Word 16.115): the gaps still to fill on the current row, left to right, with the row's
   * top and its tallest piece so far.
   */
  let rowGaps: Array<{ x: number; width: number }> = []
  let rowTop: number | undefined
  let rowHeight = 0
  const columnEnd = contentX + contentWidth
  /** Places the line's start among the floats; `need` is the width of what the line starts with. */
  const refreshBand = (need = 0): void => {
    if (segs.length > 0 || inlineImages.length > 0) return // this line is already positioned
    while (rowGaps.length) {
      const gap = rowGaps.shift()!
      // a later gap on the row starts at its own edge: the paragraph's left indent lies in the gap before it
      const usable = gap.width - (gap.x + gap.width >= columnEnd - 0.5 ? indentRight : 0)
      if (usable > 0 && usable >= need) {
        lineX = gap.x - indentLeft - markerGutter
        lineUsable = usable
        return
      }
    }
    if (rowTop !== undefined) {
      y = rowTop + rowHeight
      rowTop = undefined
      rowHeight = 0
    }
    for (;;) {
      // a top-and-bottom float takes the full width: the line starts below it
      const below = opts.clearBelow?.(y, y + lineHeightEstimate())
      if (below !== undefined && below > y) {
        y = below
        continue
      }
      const bands = opts.floatBands?.(y, y + lineHeightEstimate())
      if (!bands) {
        lineX = contentX
        lineUsable = openUsable()
        return
      }
      // As Word does (measured in Word 16.115): text uses a gap beside a float only when what starts the line fits
      // there, the leftmost such gap first; with none, the line moves down to where the float ends, never over it.
      // a right-to-left paragraph reads the row from its right gap (not measured in Word)
      const sorted = [...bands].sort((a, b) => para.bidi ? b.x - a.x : a.x - b.x)
      const first = sorted.findIndex(b => {
        const usable = bandUsable(b.width)
        return usable > 0 && usable >= need
      })
      if (first >= 0) {
        lineX = sorted[first].x
        lineUsable = bandUsable(sorted[first].width)
        rowGaps = sorted.slice(first + 1)
        return
      }
      const edge = opts.floatEdge?.(y, y + lineHeightEstimate())
      if (edge === undefined || edge <= y) {
        lineX = contentX
        lineUsable = openUsable()
        return
      }
      y = edge
    }
  }

  let firstLine = !opts.resume
  let y = startY
  let segs: Segment[] = []
  /** The current line holds a display equation line; `displayPlaced` when the package placed it. */
  let displayOnLine = false
  let displayPlaced = false
  let width = 0
  /** The style of the paragraph's latest line break: a line left without text is set in that style. */
  let breakStyle: RunStyle | undefined
  /** The tallest inline picture box on the current line (effect extents included), px. */
  let pictureHeight = 0
  /** Text and equation segments on the line; a tab's segment is not one. */
  let sizedSegs = 0
  /** The run styles of the spaces collapsed at the current line's start: they size a line that holds nothing else. */
  let collapsedSpaceStyles: RunStyle[] = []
  // Word's East Asian line rules, each on unless the paragraph or its style turns it off (issue #259).
  const kinsoku = para.kinsoku !== false, overflowPunct = para.overflowPunct !== false
  const autoSpaceDE = para.autoSpaceDE !== false, autoSpaceDN = para.autoSpaceDN !== false
  /** The last character of the text that ends the current line so far, with its size; none after a space, a tab, a picture or an equation. */
  let lineEnd: { cp: number; sizePt: number; note?: true } | undefined
  /** The pieces made of East Asian text alone: the next such character joins one instead of starting a piece. */
  const eastAsianPieces = new WeakSet<Segment>()
  let inlineImages: Array<{
    image: DocxImage
    offset: number
    width: number
    height: number
    top: number
    bottom: number
  }> = []

  /**
   * Readies the line for justification between its East Asian characters: cuts its pieces where one stands, drops the
   * space the line ends with, and returns the pieces the line may stretch before. Undefined on a line without such
   * text, which stretches at its spaces.
   */
  const splitForJustify = (): Set<Segment> | undefined => {
    const isEastAsian = (unit: string | undefined): boolean => !!unit && isEastAsianBreakable(unit.codePointAt(0)!)
    if (!segs.some(seg => !seg.math && eastAsianUnits(seg.text).some(isEastAsian))) return undefined
    // a tab is no such space, nor is a space with a picture after it
    const endsWithSpace = (): boolean => {
      const last = segs[segs.length - 1]
      return last.text === ' ' && !last.math && ownText[(last.logical?.start ?? sourceBase) - sourceBase] !== '\t' && !inlineImages.some(image => image.offset > (last.penOffset ?? 0))
    }
    while (segs.length > 1 && endsWithSpace()) width = segs.pop()!.penOffset ?? width
    const split: Segment[] = [], stretched = new Set<Segment>()
    let previous: string | undefined
    for (const seg of segs) {
      const units = seg.math ? [seg.text] : eastAsianUnits(seg.text)
      const texts: string[] = []
      units.forEach((unit, i) => {
        if (i && !isEastAsian(unit) && !isEastAsian(units[i - 1])) texts[texts.length - 1] += unit
        else texts.push(unit)
      })
      let pen = seg.penOffset ?? 0, start = seg.logical?.start ?? 0
      texts.forEach((text, i) => {
        const w = texts.length === 1 ? seg.widthPx : measure(text, seg.style)
        const piece: Segment = texts.length === 1 ? seg : { ...seg, text, widthPx: w, penOffset: pen, gapBeforePx: i ? undefined : seg.gapBeforePx, ...(seg.logical ? { logical: { ...seg.logical, start, end: start + text.length } } : {}) }
        const first = seg.math ? undefined : eastAsianUnits(text)[0]
        // at a space, and between two characters when one of them is East Asian
        if (previous === ' ' || (previous !== undefined && first !== ' ' && (isEastAsian(previous) || isEastAsian(first)))) stretched.add(piece)
        previous = seg.math ? '' : eastAsianUnits(text).pop() ?? ''
        split.push(piece)
        pen += w
        start += text.length
      })
    }
    segs = split
    return stretched
  }

  const flush = (isParagraphEnd: boolean, atLineBreak = false) => {
    // a line that holds nothing (an empty paragraph's) still keeps clear of floats
    refreshBand()
    const rule = para.lineSpacing?.rule
    const exact = rule === 'exact'
    // The line's text metrics, as Word sets them: the tallest gap + ascent and the deepest descent of the runs on the
    // line (on a line without text: its collapsed spaces', else the line break's that left it empty, else the
    // paragraph mark's; none on a line holding only pictures).
    let textTop = 0
    let textDescent = 0
    let maxSize = 0
    // every font on the line is an estimate (no metrics anywhere): the paragraph keeps the original spacing rule
    let estimated = segs.length > 0 || inlineImages.length === 0
    // A drawn equation counts as a run in the math font (as Word sets it, measured in Word 16.115): that font's line
    // gap + ascender and descender are its text metrics, so line spacing applies to them; its run's text font sets
    // nothing.
    const mathLine = opts.math?.lineMetrics
    const drawnInMathFont = (seg: Segment) => !!seg.math && !!mathLine
    for (const seg of segs) {
      if (!drawnInMathFont(seg)) continue
      const m = mathLine!(seg.style.fontSizePt * (96 / 72))
      estimated = false
      textTop = Math.max(textTop, m.above)
      textDescent = Math.max(textDescent, m.below)
      maxSize = Math.max(maxSize, seg.style.fontSizePt)
    }
    const textStyles = segs.length ? segs.filter(seg => !drawnInMathFont(seg)).map(seg => seg.style) : inlineImages.length ? [] : collapsedSpaceStyles.length ? collapsedSpaceStyles : [breakStyle ?? markStyle]
    for (const style of textStyles) {
      const m = lineMetrics(style, measure)
      if (!m.estimated) estimated = false
      textTop = Math.max(textTop, m.gap + m.ascent)
      textDescent = Math.max(textDescent, m.descent)
      maxSize = Math.max(maxSize, style.fontSizePt)
    }
    // A list marker larger than the text of its line counts as text of its size there, so it stays inside the line.
    // One no larger sizes nothing, whatever its font, and exact spacing keeps the text's baseline.
    const textSize = maxSize || markStyle.fontSizePt
    const tallMarker = firstLine && !exact ? placedMarker?.pieces?.filter(piece => piece.style.fontSizePt > textSize) ?? [] : []
    for (const { style } of tallMarker) {
      const m = lineMetrics(style, measure)
      if (!m.estimated) estimated = false
      textTop = Math.max(textTop, m.gap + m.ascent)
      textDescent = Math.max(textDescent, m.descent)
    }
    // An inline picture sits on the text baseline, with the text's descent kept below it (as in Word) so descenders
    // and the next line never collide with it.
    const pictureDescent = inlineImages.length && segs.length ? textDescent : 0
    const naturalAbove = Math.max(textTop, pictureHeight)
    const natural = naturalAbove + Math.max(textDescent, pictureDescent)
    let h: number
    let below = 0
    // the baseline's depth below the line's top
    let above: number
    if (exact) {
      h = twipsToPx(para.lineSpacing!.value)
      // pictures stand on the line's bottom; text keeps the original baseline
      above = inlineImages.length ? h : maxSize * EXACT_BASELINE_EM
    } else if (rule === 'atLeast' && estimated) {
      // the original rule: the 0.9 share of the minimum, on the text's own baseline
      h = Math.max(sizedSegs || inlineImages.length || tallMarker.length ? natural : 0, twipsToPx(para.lineSpacing!.value) * ESTIMATED_PARAGRAPH_SHARE)
      above = naturalAbove
    } else if (rule === 'atLeast') {
      h = Math.max(twipsToPx(para.lineSpacing!.value), natural)
      above = naturalAbove + (h - natural) * AT_LEAST_EXTRA_ABOVE
    } else {
      const mult = rule === 'auto' ? para.lineSpacing!.value / 240 : 1
      if (estimated) {
        // the original rule: a line without text (a tab alone sizes nothing) is the paragraph share alone
        h = Math.max(sizedSegs || inlineImages.length || tallMarker.length ? natural : 0, estimatedParagraphSizePt() * ESTIMATED_LINE_PX_PER_PT * mult * ESTIMATED_PARAGRAPH_SHARE)
      } else {
        h = Math.max(natural, (textTop + textDescent) * mult)
        below = (h - natural) * (1 - AUTO_EXTRA_ABOVE)
      }
      above = naturalAbove + (h - natural) * AUTO_EXTRA_ABOVE
    }
    // A line holding an equation sits on one baseline shared with its text. The line keeps its text height (leading
    // and spacing included) and grows only by what the equations and pictures stand proud of the text metrics, above
    // and below, plus the clearance that text metrics carry beyond their ink (MATH_LINE_CLEARANCE_EM of the size) so
    // tall equations on consecutive lines do not touch. Lines without equations are untouched, and exact spacing
    // keeps its height.
    const holdsMath = segs.some(seg => seg.math)
    if (holdsMath) {
      let boxAscent = pictureHeight
      let boxDescent = 0
      // As Word sets it (measured in Word 16.115): beyond the math font's own line (counted above with the text
      // metrics), the equation's ink keeps the font's MathLeading clear above it and nothing below.
      let mathAbove = 0
      let mathBelow = 0
      for (const seg of segs) {
        if (seg.math) {
          boxAscent = Math.max(boxAscent, seg.math.ascent)
          boxDescent = Math.max(boxDescent, seg.math.descent)
          if (mathLine) {
            const m = mathLine(seg.style.fontSizePt * (96 / 72))
            mathAbove = Math.max(mathAbove, seg.math.ascent + m.leading)
            mathBelow = Math.max(mathBelow, seg.math.descent)
          }
        }
      }
      if (exact) above = h - boxDescent
      else if (mathLine) {
        const ascentExcess = Math.max(0, Math.max(mathAbove, pictureHeight) - naturalAbove)
        const descentExcess = Math.max(0, mathBelow - textDescent)
        h += ascentExcess + descentExcess
        above += ascentExcess
      } else {
        const clearance = maxSize * (96 / 72) * MATH_LINE_CLEARANCE_EM
        const ascentExcess = Math.max(0, boxAscent + clearance - naturalAbove)
        const descentExcess = Math.max(0, boxDescent + clearance - textDescent)
        h += ascentExcess + descentExcess
        above += ascentExcess
      }
    }
    // A placed display equation line starts where the package measured from: the usable width it was given leaves
    // no room for a first-line or hanging indent, so that indent does not apply to it.
    const lineIndent = indentLeft + (firstLine && !displayPlaced ? firstLineIndent : 0) + markerGutter
    const marker = !firstLine ? undefined : placedMarker ?? (para.listMarker && !continuedParts.has(para) ? { text: para.listMarker, widthPx: markerGutter } : undefined)
    // A closing mark standing past the margin (`w:overflowPunct`) is outside what is aligned and justified: the text
    // before it is set to the margin, and the mark follows it.
    const ending = segs[segs.length - 1]
    // a mark in a piece of its own is told by the character before it, in the piece before
    const endingText = ending && (ending.text.length === 1 ? (segs[segs.length - 2]?.text ?? '') : '') + ending.text
    const hang = overflowPunct && ending && !ending.math && width > lineUsable && endsWithHangingMark(endingText)
      ? measure(ending.text.slice(-1), ending.style) : 0
    // A line that a mark hangs from is full, so it stretches even where the paragraph ends (seen in a Word for Mac PDF).
    // A line the document says not to stretch at its line break (`w:doNotExpandShiftReturn`) is left as set, mark or not.
    const keptAtBreak = atLineBreak && defaults.expandLineBreaks === false
    const stretches = para.align === 'justify' && !keptAtBreak && (!isParagraphEnd || hang > 0)
    const stretched = stretches && !para.bidi && !paraLevels ? splitForJustify() : undefined
    // the text before a hanging mark ends at the margin, and the mark follows it
    if (hang > 0) stretched?.delete(segs[segs.length - 1])
    const set = width - hang
    const alignOffset =
      para.align === 'center' ? (lineUsable - set) / 2 : para.align === 'right' ? lineUsable - set : 0
    // Non-final justified lines expand EVERY gap. Images and text must resolve to
    // the SAME expanded pen, so neither can overlap the other.
    // A line of East Asian text also stretches between its characters.
    const gaps = stretched ? stretched.size : segs.reduce((n, s) => n + (s.text === ' ' ? 1 : 0), 0)
    const room = stretched ? Math.max(0, lineUsable - set) : lineUsable - set
    const extra = stretches && gaps > 0 ? room / gaps : 0
    const gapsBefore = (offset: number): number => {
      let n = 0
      for (const s of segs) if (stretched ? stretched.has(s) && (s.penOffset ?? 0) <= offset : s.text === ' ' && (s.penOffset ?? 0) < offset) n++
      return n
    }
    const boxes = inlineImages.map((i) => ({
      image: i.image,
      xPx: lineX + lineIndent + alignOffset + i.offset + extra * gapsBefore(i.offset),
      yPx: y + above - (i.height + i.bottom),
      widthPx: i.width,
      heightPx: i.height
    }))
    if (extra !== 0) {
      let gapsSoFar = 0
      for (const seg of segs) {
        if (stretched?.has(seg)) {
          gapsSoFar++
          seg.gapBeforePx = (seg.gapBeforePx ?? 0) + extra
        }
        if (seg.penOffset !== undefined) seg.penOffset += extra * gapsSoFar
        if (!stretched && seg.text === ' ') {
          gapsSoFar++
          // a right-to-left line re-packs its pens below without the stretch: only a stretched gap records it
          if (extra > 0 && (!para.bidi || displayPlaced)) seg.justifyPx = extra
        }
      }
    }
    // Visual order follows direction alone: right-packed pen offsets span
    // the content width, so left/center/justify alignment offsets position
    // the ordered line box unchanged. Gating on alignment would silently
    // render explicit-left RTL paragraphs in LTR order.
    const isBidiRtl = !!para.bidi
    // A right-to-left line is packed from its text's widths alone, with or without a picture, so it is ordered either
    // way; a left-to-right line holding a picture keeps its pens, and only its words are ordered (`orderWords`).
    if (paraLevels && !displayPlaced && (isBidiRtl || !inlineImages.length) && orderLine()) { /* placed in visual order */ }
    else if (isBidiRtl && !displayPlaced) {
      let rightOffset = width
      for (const seg of segs) {
        rightOffset -= seg.widthPx
        seg.penOffset = rightOffset
      }
    } else if (paraLevels) orderWords()
    lines.push({
      yPx: y,
      xPx: lineX + lineIndent,
      widthPx: extra > 0 ? lineUsable + hang : width,
      ...(hang > 0 ? { hangPx: hang } : {}),
      segs,
      align: displayPlaced ? 'left' : para.align,
      isParagraphEnd,
      heightPx: h,
      contentWidthPx: lineUsable,
      marker,
      bidi: isBidiRtl,
      paragraph,
      ...(boxes.length ? { inlineImages: boxes } : {}),
      baselinePx: y + above,
    })
    if (below > 0) spacingBelow.set(lines[lines.length - 1], below)
    y += h
    // the original rule again: the paragraph as a whole is never shorter than the minimum
    if (rule === 'atLeast' && estimated) y = Math.max(y, startY + twipsToPx(para.lineSpacing!.value))
    if (rowGaps.length && !isParagraphEnd) {
      // the row goes on in the next gap: the next piece starts at this one's top
      rowTop ??= lines[lines.length - 1].yPx
      rowHeight = Math.max(rowHeight, h)
      y = rowTop
    } else if (rowTop !== undefined) {
      y = Math.max(y, rowTop + Math.max(rowHeight, h))
      rowTop = undefined
      rowHeight = 0
      rowGaps = []
    } else rowGaps = []
    segs = []
    lineEnd = undefined
    collapsedSpaceStyles = []
    sizedSegs = 0
    width = 0
    pictureHeight = 0
    inlineImages = []
    displayOnLine = false
    displayPlaced = false
    lineX = contentX
    // every caller clears `firstLine` right after a flush that does not end the paragraph
    lineUsable = fullUsable
  }

  const isNoteNumber = (run: DocxTextRun): boolean => !!(run.footnoteReference || run.endnoteReference)

  /** The range of `length` source characters from the token offset `at`, on the line being filled. */
  const rangeOf = (at: number, length: number): LogicalTextRange => ({ source, start: sourceBase + at, end: sourceBase + at + length, line: lines.length })

  const pushSeg = (text: string, run: DocxTextRun, style: RunStyle, w: number, logical: LogicalTextRange, extra?: Pick<Segment, 'math' | 'drawMath' | 'mathColor' | 'mathLine' | 'softHyphen'>) => {
    segs.push({ text, run, style, widthPx: w, penOffset: width, logical, ...extra })
    sizedSegs++
    width += w
    const last = extra?.math ? undefined : text.codePointAt(text.length - (text.length > 1 && text.charCodeAt(text.length - 1) >= 0xdc00 && text.charCodeAt(text.length - 1) <= 0xdfff ? 2 : 1))
    lineEnd = last === undefined ? undefined : { cp: last, sizePt: style.fontSizePt, ...(isNoteNumber(run) ? { note: true as const } : {}) }
  }

  /**
   * `style` for the `length` source characters at token offset `at`, carrying their embedding levels when any is not
   * zero; `hyphen` adds the level of the last one for a painted soft hyphen.
   */
  const leveled = (style: RunStyle, at: number, length: number, hyphen = false): RunStyle => {
    if (!paraLevels) return style
    const slice = paraLevels.subarray(at, at + length)
    if (slice.length !== length || !slice.some(level => level !== 0)) return style.levels ? { ...style, levels: undefined } : style
    if (!hyphen) return { ...style, levels: slice }
    const levels = new Uint8Array(length + 1)
    levels.set(slice)
    levels[length] = slice[length - 1]
    return { ...style, levels }
  }

  /**
   * Places the line's pieces in visual order (UAX #9 rules L1 and L2) from the levels resolved for the paragraph.
   * False when every piece is left to right, so the line is already in order.
   */
  const orderLine = (): boolean => {
    if (!paraLevels || !segs.length) return false
    const base = para.bidi ? 1 : 0
    // Rule L1 holds inside a piece too: a word ending the line with a space the tokenizer does not break at (an en
    // space) gives that space up as a piece of its own at the paragraph's level, so it is placed at the line's end.
    let last = segs.length - 1
    while (last >= 0 && !segs[last].math && BIDI_SPACES.test(segs[last].text)) last--
    const ending = last >= 0 && !segs[last].math ? segs[last] : undefined, own = ending?.style.levels
    const trailing = ending && own?.length === ending.text.length ? trailingBidiSpaces(ending.text) : 0
    if (ending && own && trailing && own.subarray(own.length - trailing).some(level => level !== base)) {
      const cut = ending.text.length - trailing, text = ending.text.slice(0, cut)
      const textStyle: RunStyle = { ...ending.style, levels: own.subarray(0, cut) }
      const spaceStyle: RunStyle = { ...ending.style, levels: base ? new Uint8Array(trailing).fill(base) : undefined }
      const pen = ending.penOffset ?? 0, textWidth = Math.min(ending.widthPx, measure(text, textStyle))
      const range = ending.logical
      segs.splice(last, 1,
        { ...ending, text, style: textStyle, widthPx: textWidth, ...(range ? { logical: { ...range, end: range.end - trailing } } : {}) },
        // The space takes what is left of the measured width, so the line's width and the pens after it stand.
        { ...ending, text: ending.text.slice(cut), style: spaceStyle, widthPx: ending.widthPx - textWidth, penOffset: pen + textWidth, ...(range ? { logical: { ...range, start: range.end - trailing } } : {}) })
    }
    const items = segs.map((seg, i) => {
      const from = (seg.logical?.start ?? sourceBase) - sourceBase, to = (seg.logical?.end ?? sourceBase) - sourceBase
      let level = Infinity
      for (let k = Math.max(0, from); k < to && k < paraLevels!.length; k++) level = Math.min(level, paraLevels![k])
      const pen = seg.penOffset ?? 0
      return {
        seg, level: level === Infinity ? base : level,
        // A right-to-left line is packed without the justified stretch, as it is without a shaper.
        advance: para.bidi ? seg.widthPx : (segs[i + 1]?.penOffset ?? pen + seg.widthPx) - pen,
        blank: !seg.math && BIDI_SPACES.test(seg.text), tab: ownText[from] === '\t',
      }
    })
    // L1: white space at the end of the line, and a tab with the white space before it, take the paragraph's level.
    for (let i = items.length - 1; i >= 0 && items[i].blank; i--) items[i].level = base
    items.forEach((item, i) => {
      if (!item.tab) return
      item.level = base
      for (let k = i - 1; k >= 0 && items[k].blank && !items[k].tab; k--) items[k].level = base
    })
    if (items.every(item => item.level === 0)) return false
    let pen = para.bidi ? width - items.reduce((sum, item) => sum + item.advance, 0) : segs[0].penOffset ?? 0
    for (const item of visualOrder(items)) {
      item.seg.penOffset = pen
      pen += item.advance
    }
    return true
  }

  /**
   * Where the line is not ordered as a whole (it holds an inline picture, whose place is kept), the pieces of each
   * word are still put in visual order inside the word's own span, as the shaper ordered the unsplit word.
   */
  const orderWords = (): void => {
    for (let i = 0; i < segs.length;) {
      let end = i
      while (end + 1 < segs.length && !segs[end].math && !segs[end + 1].math && segs[end].run === segs[end + 1].run && segs[end].style.levels !== segs[end + 1].style.levels
        && (segs[end].style.levels || segs[end + 1].style.levels) && segs[end].logical?.end === segs[end + 1].logical?.start && !BIDI_SPACES.test(segs[end].text) && !BIDI_SPACES.test(segs[end + 1].text)) end++
      if (end > i) {
        let pen = segs[i].penOffset ?? 0
        for (const item of visualOrder(segs.slice(i, end + 1).map(seg => ({ seg, level: seg.style.levels?.[0] ?? 0 })))) {
          item.seg.penOffset = pen
          pen += item.seg.widthPx
        }
      }
      i = end + 1
    }
  }

  /** `text` as one measured piece per stretch of one embedding level of `style.levels` (one piece when it has none). */
  const piecesOf = (text: string, style: RunStyle): { text: string; style: RunStyle; w: number; from: number }[] => {
    const levels = style.levels
    if (!levels || levels.every(level => level === levels[0])) return [{ text, style, w: measure(text, style), from: 0 }]
    const pieces: { text: string; style: RunStyle; w: number; from: number }[] = []
    for (let from = 0; from < text.length;) {
      let to = from + 1
      while (to < text.length && levels[to] === levels[from]) to++
      const piece = text.slice(from, to), pieceStyle: RunStyle = { ...style, levels: levels[from] ? levels.subarray(from, to) : undefined }
      pieces.push({ text: piece, style: pieceStyle, w: measure(piece, pieceStyle), from })
      from = to
    }
    return pieces
  }
  /** The width `text` takes on the line: the sum of the pieces it is placed as, so wrapping and placement agree. */
  const widthOf = (text: string, style: RunStyle): number => piecesOf(text, style).reduce((sum, piece) => sum + piece.w, 0)

  /**
   * Places `text` (source characters from token offset `at`; a painted soft hyphen is its last character) as one piece
   * per stretch of one embedding level, so the line can be ordered across word boundaries (rule L2): a word such as
   * Hebrew letters followed by Latin ones is two pieces, and its brackets and commas go where their level puts them.
   */
  const pushLeveled = (text: string, run: DocxTextRun, style: RunStyle, at: number, softHyphen: boolean) => {
    const sourceLength = text.length - (softHyphen ? 1 : 0)
    const pieces = piecesOf(text, style)
    pieces.forEach((piece, i) => pushSeg(piece.text, run, piece.style, piece.w, rangeOf(at + piece.from, Math.min(piece.from + piece.text.length, sourceLength) - piece.from),
      softHyphen && i === pieces.length - 1 ? { softHyphen: true } : undefined))
  }

  /** Places `word`, whose first source character is at token offset `at`; `whole` keeps it on this line though it passes the margin. */
  const pushWord = (word: string, run: DocxTextRun, base: RunStyle, at: number, whole = false): boolean => {
    const cleanWord = word.replace(/\u00AD/g, '')
    const style = leveled(base, at, cleanWord.length)
    const w = widthOf(cleanWord, style)
    // One closing mark may stand past the right margin (`w:overflowPunct`): the word fits when the rest of it does.
    const hang = overflowPunct && endsWithHangingMark(cleanWord.length === 1 && lineEnd ? String.fromCodePoint(lineEnd.cp) + cleanWord : cleanWord) ? measure(cleanWord.slice(-1), style) : 0
    // A quarter-em gap separates East Asian text from a Latin letter or a digit beside it (`w:autoSpaceDE`, `DN`),
    // never at the start of a line, nor beside a note's number (not measured).
    const first = cleanWord.codePointAt(0)
    const gap = lineEnd && !lineEnd.note && !isNoteNumber(run) && first !== undefined && width > 0 && (autoSpaceDE || autoSpaceDN) && autoSpaceBetween(lineEnd.cp, first, autoSpaceDE, autoSpaceDN)
      ? (isEastAsianText(String.fromCodePoint(first)) ? style.fontSizePt : lineEnd.sizePt) * (96 / 72) * AUTO_SPACE_EM : 0
    // a word with soft hyphens can start a line where its first part and a hyphen fit
    refreshBand(word.includes('\u00AD') ? widthOf(`${word.split('\u00AD')[0]}-`, leveled(base, at, word.split('\u00AD')[0].length, true)) : w - hang)
    // An oversized word on an empty line still attempts a soft-hyphen break;
    // words with no usable break fall through to whole-word overflow so the
    // retry in the caller always makes progress (no empty-line retry loop).
    if ((width > 0 && width + gap + w - hang > lineUsable) || (width === 0 && w > lineUsable && word.includes('\u00AD'))) {
      if (word.includes('\u00AD')) {
        const parts = word.split('\u00AD')
        let prefix = ''
        let consumed = 0
        for (let pIdx = 0; pIdx < parts.length - 1; pIdx++) {
          const candidate = (prefix ? prefix + parts[pIdx] : parts[pIdx]) + '-'
          const candidateW = widthOf(candidate, leveled(base, at, candidate.length - 1, true))
          if (width + candidateW <= lineUsable) {
            prefix = prefix ? prefix + parts[pIdx] : parts[pIdx]
            consumed = pIdx + 1
          } else {
            break
          }
        }
        if (prefix.length > 0) {
          // Rejoin the unconsumed parts: slicing by prefix length would
          // miscount once several parts (and their separators) are consumed.
          // The painted hyphen is not in the source: the range covers the prefix alone.
          const hyphenated = prefix + '-'
          const hyphenStyle = leveled(base, at, prefix.length, true)
          pushLeveled(hyphenated, run, hyphenStyle, at, true)
          flush(false)
          firstLine = false
          const remainder = parts.slice(consumed).join('\u00AD')
          return pushWord(remainder, run, base, at + prefix.length)
        }
      }
      // East Asian text that no line can hold whole (a row of marks that may not start a line): it is cut wherever
      // the line is full, starting on this line.
      if (w - hang > fullUsable && !word.includes('\u00AD') && isEastAsianText(cleanWord)) {
        const units = eastAsianUnits(cleanWord)
        let take = 0, taken = ''
        while (take < units.length - 1 && width + gap + widthOf(taken + units[take], leveled(base, at, taken.length + units[take].length)) <= lineUsable) taken += units[take++]
        if (take === 0 && width === 0) taken = units[take++]
        if (take > 0) {
          width += gap
          pushLeveled(taken, run, leveled(base, at, taken.length), at, false)
          flush(false)
          firstLine = false
          return pushWord(cleanWord.slice(taken.length), run, base, at + taken.length)
        }
      }
      if (width > 0 && !whole) return false // needs new line
    }
    // East Asian text is broken a character at a time but painted in pieces: a character joins the piece before it.
    const before = segs[segs.length - 1]
    const eastAsian = isEastAsianText(cleanWord)
    if (gap === 0 && before && lineEnd && eastAsian && eastAsianPieces.has(before) && before.run === run && before.style === style && before.logical?.end === sourceBase + at
      && before.logical.line === lines.length && Math.abs((before.penOffset ?? 0) + before.widthPx - width) < 0.01) {
      before.text += cleanWord
      before.widthPx += w
      before.logical = { ...before.logical, end: before.logical.end + cleanWord.length }
      width += w
      lineEnd = { cp: cleanWord.codePointAt(cleanWord.length - (cleanWord.length > 1 && cleanWord.charCodeAt(cleanWord.length - 1) >= 0xdc00 && cleanWord.charCodeAt(cleanWord.length - 1) <= 0xdfff ? 2 : 1))!, sizePt: style.fontSizePt }
      return true
    }
    width += gap
    const placedFrom = segs.length
    pushLeveled(cleanWord, run, style, at, false)
    // the gap belongs to the piece after it: a highlight or an underline on both sides runs across it
    if (gap > 0 && segs[placedFrom]) segs[placedFrom].gapBeforePx = gap
    if (eastAsian && segs.length === placedFrom + 1 && style.levels === undefined) eastAsianPieces.add(segs[placedFrom])
    return true
  }

  /**
   * What the full line gives up to the next one when text starting with `next` begins it: the characters back to the
   * last place where a line may end. The rules hold across pieces too (another run, or a run's other font). Nothing when
   * no East Asian text is there, or when the whole line would go: it then ends where it is full.
   */
  const takeBack = (next: number, nextRun: DocxTextRun, nextAt: number): Segment[] => {
    const kept = segs.slice(), taken: Segment[] = []
    let after = next, afterRun = nextRun, afterAt = sourceBase + nextAt
    for (;;) {
      const last = kept[kept.length - 1]
      if (!last?.text || last.math || last.softHyphen || last.text === ' ' || last.style.levels || !last.logical) break
      if (inlineImages.some(image => image.offset >= (last.penOffset ?? 0) + last.widthPx - 0.01)) break
      const units = eastAsianUnits(last.text), ending = units[units.length - 1], before = [...last.text].pop()!.codePointAt(0)!
      // two pieces of one run, side by side in its text, are one word set in two fonts
      const oneWord = last.run === afterRun && last.logical.end === afterAt
      if (!(oneWord || isEastAsianBreakable(ending.codePointAt(0)!) || isEastAsianBreakable(after)) || breaksBetween(before, after, kinsoku)) break
      kept.pop()
      if (units.length > 1 && isEastAsianText(last.text)) {
        const w = measure(ending, last.style), cut = last.logical.end - ending.length
        const rest: Segment = { ...last, text: last.text.slice(0, -ending.length), widthPx: last.widthPx - w, logical: { ...last.logical, end: cut } }
        if (eastAsianPieces.has(last)) eastAsianPieces.add(rest)
        kept.push(rest)
        taken.unshift({ ...last, text: ending, widthPx: w, logical: { ...last.logical, start: cut } })
      } else taken.unshift(last)
      after = taken[0].text.codePointAt(0)!
      afterRun = last.run
      afterAt = taken[0].logical!.start
    }
    if (!taken.length || !kept.some(seg => seg.text !== ' ')) return []
    segs = kept
    sizedSegs -= taken.length
    const last = segs[segs.length - 1]
    width = (last.penOffset ?? 0) + last.widthPx
    return taken
  }

  /** Whether `word` goes on, in another font, the word the line ends with: next to it in one run, with no place between them where a line may end. */
  const continuesWord = (word: string, run: DocxTextRun, at: number): boolean => {
    const last = segs[segs.length - 1]
    if (!last?.text || last.text === ' ' || last.run !== run || last.logical?.end !== sourceBase + at) return false
    const before = [...last.text].pop()!.codePointAt(0)!, after = word.codePointAt(0)!
    return !isEastAsianBreakable(before) && !isEastAsianBreakable(after) && !breaksBetween(before, after, kinsoku)
  }

  /** Places `word` on the line, or on a new one when it does not fit, with what the line may not end with. */
  const placeWord = (word: string, run: DocxTextRun, style: RunStyle, at: number): void => {
    if (pushWord(word, run, style, at)) return
    const sameWord = continuesWord(word, run, at)
    const taken = takeBack(word.codePointAt(0)!, run, at)
    // a word in two fonts that no line holds stays whole and passes the margin, as a word in one font does
    if (sameWord && !taken.length) return void pushWord(word, run, style, at, true)
    flush(false)
    firstLine = false
    for (const seg of taken) placeWord(seg.text, seg.run, seg.style, seg.logical!.start - sourceBase)
    if (pushWord(word, run, style, at, sameWord)) return
    flush(false)
    firstLine = false
    pushWord(word, run, style, at)
  }

  const tokens = tokenize(para, defaults, opts.math, fullUsable)
  const ownText = paragraphSourceText(tokens)
  // Resolved once for the paragraph, before its lines are broken (UAX #9): each word is then measured and drawn with
  // its own levels, and each line ordered from them.
  const paraLevels = measure.levels?.(ownText, !!para.bidi)
  const source: LogicalTextSource = opts.source?.source ?? { text: ownText }
  const sourceBase = opts.source?.start ?? 0
  const resume = opts.resume
  let imagesSeen = 0

  for (let i = 0; i < tokens.length; i++) {
    const token = tokens[i]
    if (resume) {
      // already shown: pictures before `imagesFrom`, and every other piece that starts before `textFrom`
      if (token.kind === 'image') {
        if (imagesSeen++ < resume.imagesFrom) continue
      } else if (token.kind !== 'text' && token.sourceStart < resume.textFrom) continue
    }
    // A display equation line stands alone: whatever follows it (other than the break that ends it) starts a new line.
    if (displayOnLine && token.kind !== 'break') {
      flush(false)
      firstLine = false
    }
    if (token.kind === 'math' && token.math && token.display) {
      if (segs.length > 0 || inlineImages.length > 0) {
        flush(false)
        firstLine = false
      }
      refreshBand()
      // The package laid the equation out across the full column. Beside a float the band is narrower: a line that
      // does not fit there goes below the float (bounded: the bands end with the float).
      const banded = () => lineX !== contentX || lineUsable !== openUsable()
      for (let guard = 0; banded() && token.math.width > lineUsable && guard < 10_000; guard++) {
        y += Math.max(1, lineHeightEstimate())
        refreshBand()
      }
      pushSeg(token.text, token.run, token.style, token.math.width, rangeOf(token.sourceStart, token.text.length), { math: token.math, drawMath: opts.math?.draw, mathColor: token.mathColor, ...(token.mathLine ? { mathLine: token.mathLine } : {}) })
      // The package's jc placement (margins, wrapIndent, centerGroup) positions it within the line, not the paragraph.
      if (token.display.placed) {
        let x = token.math.x ?? 0
        // In a band, the same placement within the band: right and centred lines move by the width the float takes
        // (all of it, or half), and the line stays within the band.
        if (banded()) {
          const share = token.display.jc === 'right' ? 1 : token.display.jc === 'left' ? 0 : 0.5
          x = Math.min(Math.max(0, x - (fullUsable - lineUsable) * share), Math.max(0, lineUsable - token.math.width))
        }
        segs[0].penOffset = x
        width += x
        displayPlaced = true
      }
      displayOnLine = true
      continue
    }
    if (token.kind === 'math' && token.math) {
      const w = token.math.width
      refreshBand(w)
      if (width > 0 && width + w > lineUsable) {
        flush(false)
        firstLine = false
        refreshBand(w)
      }
      pushSeg(token.text, token.run, token.style, w, rangeOf(token.sourceStart, token.text.length), { math: token.math, drawMath: opts.math?.draw, mathColor: token.mathColor })
      continue
    }
    if (token.kind === 'image' && token.image) {
      const image = token.image,
        w = emuToPx(image.widthEmu),
        h = emuToPx(image.heightEmu)
      if (w <= 0 || h <= 0) continue
      refreshBand(w)
      if (width > 0 && width + w > lineUsable + 0.01) {
        flush(false)
        firstLine = false
        refreshBand(w)
      }
      const top = emuToPx(image.effectExtentEmu?.top ?? 0),
        bottom = emuToPx(image.effectExtentEmu?.bottom ?? 0)
      inlineImages.push({ image, offset: width, width: w, height: h, top, bottom })
      width += w
      lineEnd = undefined
      pictureHeight = Math.max(pictureHeight, top + h + bottom)
      continue
    }
    if (token.kind === 'break') {
      // a line the break leaves without text is set in the break's own run style
      breakStyle = token.style
      flush(false, true)
      firstLine = false
      // the line consumed the break: the rest of the paragraph starts after it
      if (!token.sourceless) lineBreakEnds.set(lines[lines.length - 1], sourceBase + token.sourceStart + 1)
      continue
    }
    if (token.kind === 'tab') {
      // a tab that starts a line places it among the floats first
      refreshBand()
      // advance to next 0.5in tab stop relative to indent
      const tabWidth = TAB_STOP_PX
      const cur =
        lineX - contentX + (firstLine ? indentLeft + firstLineIndent : indentLeft) + width
      const next = Math.floor(cur / tabWidth) * tabWidth + tabWidth
      const w = Math.max(0, next - cur)
      segs.push({ text: ' ', run: token.run, style: token.style, widthPx: w, penOffset: width, logical: rangeOf(token.sourceStart, 1) })
      width += w
      lineEnd = undefined
      continue
    }
    // text: split into words on spaces. Offsets count source characters: a soft hyphen is not one.
    let word = ''
    /** The last character of `word`, kept apart: reading it back from a string still being built is slow. */
    let wordEnd = 0
    let wordAt = 0
    let softHyphens = 0
    for (let c = 0; c < token.text.length; c++) {
      const ch = token.text[c]
      const at = token.sourceStart + c - softHyphens
      // resuming: skip the shown text (a word broken at a soft hyphen resumes with its unshown part)
      if (resume && at < resume.textFrom) {
        if (ch === '\u00AD') softHyphens++
        continue
      }
      if (ch === ' ') {
        if (word) {
          placeWord(word, token.run, token.style, wordAt)
          word = ''
        }
        // spaces collapse at line start; measured inside line. A space not painted leaves its offset unused.
        if (width > 0) {
          const w = measure(' ', token.style)
          if (width + w <= lineUsable) {
            segs.push({ text: ' ', run: token.run, style: token.style, widthPx: w, penOffset: width, logical: rangeOf(at, 1) })
            width += w
            lineEnd = undefined
          }
          // else drop trailing space at wrap point
        } else collapsedSpaceStyles.push(token.style)
      } else {
        // East Asian text has no spaces: a line may end between two of its characters (`breaksBetween`).
        const code = ch.charCodeAt(0)
        const low = code >= 0xdc00 && code <= 0xdfff
        const cp = low ? 0 : code >= 0xd800 && code <= 0xdbff ? token.text.codePointAt(c)! : code
        // (two characters below the dashes never have a break between them: most of a Latin text)
        if (word && !low && (cp >= 0x2014 || wordEnd >= 0x2014)) {
          if (breaksBetween(wordEnd, cp, kinsoku)) {
            placeWord(word, token.run, token.style, wordAt)
            word = ''
          }
        }
        if (!word) wordAt = at
        word += ch
        if (!low) wordEnd = cp
        if (ch === '\u00AD') softHyphens++
      }
    }
    if (word) placeWord(word, token.run, token.style, wordAt)
  }
  flush(true)

  return { lines, endY: y, sourceEnd: sourceBase + ownText.length }
}

function sectionMargins(section: DocxSection) {
  return {
    top: twipsToPx(section.margins.topTwips),
    bottom: twipsToPx(section.margins.bottomTwips),
    left: twipsToPx(section.margins.leftTwips),
    right: twipsToPx(section.margins.rightTwips),
  }
}

/** Ordered models are authoritative, including explicit empty arrays. */
function repeatedBlocks(section: DocxSection, kind: 'header' | 'footer' | 'firstHeader' | 'firstFooter'): DocxBlock[] | undefined {
  return section[`${kind}Blocks`] ?? section[kind]?.map(paragraph => ({ kind: 'p', paragraph }))
}
function blockParagraphs(blocks: DocxBlock[]): DocxParagraph[] {
  return blocks.flatMap(block => block.kind === 'p' ? [block.paragraph] : block.table.rows.flatMap(row => row.cells.flatMap(cell => cell.paragraphs)))
}
/** Unique images in document order; body indices precede all repeated content.
 * Vector drawings that carry textbox paragraphs contribute their nested
 * images depth-first (cycles impossible through the seen set), so a textbox
 * asset keeps its source position directly after its owning placement. */
export type CollectedDocImage = ContentImageAsset & Partial<Omit<DocxImage, 'data' | 'mime'>>
export function collectDocImages(document: DocxDocument): CollectedDocImage[] {
  const out: CollectedDocImage[] = [], seen = new Set<ContentImageAsset>()
  const shapesSeen = new Set<import('./types').DocxDrawingShape>()
  const shapes = (items: import('./types').DocxDrawingShape[]): void => {
    for (const shape of items) {
      if (shapesSeen.has(shape)) continue
      shapesSeen.add(shape)
      if (shape.image) push(shape.image)
      if (shape.children) shapes(shape.children)
    }
  }
  const push = (image: CollectedDocImage): void => {
    if (seen.has(image)) return
    seen.add(image)
    out.push(image)
    const drawing = image.drawing
    if (drawing?.kind === 'textbox') for (const paragraph of drawing.paragraphs) for (const nested of paragraph.images ?? []) push(nested)
    if (drawing?.kind === 'diagram') shapes(drawing.shapes)
  }
  const collect = (blocks: DocxBlock[]) => {
    for (const paragraph of blockParagraphs(blocks)) for (const image of paragraph.images ?? []) push(image)
  }
  for (const section of document.sections) collect(section.blocks ?? section.paragraphs.map(paragraph => ({ kind: 'p', paragraph })))
  for (const section of document.sections) for (const kind of ['header', 'footer', 'firstHeader', 'firstFooter'] as const) collect(repeatedBlocks(section, kind) ?? [])
  // Note content lays out into page footers/endnotes: its images need asset
  // indexing and decoding like body images. Comments are never laid out, so
  // their images stay out of the collection.
  for (const notes of [document.footnotes, document.endnotes]) {
    for (const note of notes ?? []) {
      for (const paragraph of blockParagraphs(note.blocks)) for (const image of paragraph.images ?? []) push(image)
    }
  }
  return out
}

/** NUMPAGES may change wrapping. Keep conservative bounds across at most eight passes. */
export function layoutDocx(document: DocxDocument, measure: MeasureFn, options?: DocxLayoutOptions): PageLayout[] {
  // Stage 0's diagnostic comes back before anything else: the latest layout decides it.
  restoreLinearTextDiagnostics(document)
  const pages = layoutDocxPasses(document, measure, options?.math)
  if (options?.mathUnavailable !== undefined) markMathLinearFallback(pages)
  else if (options?.math) reconcileEquations(document, pages, measure, options.math)
  return pages
}

/** What layout is given beyond the document: the math context (set once the math font is loaded) or why there is none. */
export interface DocxLayoutOptions {
  math?: DocxMathContext
  /** The math font could not be loaded: equations keep their linear text and each page holding one says so. */
  mathUnavailable?: string
}

const lineHasMath = (line: LineBox): boolean => line.segs.some(seg => seg.run.math !== undefined)

function markPage(page: PageLayout): void {
  page.diagnostics ??= []
  if (!page.diagnostics.includes('math-linear-fallback')) page.diagnostics.push('math-linear-fallback')
}

/** Whether `line` belongs to a paragraph holding a text-less equation (which leaves no segment on it). */
const lineHasTextlessMath = (line: LineBox): boolean => line.paragraph !== undefined && textlessParagraphs.has(line.paragraph)

function markMathLinearFallback(pages: PageLayout[]): void {
  for (const page of pages) {
    const flowed = [...page.lines, ...(page.footnotes?.lines ?? []), ...(page.endnotes?.lines ?? [])]
    const holdsMath = flowed.some(line => lineHasMath(line) || lineHasTextlessMath(line))
      || blocksHaveMath(page.header?.blocks ?? page.header?.paragraphs.map(paragraph => ({ kind: 'p', paragraph }))) || blocksHaveMath(page.footer?.blocks ?? page.footer?.paragraphs.map(paragraph => ({ kind: 'p', paragraph })))
    if (holdsMath) markPage(page)
  }
}

/** Stage 0's "Equation shown as linear text" entries taken off paragraphs whose equations were all drawn, by document. */
const drawnStage0 = new WeakMap<DocxDocument, Array<{ paragraph: DocxParagraph; entry: NonNullable<DocxParagraph['diagnostics']>[number]; index: number }>>()
const isStage0 = (d: NonNullable<DocxParagraph['diagnostics']>[number]): boolean => d.kind === 'unsupported-math' && d.feature === 'OMML'

/** Puts back what the last layout with equations drawn took off, so the model reads as parsed again. */
function restoreLinearTextDiagnostics(document: DocxDocument): void {
  const removed = drawnStage0.get(document)
  if (!removed) return
  drawnStage0.delete(document)
  for (const { paragraph, entry, index } of removed) (paragraph.diagnostics ??= []).splice(index, 0, entry)
}

/**
 * With equations drawn: marks each page where an equation stayed linear text (the package refused it), and takes
 * stage 0's "shown as linear text" diagnostic off each paragraph whose equations were all drawn as math (remembered,
 * and put back by the next layout).
 */
function reconcileEquations(document: DocxDocument, pages: PageLayout[], measure: MeasureFn, math: DocxMathContext): void {
  const drawn = new Set<DocxTextRun>()
  const refused = new Set<DocxTextRun>()
  for (const [index, page] of pages.entries()) {
    const lines = [...page.lines, ...(page.footnotes?.lines ?? []), ...(page.endnotes?.lines ?? [])]
    // Headers and footers are laid out again when painted; only blocks holding an equation carry the math context.
    for (const hf of [page.header, page.footer]) if (hf?.math) lines.push(...layoutRepeated(hf, measure, index + 1, pages.length, page).lines)
    const refusedHere = refusedTextless.get(math)
    let pageRefused = !!refusedHere && lines.some(line => line.paragraph !== undefined && !!textlessParagraphs.get(line.paragraph)?.inline?.some(item => item.kind === 'math' && refusedHere.has(item.run)))
    for (const seg of lines.flatMap(line => line.segs)) {
      if (seg.run.math === undefined) continue
      if (seg.math) drawn.add(seg.run)
      else { refused.add(seg.run); pageRefused = true }
    }
    if (pageRefused) markPage(page)
  }
  const removed: Array<{ paragraph: DocxParagraph; entry: NonNullable<DocxParagraph['diagnostics']>[number]; index: number }> = []
  for (const paragraph of documentParagraphs(document)) {
    const index = paragraph.diagnostics?.findIndex(isStage0) ?? -1
    if (index < 0) continue
    const equations = paragraph.runs.filter(run => run.math !== undefined && run.text.length > 0)
    if (!equations.length || !equations.every(run => drawn.has(run) && !refused.has(run))) continue
    const [entry] = paragraph.diagnostics!.splice(index, 1)
    if (!paragraph.diagnostics!.length) delete paragraph.diagnostics
    removed.push({ paragraph, entry, index })
  }
  if (removed.length) drawnStage0.set(document, removed)
}

function layoutDocxPasses(document: DocxDocument, measure: MeasureFn, math: DocxMathContext | undefined): PageLayout[] {
  const reservations = new Map<string, { top: number; bottom: number }>()
  let total = 1, previous = '', pages: PageLayout[] = []
  for (let pass = 0; pass < 8; pass++) {
    pages = layoutDocxPass(document, measure, total, reservations, math)
    const signature = JSON.stringify([pages.length, [...reservations]])
    if (pages.length === total && signature === previous) return pages
    previous = signature
    total = pages.length
  }
  // Final actual field values paint in the fixed conservative viewport.
  for (const page of pages) (page.diagnostics ??= []).push('field-layout-nonconvergence')
  refreshRepeatedImages(pages, measure, pages.length)
  return pages
}

/**
 * A body paragraph split at its manual page breaks. Each part after the first continues the paragraph at the top of a
 * new page, so it has no spacing before, list marker, drop cap or first-line indent. A paragraph without one is
 * returned as is.
 */
function splitAtPageBreaks(para: DocxParagraph): DocxParagraph[] {
  const items: DocxInline[] = para.inline ?? [...para.runs.map(run => ({ kind: 'text' as const, run })), ...para.images.map(image => ({ kind: 'image' as const, image }))]
  if (!items.some(item => item.kind === 'text' && item.run.text.includes(PAGE_BREAK))) return [para]
  const parts: DocxInline[][] = [[]]
  for (const item of items) {
    if (item.kind !== 'text' || !item.run.text.includes(PAGE_BREAK)) {
      parts[parts.length - 1].push(item)
      continue
    }
    item.run.text.split(PAGE_BREAK).forEach((text, i) => {
      if (i > 0) parts.push([])
      if (text) parts[parts.length - 1].push({ kind: 'text', run: { ...item.run, text, breakBefore: i === 0 ? item.run.breakBefore : undefined } })
    })
  }
  return parts.map((inline, i) => {
    const part: DocxParagraph = {
      ...para,
      inline,
      runs: inline.flatMap(item => item.kind === 'image' ? [] : [item.run]),
      images: inline.flatMap(item => item.kind === 'image' ? [item.image] : []),
    }
    if (i > 0) {
      part.spacingBeforeTwips = undefined
      part.indentFirstLineTwips = undefined
      // the marker shows once, on the item's first page; its gutter keeps the text where the item's lines start
      continuedParts.add(part)
      part.dropCap = undefined
      part.pageBreakBefore = undefined
    }
    return part
  })
}

/** Parts of a paragraph after its first manual page break: the list item goes on, so no marker repeats. */
const continuedParts = new WeakSet<DocxParagraph>()

/** A paragraph part with nothing to show: no text, picture or equation. */
function isEmptyParagraph(para: DocxParagraph): boolean {
  return para.images.length === 0 && para.runs.every(run => !run.text && !run.math)
}

function layoutDocxPass(document: DocxDocument, measure: MeasureFn, totalPages: number, reservations: Map<string, { top: number; bottom: number }>, math: DocxMathContext | undefined): PageLayout[] {
  const pages: PageLayout[] = []
  // `openType` rides the defaults to wherever a run's style is built; only shaped text reads it.
  const defaults: LayoutDefaults = { fontFamily: document.defaultFontFamily, fontSizePt: document.defaultFontSizePt, ...(document.openTypeFeatures === false ? { openType: false } : {}), ...(document.defaultTabStopTwips ? { tabStopTwips: document.defaultTabStopTwips } : {}), ...(document.expandLineBreaks === false ? { expandLineBreaks: false } : {}) }
  const docImages = collectDocImages(document)
  const imageIndex = new Map(docImages.map((img, i) => [img, i]))
  let previousEndY = 0
  // Why the current, still empty page was started: Word drops the spacing before at its top after a manual break,
  // and after pageBreakBefore from compatibility mode 15 (Word 2013) on (measured in Word 16.115).
  let startedBy: 'pageBreak' | 'pageBreakBefore' | undefined
  // A split footnote closed the current page to body (rule 4): whatever comes next starts a new page, in the section
  // it belongs to.
  let closedBySplit = false
  // The footnotes live across sections (a continuous section goes on on the page and its room).
  const flow = createFootnoteFlow(document, measure, defaults, imageIndex, math)
  // The top of each page's text column, below its header: where endnotes continued onto it start.
  const contentTops = new Map<PageLayout, number>()
  // Makes a page after the last one, in the last section: for endnotes that continue past every page of the body.
  let newLastPage: (() => PageLayout) | undefined
  // The tallest note room on a page of a section after each one (from its margins, separator band included): with the
  // real room of the page being made, a footnote unit taller than both under the separator it takes is never placed.
  const roomAfter: number[] = []
  if (flow) {
    for (let i = document.sections.length - 1; i >= 0; i--) {
      const later = document.sections[i + 1]
      const margins = later && sectionMargins(later)
      roomAfter[i] = Math.max(later ? twipsToPx(later.pageSize.heightTwips) - margins!.top - margins!.bottom : 0, roomAfter[i + 1] ?? 0)
    }
  }
  for (const [sectionIndex, section] of document.sections.entries()) {
    const widthPx = twipsToPx(section.pageSize.widthTwips)
    const heightPx = twipsToPx(section.pageSize.heightTwips)
    const m = sectionMargins(section)
    // OOXML type belongs to this section's ending sectPr and governs its
    // start relative to the previous section, not the following section.
    const previousPage = pages.at(-1)
    const continuousPage = section.type === 'continuous' && previousPage?.widthPx === widthPx && previousPage.heightPx === heightPx ? pages.pop() : undefined
    const pagesBefore = pages.length
    const contentX = m.left
    const contentWidth = widthPx - m.left - m.right
    let contentTop = m.top, contentBottom = heightPx - m.bottom
    let page: PageLayout
    let y = contentTop
    // The page just made holds continued footnote text that leaves no room for body (rule 6).
    let closedToBody = false
    const makePage = (continued?: PageLayout): PageLayout => {
      const localIndex = pages.length - pagesBefore
      const first = localIndex === 0 && section.titlePg
      const makeHF = (kind: 'header' | 'footer'): HFBlock | undefined => {
        const variant = kind === 'header' ? 'firstHeader' : 'firstFooter'
        const blocks = (first ? repeatedBlocks(section, variant) : undefined) ?? repeatedBlocks(section, kind)
        return blocks === undefined ? undefined : { blocks, paragraphs: blocks.flatMap(block => block.kind === 'p' ? [block.paragraph] : []), footer: kind === 'footer', yPx: kind === 'header' ? twipsToPx(section.margins.headerTwips) : heightPx - twipsToPx(section.margins.footerTwips), xPx: m.left, widthPx: contentWidth, defaults, imageIndex, margins: m, ...(math && blocksHaveMath(blocks) ? { math } : {}) }
      }
      // A continuous section retains the current page's repeating stories;
      // its own references become applicable when it produces a new page.
      const result: PageLayout = continued ?? { widthPx, heightPx, lines: [], tables: [], images: [], header: makeHF('header'), footer: makeHF('footer') }
      const header = result.header && layoutRepeated(result.header, measure, pages.length + 1, totalPages, result)
      const footer = result.footer && layoutRepeated(result.footer, measure, pages.length + 1, totalPages, result)
      const key = `${sectionIndex}:${localIndex}`
      const old = reservations.get(key)
      const top = Math.max(m.top, header?.occupied ? header.bottom : 0, old?.top ?? 0)
      const bottom = Math.max(m.bottom, footer?.occupied ? heightPx - footer.top : 0, old?.bottom ?? 0)
      reservations.set(key, { top, bottom })
      // A repeated header/footer cannot starve ordinary flow. One ordinary
      // line is the general minimum; the first body item may overflow it.
      const minimumBand = Math.min(heightPx, singleLineHeightPx(defaultRunStyle(defaults), measure))
      contentTop = Math.min(top, Math.max(0, heightPx - minimumBand))
      contentBottom = Math.max(contentTop + minimumBand, heightPx - bottom)
      contentBottom = Math.min(heightPx, contentBottom)
      if (top + bottom > heightPx - minimumBand || (header?.occupied && (header.top < 0 || header.bottom > heightPx)) || (footer?.occupied && (footer.top < 0 || footer.bottom > heightPx))) result.diagnostics = ['repeated-content-overflow']
      if (result.header) { result.header.clipTopPx = 0; result.header.clipBottomPx = contentTop }
      if (result.footer) { result.footer.clipTopPx = contentBottom; result.footer.clipBottomPx = heightPx }
      y = continued ? Math.max(previousEndY, contentTop) : contentTop
      if (!continued) contentTops.set(result, contentTop)
      closedToBody = false
      if (!continued) closedBySplit = false
      if (flow) {
        result.contentBottomPx = contentBottom
        const area = { xPx: m.left, widthPx: contentWidth, topPx: contentTop, bottomPx: contentBottom }
        if (continued) closedToBody = flow.setArea(area, y)
        // this section's room is the page's real one, below its header and above its footer; after a title page with
        // its own header, the section's later pages have the room of its margins
        else closedToBody = flow.startPage(result, area, Math.max(contentBottom - contentTop, first ? heightPx - m.top - m.bottom : 0, roomAfter[sectionIndex]))
      }
      return result
    }
    /** Commits each page that continued footnote text fills, until a page has room for body. */
    const passFootnoteOnlyPages = () => {
      while (closedToBody) {
        flow!.finishPage(page)
        pages.push(page)
        page = makePage()
      }
    }
    newLastPage = () => makePage()
    page = makePage(continuousPage)
    passFootnoteOnlyPages()
    /** Body on the page: what pageBreakBefore, the spacing before and row breaks look at. */
    const pageHasBody = () => page.lines.length > 0 || page.tables.length > 0 || page.images.length > 0
    /** Body or footnote text on the page: a line that does not fit moves to the next page only from a page that holds something. */
    const pageHasAny = () => pageHasBody() || !!flow?.hasUnits()
    const bodyBottom = () => flow ? flow.bodyBottomPx() : contentBottom
    const commitPage = () => {
      if (pageHasAny()) {
        flow?.finishPage(page)
        pages.push(page)
      }
      page = makePage()
      passFootnoteOnlyPages()
    }
    // a continuous section keeps the page it continues, and the reason it was started
    if (!continuousPage) startedBy = undefined
    const dropsSpacingBefore = () => !pageHasBody() && (startedBy === 'pageBreak' || (startedBy === 'pageBreakBefore' && (document.compatibilityMode ?? 0) >= 15))
    /** Word breaks before a table row only for pageBreakBefore on the first paragraph of its first cell. */
    const rowBreaksBefore = (row: DocxTableRow) => !!row.cells[0]?.paragraphs[0]?.pageBreakBefore

    const blocks = section.blocks ?? section.paragraphs.map((paragraph) => ({ kind: 'p' as const, paragraph }))
    for (const block of blocks) {
      if (block.kind === 'p') {
        // Text after a manual page break continues the paragraph on a new page; each part is laid out there, against
        // that page's floats.
        const parts = splitAtPageBreaks(block.paragraph)
        // The parts of one paragraph are one search source: a phrase across the page break is found. Each part's text
        // follows the previous one's (`sourceEnd`).
        const partsSource: LogicalTextSource | undefined = parts.length > 1 ? { text: partsSourceText(parts, measure, defaults, contentWidth, math) } : undefined
        let sourceAt = 0
        for (const [partIndex, para] of parts.entries()) {
          const lastPart = partIndex === parts.length - 1
          // a manual break part starts a new page anyway
          let rolled = false
          if (closedBySplit && partIndex === 0) {
            commitPage()
            // the new page is the break this paragraph asks for: its spacing before goes as after any such break;
            // otherwise the paragraph rolls to the new page and, as any rolled paragraph, starts at the top
            if (para.pageBreakBefore) startedBy = 'pageBreakBefore'
            else rolled = true
          }
          if (partIndex > 0) {
            commitPage()
            startedBy = 'pageBreak'
            // The paragraph mark after a break that ends its paragraph takes no line on the new page.
            if (lastPart && isEmptyParagraph(para)) break
          } else if (para.pageBreakBefore && pageHasBody()) {
            // A break at the top of a page that holds nothing yet adds no page (Word never shows that blank page).
            commitPage()
            startedBy = 'pageBreakBefore'
          }
          if (!rolled && !dropsSpacingBefore()) y += twipsToPx(para.spacingBeforeTwips ?? 0)
          startedBy = undefined
          // Floating images anchor to this paragraph: place them first so the
          // paragraph's own text (and everything after it) can wrap around them.
          // They stay on the page where the anchor starts, even if the text
          // itself flows onward; paragraph/line-relative anchors use this y.
          /** Places the paragraph's floating pictures on the current page at `y`, then lays its lines out beside them. */
          const placeAndLay = () => {
            for (const image of para.images ?? []) {
              if (!image.floating) continue
              const w = emuToPx(image.widthEmu)
              const h = emuToPx(image.heightEmu)
              if (w <= 0 || h <= 0) continue
              const place = resolveFloating(image, { pageWidthPx: widthPx, pageHeightPx: heightPx, contentX, contentWidth, flowY: y, m })
              page.images.push({
                xPx: place.x,
                yPx: place.y,
                widthPx: w,
                heightPx: h,
                imageIndex: imageIndex.get(image) ?? -1,
                drawing: image.drawing, chartFallback: image.chartFallback,
                floating: floatingBox(image.floating)
              })
            }
            return layoutParagraph(para, measure, {
              contentX,
              contentWidth,
              startY: y,
              defaults,
              // body text flows beside floating objects that wrap square/tight
              floatBands: (top, bottom) => freeBandsFor(page.images, top, bottom, contentX, contentWidth),
              clearBelow: (top, bottom) => clearOfTopAndBottom(page.images, top, bottom),
              floatEdge: (top, bottom) => nextWrapEdge(page.images, top, bottom),
              math,
              ...(partsSource ? { source: { source: partsSource, start: sourceAt } } : {})
            })
          }
          const hadAny = pageHasAny()
          const imagesBefore = page.images.length
          let laid = placeAndLay()
          /** The rows of the laid lines (lines at one top beside a float), by their first line's index. */
          const rowStartsOf = (all: LineBox[]) => all.flatMap((line, k) => k === 0 || all[k - 1].yPx !== line.yPx ? [k] : [])
          let rowStarts = rowStartsOf(laid.lines)
          /** Whether the row does not fit on the page when moved by `by`: below the body's bottom, or without room for its footnotes. */
          const rowOverflows = (row: number, by: number): boolean => {
            const end = rowStarts[row + 1] ?? laid.lines.length
            let bottom = 0, textBottom = 0
            for (let k = rowStarts[row]; k < end; k++) {
              bottom = Math.max(bottom, laid.lines[k].yPx + laid.lines[k].heightPx)
              textBottom = Math.max(textBottom, textBottomOf(laid.lines[k]))
            }
            if (textBottom + by > bodyBottom()) return true
            const ids = flow ? footnoteIds(laid.lines.slice(rowStarts[row], end)) : []
            return ids.length > 0 && !flow!.fits(ids, bottom + by)
          }
          // `w:widowControl` (on unless turned off): the paragraph's first line never ends a page alone, nor does its
          // last line start one.
          /** Whether breaking the page after the row that starts at line `at` would leave one line alone on either side. */
          const leavesLineAlone = (at: number, by: number): boolean => {
            if (para.widowControl === false) return false
            const rows = rowStarts.length, row = rowStarts.indexOf(at)
            if (rows < 2 || row < 0) return false
            // the first line alone at the foot of the page; of three lines, the last alone at the top of the next
            if (row === 0) return rowOverflows(1, by) || (rows === 3 && rowOverflows(2, by))
            // the last line alone at the top of the next page: the line before it goes with it
            return row === rows - 2 && rowOverflows(rows - 1, by)
          }
          // A paragraph that moves to the next page whole takes its floating pictures along: they are placed there and
          // its lines laid out again beside them (the pictures were placed first, on the page the paragraph left). So
          // is one laid out beside an earlier paragraph's picture, which stays behind: its lines have the full width there.
          let settled = false
          if (hadAny && !closedBySplit && laid.lines.length > 0 && page.images.some(image => image.floating) && (rowOverflows(0, 0) || leavesLineAlone(0, 0))) {
            page.images.length = imagesBefore
            commitPage()
            laid = placeAndLay()
            rowStarts = rowStartsOf(laid.lines)
            settled = true
          }
          const { lines, endY, sourceEnd } = laid
          sourceAt = sourceEnd
          // Lines carry absolute y measured from the section start. Any line
          // past contentBottom rolls onto a fresh page, rebased to the top
          // margin; the same shift applies to the paragraph's remaining lines
          // and to the running flow position.
          let shift = 0
          // The row's footnote references, the index after its last line, and its bottom.
          let rowIds: number[] = []
          let rowEnd = 0
          let rowBottom = 0
          let rowTextBottom = 0
          for (let i = 0; i < lines.length; i++) {
            const line = lines[i]
            // the pieces of one row beside a float (lines at the same top) roll onto the next page together
            if (i === 0 || lines[i - 1].yPx !== line.yPx) {
              // a split note closed the page after the previous row: this row starts the new page
              if (closedBySplit) {
                commitPage()
                shift = contentTop - line.yPx
              }
              rowBottom = line.yPx + line.heightPx
              rowTextBottom = textBottomOf(line)
              rowEnd = i + 1
              for (; rowEnd < lines.length && lines[rowEnd].yPx === line.yPx; rowEnd++) {
                rowBottom = Math.max(rowBottom, lines[rowEnd].yPx + lines[rowEnd].heightPx)
                rowTextBottom = Math.max(rowTextBottom, textBottomOf(lines[rowEnd]))
              }
              rowIds = flow ? footnoteIds(lines.slice(i, rowEnd)) : []
              // A line with references stays only with room for its notes (rules 3 and 5). The new page may start with
              // continued notes, so the row is checked again there; a page without footnote units takes it.
              // (the paragraph's own floating pictures are not content before it: its first line stays on a page it starts)
              while (!(settled && i === 0) && (i === 0 ? hadAny : pageHasAny()) && (rowTextBottom + shift > bodyBottom() || (rowIds.length > 0 && !flow!.fits(rowIds, rowBottom + shift)) || leavesLineAlone(i, shift))) {
                commitPage()
                shift = contentTop - line.yPx
                if (!flow?.hasUnits()) break
              }
            }
            for (const box of line.inlineImages ?? [])
              page.images.push({
                ...box,
                yPx: box.yPx + shift,
                clip: shiftedImageClip(box.clip, 0, shift),
                imageIndex: imageIndex.get(box.image) ?? -1,
                drawing: box.image.drawing, chartFallback: box.image.chartFallback
              })
            if (line.segs.length || !line.inlineImages?.length || line.logical)
              page.lines.push({
                ...line,
                yPx: line.yPx + shift,
                baselinePx: line.baselinePx === undefined ? undefined : line.baselinePx + shift
              })
            // the row's notes take their room; a split note closes the page (rule 4)
            if (i === rowEnd - 1 && rowIds.length > 0 && flow!.place(rowIds, rowBottom + shift)) closedBySplit = true
          }
          y = endY + shift
          // the spacing after belongs to the paragraph's end
          if (lastPart) y += twipsToPx(para.spacingAfterTwips ?? 0)
        }
        continue
      }
      // Table block: split at row boundaries across pages, repeating header
      // rows (w:tblHeader) on each continuation page.
      const table = autoWidthTable(block.table, measure, defaults, contentWidth)
      const tableX = m.left + twipsToPx(table.indentTwips ?? 0)
      const hasHeader = table.rows.some((r) => r.isHeader)
      // Rows that hold footnote references: each is laid out alone and stays only with room for its notes, as a line
      // does (rule 8). The rows between them are laid out as one chunk. A row inside a vertical merge is not cut out of
      // it: its notes are placed after its chunk.
      const continuesMerge = (row: DocxTableRow | undefined) => !!row?.cells.some((cell) => cell.vMerge === 'continue')
      const holdsReference = (row: DocxTableRow) => row.cells.some((cell) => cell.paragraphs.some((para) => para.runs.some((r) => r.footnoteReference)))
      const standsAlone = (i: number) => !continuesMerge(table.rows[i]) && !continuesMerge(table.rows[i + 1])
      const noteRows = flow ? table.rows.flatMap((row, i) => standsAlone(i) && holdsReference(row) ? [i] : []) : []
      startedBy = undefined
      let fromRow = 0
      let firstChunk = true
      // The page that holds this table's last chunk: a chunk on the same page joins its box and repeats no header.
      let tablePage: PageLayout | undefined
      // Rows with a page break before them; fromRow only grows, so the next break and the next note row are found by
      // moving on through these lists.
      const breakRows = table.rows.flatMap((row, i) => i > 0 && rowBreaksBefore(row) ? [i] : [])
      let breakAt = 0
      let noteAt = 0
      while (fromRow < table.rows.length) {
        if (closedBySplit) commitPage()
        if (rowBreaksBefore(table.rows[fromRow]) && pageHasBody()) commitPage()
        while (breakAt < breakRows.length && breakRows[breakAt] <= fromRow) breakAt++
        while (noteAt < noteRows.length && noteRows[noteAt] < fromRow) noteAt++
        const nextBreak = breakRows[breakAt] ?? -1
        const nextNoteRow = noteRows.at(noteAt)
        const noteStop = nextNoteRow === undefined ? undefined : nextNoteRow === fromRow ? fromRow + 1 : nextNoteRow
        const stopBeforeRow = Math.min(nextBreak < 0 ? Infinity : nextBreak, noteStop ?? Infinity)
        const layOut = (allowFirstRowOverflow = !pageHasAny()) => layoutTableRows(table, measure, defaults, {
          fromRow,
          repeatHeader: !firstChunk && hasHeader && page !== tablePage,
          maxHeightPx: bodyBottom() - y,
          allowFirstRowOverflow,
          math,
          stopBeforeRow: stopBeforeRow === Infinity ? undefined : stopBeforeRow
        })
        let chunk = layOut()
        let ids = nextNoteRow === fromRow && flow ? footnoteIds(chunk.lines) : []
        // Not even one row fits in the remaining space, or a row's notes have no room below it (rule 3): start a new
        // page. A page without footnote units takes the row anyway; one holding only continued notes is passed.
        while (pageHasAny() && (chunk.consumedRows === 0 || (ids.length > 0 && !flow!.fits(ids, y + chunk.heightPx)))) {
          commitPage()
          const unitsOnPage = !!flow?.hasUnits()
          chunk = layOut(!unitsOnPage)
          ids = nextNoteRow === fromRow && flow ? footnoteIds(chunk.lines) : []
          if (!unitsOnPage) break
        }
        for (const line of chunk.lines) {
          for (const box of line.inlineImages ?? [])
            page.images.push({
              ...box,
              xPx: box.xPx + tableX,
              yPx: box.yPx + y,
              clip: shiftedImageClip(box.clip, tableX, y),
              imageIndex: imageIndex.get(box.image) ?? -1,
              drawing: box.image.drawing, chartFallback: box.image.chartFallback
            })
          if (line.segs.length || !line.inlineImages?.length || line.logical)
            page.lines.push({
              ...line,
              xPx: line.xPx + tableX,
              yPx: line.yPx + y,
              baselinePx: line.baselinePx === undefined ? undefined : line.baselinePx + y,
              segs: line.segs.map((seg) =>
                seg.transform ? { ...seg, transform: { ...seg.transform, e: seg.transform.e + tableX, f: seg.transform.f + y } } : seg
              )
            })
        }
        const joined = page === tablePage ? page.tables.at(-1) : undefined
        if (joined) {
          const dy = y - joined.yPx
          joined.rows.push(...chunk.rows.map((row) => ({ ...row, yPx: row.yPx + dy, cells: row.cells.map((cell) => ({ ...cell, yPx: cell.yPx + dy })) })))
        } else page.tables.push({ xPx: tableX, yPx: y, widthPx: chunk.widthPx, rows: chunk.rows })
        tablePage = page
        y += chunk.heightPx
        fromRow += chunk.consumedRows
        firstChunk = false
        // the chunk's notes take their room below it; a split note closes the page
        const chunkIds = flow ? footnoteIds(chunk.lines) : []
        if (chunkIds.length > 0 && flow!.place(chunkIds, y)) closedBySplit = true
        // a chunk that ends before or after a row with references goes on on the same page
        if (fromRow < table.rows.length && fromRow !== noteStop) commitPage()
      }
    }
    // A modeled section is real, including an explicitly finalized empty
    // nextPage section. Continuous sections have reused their existing page.
    // The empty page a manual break leaves at the end of a section or of the
    // document is not (Word 16.115); a continuous section goes on on it.
    const next = document.sections[sectionIndex + 1]
    const nextContinues = next?.type === 'continuous' && twipsToPx(next.pageSize.widthTwips) === widthPx && twipsToPx(next.pageSize.heightTwips) === heightPx
    // A page holding footnote text is kept, so its units are not lost.
    if (pageHasAny() || startedBy !== 'pageBreak' || nextContinues) pages.push(page)
    previousEndY = y
    if (flow && !nextContinues) {
      // The endnotes follow the body on its last page: a footnote split there makes room for them.
      if (sectionIndex === document.sections.length - 1 && flow.pending() && pageHoldsBody(page)) {
        const blocks = referencedEndnoteBlocks(pages, document)
        if (blocks.length > 0) flow.yieldTo(measureEndnotes(page, blocks, footnoteSeparatorHeightPx(document, measure, defaults, false, 'endnotes'), measure, defaults, imageIndex, math).bottomPx)
      }
      flow.finishPage(page)
      // The document ends with footnote text still to continue: further pages of it, as rule 6 gives mid-document.
      if (sectionIndex === document.sections.length - 1) {
        while (flow.pending()) {
          page = makePage()
          // a page that takes none of them: the first is reported and dropped, so the rest go on
          if (!flow.hasUnits()) {
            flow.dropFirstPending()
            continue
          }
          flow.finishPage(page)
          pages.push(page)
        }
        flow.end(pages)
      }
    }

  }
  // The endnotes go on the last page with body (pages of footnote text only may follow it), above its footnotes.
  let endnotePage = pages[pages.length - 1]
  if (flow) for (const candidate of pages) if (pageHoldsBody(candidate)) endnotePage = candidate
  if (endnotePage) {
    const pageAfter = (): PageLayout => {
      const made = newLastPage!()
      pages.push(made)
      return made
    }
    attachEndnotes(pages, pages.indexOf(endnotePage), referencedEndnoteBlocks(pages, document), { contentTops, areaTopPx: page => flow?.areaTopPx(page), pageAfter, bandPx: footnoteSeparatorHeightPx(document, measure, defaults, false, 'endnotes'), continuedBandPx: footnoteSeparatorHeightPx(document, measure, defaults, true, 'endnotes') }, measure, defaults, imageIndex, math)
  }
  refreshRepeatedImages(pages, measure, totalPages)
  return pages
}

function pushNoteOverflow(page: PageLayout, kind: 'footnote-overflow' | 'endnote-overflow'): void {
  page.diagnostics ??= []
  if (!page.diagnostics.includes(kind)) page.diagnostics.push(kind)
}

/** The text column a note block was laid out in. */
interface NoteColumn { xPx: number; widthPx: number }

/**
 * A note table as laid out: its record, its height, its column, and a way to lay it out again at `atY` in
 * `maxHeightPx` of room (in `column`, by default its own).
 */
interface NoteTable {
  box: TableBox
  heightPx: number
  column: NoteColumn
  /** Rows were left out for want of room. */
  truncated: boolean
  relayout: (atY: number, maxHeightPx: number, column?: NoteColumn) => { entries: NoteEntry[]; table: NoteTable; truncated: boolean } | undefined
}

/** Where a note paragraph's line starts in it, so the rest of the paragraph can be wrapped again in another column. */
interface NoteLineStart {
  paragraph: DocxParagraph
  /** The paragraph's search source, shared by every part of it. */
  source?: LogicalTextSource
  column: NoteColumn
  /** The paragraph's first line: nothing of the paragraph shown before it. */
  first: boolean
  textFrom: number
  imagesFrom: number
}

/** A laid-out note line, its inline image boxes, and the table it belongs to (placed and kept as one unit). */
interface NoteEntry {
  line: LineBox
  images: ImageBox[]
  table?: NoteTable
  /** A paragraph line: where it starts in its paragraph. */
  start?: NoteLineStart
  /** Footnote flow only: the page whose reference brought the note, and the note's id. */
  fromPage?: PageLayout
  noteId?: number
}

/** Page image boxes for the inline pictures on `lines`, moved by (dx, dy). */
function noteImageBoxes(lines: LineBox[], dx: number, dy: number, imageIndex: Map<CollectedDocImage, number>): ImageBox[] {
  const boxes: ImageBox[] = []
  for (const line of lines) {
    for (const box of line.inlineImages ?? []) {
      boxes.push({
        ...box,
        xPx: box.xPx + dx,
        yPx: box.yPx + dy,
        clip: shiftedImageClip(box.clip, dx, dy),
        imageIndex: imageIndex.get(box.image) ?? -1,
        drawing: box.image.drawing, chartFallback: box.image.chartFallback,
      })
    }
  }
  return boxes
}

/** Entries for a note paragraph's laid-out `lines`, the first of which starts at `from` in the paragraph. */
function noteParagraphEntries(
  lines: LineBox[],
  paragraph: DocxParagraph,
  column: NoteColumn,
  from: { first: boolean; textFrom: number; imagesFrom: number },
  imageIndex: Map<CollectedDocImage, number>,
): NoteEntry[] {
  const source = lines.flatMap((line) => line.segs).find((seg) => seg.logical)?.logical?.source
  let { textFrom, imagesFrom } = from
  return lines.map((line, i) => {
    const entry: NoteEntry = { line, images: noteImageBoxes([line], 0, 0, imageIndex), start: { paragraph, source, column, first: from.first && i === 0, textFrom, imagesFrom } }
    for (const seg of line.segs) if (seg.logical) textFrom = Math.max(textFrom, seg.logical.end)
    textFrom = Math.max(textFrom, lineBreakEnds.get(line) ?? 0)
    imagesFrom += line.inlineImages?.length ?? 0
    return entry
  })
}

/**
 * The height of the band a footnote area opens with: one line of the document's separator note (its continuation
 * separator on a page that carries a note over), set at the document defaults as Word does. Without that note, or
 * with a paragraph that lays no line, it is one default line.
 */
export function footnoteSeparatorHeightPx(
  document: DocxDocument,
  measure: MeasureFn,
  defaults: { fontFamily: string; fontSizePt: number },
  continued: boolean,
  part: 'footnotes' | 'endnotes' = 'footnotes',
): number {
  const type = continued ? 'continuationSeparator' : 'separator'
  const note = document[part]?.find(candidate => candidate.type === type)
  let heightPx = 0
  for (const block of note?.blocks ?? []) {
    if (block.kind !== 'p') continue
    const laid = layoutParagraph(block.paragraph, measure, { contentX: 0, contentWidth: 1000, startY: 0, defaults, math: undefined })
    heightPx += laid.lines.reduce((sum, line) => sum + line.heightPx, 0)
  }
  return heightPx > 0 ? heightPx : singleLineHeightPx(defaultRunStyle(defaults), measure)
}

/**
 * Lay out footnote/endnote blocks (paragraphs and tables) into the note
 * area. Inline image boxes ride on their lines and transfer into the page
 * image layer only for lines the caller retains, so images on clamped
 * (dropped) lines never paint as orphans. Tables lay out as a single chunk
 * bounded by the note area, so oversized tables truncate rows instead of
 * spilling past the footer.
 * Returns laid entries (line plus its image boxes), the end position, and
 * whether a table was truncated.
 */
function layoutNoteBlocks(
  blocks: DocxBlock[],
  page: PageLayout,
  margin: number,
  contentWidth: number,
  bottomY: number,
  startY: number,
  measure: MeasureFn,
  noteDefaults: { fontFamily: string; fontSizePt: number },
  imageIndex: Map<CollectedDocImage, number>,
  math: DocxMathContext | undefined,
): { entries: NoteEntry[]; endY: number; tableOverflow: boolean; tableDropped: boolean } {
  const entries: NoteEntry[] = []
  let curY = startY
  let tableOverflow = false
  let tableDropped = false
  const column: NoteColumn = { xPx: margin, widthPx: contentWidth }
  for (const block of blocks) {
    if (block.kind === 'p') {
      const laid = layoutParagraph(block.paragraph, measure, {
        contentX: margin,
        contentWidth,
        startY: curY,
        defaults: noteDefaults,
        math,
      })
      entries.push(...noteParagraphEntries(laid.lines, block.paragraph, column, { first: true, textFrom: 0, imagesFrom: 0 }, imageIndex))
      curY += laid.lines.reduce((h, l) => h + l.heightPx, 0)
    } else {
      const docTable = block.table
      const layTable = (atY: number, maxHeightPx: number, at: NoteColumn): { entries: NoteEntry[]; table: NoteTable; truncated: boolean } | undefined => {
        const sized = autoWidthTable(docTable, measure, noteDefaults, at.widthPx)
        const chunk = layoutTableRows(sized, measure, noteDefaults, {
          fromRow: 0,
          repeatHeader: false,
          maxHeightPx: Math.max(0, maxHeightPx),
          allowFirstRowOverflow: false,
          math,
        })
        if (chunk.consumedRows === 0) return undefined
        const table: NoteTable = {
          box: { xPx: at.xPx, yPx: atY, widthPx: chunk.widthPx, rows: chunk.rows },
          heightPx: chunk.heightPx,
          column: at,
          truncated: chunk.consumedRows < sized.rows.length,
          relayout: (y, room, other = at) => layTable(y, room, other),
        }
        const laidEntries = chunk.lines.map((line) => ({
          line: {
            ...line,
            xPx: line.xPx + at.xPx,
            yPx: line.yPx + atY,
            baselinePx: line.baselinePx === undefined ? undefined : line.baselinePx + atY,
            segs: line.segs.map((seg) =>
              seg.transform ? { ...seg, transform: { ...seg.transform, e: seg.transform.e + at.xPx, f: seg.transform.f + atY } } : seg
            ),
          },
          images: noteImageBoxes([line], at.xPx, atY, imageIndex),
          table,
        }))
        return { entries: laidEntries, table, truncated: table.truncated }
      }
      const laid = layTable(curY, bottomY - curY, column)
      if (laid ? laid.truncated : docTable.rows.length > 0) tableOverflow = true
      if (!laid) {
        tableDropped ||= docTable.rows.length > 0
        continue
      }
      const { table } = laid
      entries.push(...laid.entries)
      page.tables.push(table.box)
      curY += table.heightPx
    }
  }
  return { entries, endY: curY, tableOverflow, tableDropped }
}

/** The note area of a page: its text column and its content top and bottom (px). */
interface NoteArea { xPx: number; widthPx: number; topPx: number; bottomPx: number }

/**
 * The footnotes of the page being cut: the body asks it how low a line may end and whether a line's notes fit, and
 * gives it each line's references as the line is placed (Word's rules 1–7, measured in Word 16.115).
 */
interface FootnoteFlow {
  /**
   * A page starts: carried units take room at the top of its note area first (rule 6). roomFromHerePx: the tallest
   * note area, separator band included, of this page and every later one. True: units remain, so the page is closed to body.
   */
  startPage(page: PageLayout, area: NoteArea, roomFromHerePx: number): boolean
  /**
   * A continuous section goes on on the current page: new column and bottom, same room. Its units are wrapped again
   * for the new column; those that no longer fit below the body, which ends at bodyEndPx, continue on the next page.
   * True: they do, so the page is closed to body.
   */
  setArea(area: NoteArea, bodyEndPx: number): boolean
  /** The y a body line or row on the current page must end at or above. */
  bodyBottomPx(): number
  /** Rules 3 and 5, without side effects: may a line ending at bottomPx, with references `ids` in order, stay on the page. */
  fits(ids: number[], bottomPx: number): boolean
  /** Assign the notes of `ids` to the page, in order. True: the last one was split, so the page is closed to body (rule 4). */
  place(ids: number[], bottomPx: number): boolean
  /** The page holds footnote units (counts as content for rule 3, not for pageBreakBefore). */
  hasUnits(): boolean
  /** Units wait to continue. */
  pending(): boolean
  /** Report and drop the first unit waiting to continue (no page left can take it). */
  dropFirstPending(): void
  /**
   * More body goes below the current page's last line (the endnotes) and must end at or above bodyEndPx: a note split
   * on this page gives its last units back to continue, keeping its first one (rule 3).
   */
  yieldTo(bodyEndPx: number): void
  /** The top of the separator band of a finished page's note area, if it has footnotes. */
  areaTopPx(page: PageLayout): number | undefined
  /** The page is committed: lay out its units bottom-anchored at area.bottomPx under the separator band, write page.footnotes, images and tables. */
  finishPage(page: PageLayout): void
  /** Report units never placed (footnote-overflow on the page that referenced them). */
  end(pages: PageLayout[]): void
}

/** A footnote line, or a whole footnote table: what a note area takes, or carries to the next page, as one piece. */
interface NoteUnit { entries: NoteEntry[]; top: number; heightPx: number; table?: NoteTable; noteId: number; fromPage: PageLayout }

/** The footnote references on `lines`, in order, each once. */
function footnoteIds(lines: LineBox[]): number[] {
  const ids: number[] = []
  for (const line of lines) for (const seg of line.segs) {
    const id = seg.run.footnoteReference?.id
    if (id !== undefined && !ids.includes(id)) ids.push(id)
  }
  return ids
}

/** Room comparisons allow for float error in summed line heights. */
const NOTE_EPSILON_PX = 1e-6

function createFootnoteFlow(
  document: DocxDocument,
  measure: MeasureFn,
  defaults: { fontFamily: string; fontSizePt: number },
  imageIndex: Map<CollectedDocImage, number>,
  math: DocxMathContext | undefined,
): FootnoteFlow | undefined {
  const notes = new Map((document.footnotes ?? []).filter((n) => (n.type === 'normal' || !n.type) && n.blocks.length > 0).map((n) => [n.id, n]))
  if (notes.size === 0) return undefined
  const noteDefaults = { ...defaults, fontSizePt: Math.max(8, defaults.fontSizePt * 0.85) }
  const bandPx = footnoteSeparatorHeightPx(document, measure, defaults, false)
  const continuedBandPx = footnoteSeparatorHeightPx(document, measure, defaults, true)
  let page: PageLayout | undefined
  let area: NoteArea = { xPx: 0, widthPx: 0, topPx: 0, bottomPx: 0 }
  let roomFromHere = 0
  // The units assigned to the current page, in order, and whether the first continues a note shown on an earlier page.
  let placed: NoteUnit[] = []
  let continuedArea = false
  // Units of split notes, to continue at the top of the next page's note area.
  let carry: NoteUnit[] = []
  // Notes with a unit placed (their carried units are a continuation), and notes already laid out for a reference.
  const shown = new Set<number>()
  const used = new Set<number>()
  // The top of each finished page's note area (its separator band).
  const areaTops = new WeakMap<PageLayout, number>()
  // The notes `fits` laid out, kept for the `place` that follows with the same ids on the same page.
  let laid: { key: string; notes: Array<{ id: number; units: NoteUnit[]; tableDropped: boolean }> } | undefined

  /** Consecutive entries of one table form one unit (its lines are cell lines, not stacked); each other line is a unit. */
  const unitsOf = (entries: NoteEntry[]): NoteUnit[] => {
    const units: NoteUnit[] = []
    for (const e of entries) {
      const last = units[units.length - 1]
      if (e.table && last?.table === e.table) last.entries.push(e)
      else units.push({ entries: [e], top: e.table ? e.table.box.yPx : e.line.yPx, heightPx: e.table ? e.table.heightPx : e.line.heightPx, table: e.table, noteId: e.noteId!, fromPage: e.fromPage! })
    }
    return units
  }
  const report = (units: NoteUnit[]) => { for (const unit of units) pushNoteOverflow(unit.fromPage, 'footnote-overflow') }
  const room = () => placed.length === 0 ? 0 : (continuedArea ? continuedBandPx : bandPx) + placed.reduce((h, u) => h + u.heightPx, 0)
  /**
   * Taller, under the separator band `band` it takes when it opens a page's note area, than the note room of every
   * page from here on: it can never be placed.
   */
  const tooTall = (unit: NoteUnit, band: number) => unit.heightPx + band > roomFromHere + NOTE_EPSILON_PX
  /**
   * The band a unit takes when it opens a page's note area: the continuation separator's once its note is shown. A part
   * too tall for every room under a continuation separator taller than the normal one takes the normal separator
   * (Word 16.115, case S of the edge capture: a 600 pt part goes on under a 144 pt rule, not the 48 pt continuation
   * separator, which leaves it no room).
   */
  const continues = (unit: NoteUnit) => shown.has(unit.noteId) && !(continuedBandPx > bandPx && tooTall(unit, continuedBandPx))
  const bandFor = (unit: NoteUnit) => continues(unit) ? continuedBandPx : bandPx
  /** Whether `unit` fits below a body that ends at `bodyEndPx`, after the units already placed. */
  const unitFits = (unit: NoteUnit, bodyEndPx: number) =>
    bodyEndPx + room() + (placed.length === 0 ? bandFor(unit) : 0) + unit.heightPx <= area.bottomPx + NOTE_EPSILON_PX
  const add = (unit: NoteUnit) => {
    if (placed.length === 0) continuedArea = continues(unit)
    placed.push(unit)
    shown.add(unit.noteId)
  }

  const layNotes = (ids: number[]) => {
    const key = ids.join(',')
    if (laid?.key === key) return laid.notes
    // Table records come back only for tables that are placed: a scratch page takes the ones layoutNoteBlocks adds.
    const scratch: PageLayout = { widthPx: 0, heightPx: 0, lines: [], tables: [], images: [] }
    const laidNotes = ids.flatMap((id) => {
      const note = notes.get(id)
      if (!note || used.has(id)) return []
      // a column with no width lays out no line: the note can never be shown
      if (!(area.widthPx > 0)) {
        used.add(id)
        pushNoteOverflow(page!, 'footnote-overflow')
        return []
      }
      // Laid out at the top of an empty note area (its table bound is the whole area); units carry their own tops.
      const result = layoutNoteBlocks(note.blocks, scratch, area.xPx, area.widthPx, area.bottomPx, area.topPx + bandPx, measure, noteDefaults, imageIndex, math)
      return [{ id, units: unitsOf(result.entries.map((e) => ({ ...e, fromPage: page, noteId: id }))), tableDropped: result.tableDropped }]
    })
    laid = { key, notes: laidNotes }
    return laidNotes
  }

  /** Carried lines were wrapped for the column they were laid out in: in another column, the rest of each paragraph is wrapped again (and each table laid out again). */
  const rewrap = (units: NoteUnit[]): NoteUnit[] => {
    const column: NoteColumn = { xPx: area.xPx, widthPx: area.widthPx }
    const sameColumn = (other: NoteColumn) => other.xPx === column.xPx && other.widthPx === column.widthPx
    const entries = units.flatMap((u) => u.entries)
    const out: NoteEntry[] = []
    const topY = area.topPx + continuedBandPx
    for (let i = 0; i < entries.length;) {
      const e = entries[i]
      let j = i + 1
      if (e.table) {
        while (j < entries.length && entries[j].table === e.table) j++
        if (sameColumn(e.table.column)) out.push(...entries.slice(i, j))
        else {
          const part = e.table.relayout(topY, area.bottomPx - topY, column)
          if (!part || part.truncated) pushNoteOverflow(e.fromPage!, 'footnote-overflow')
          if (part) out.push(...part.entries.map((p) => ({ ...p, fromPage: e.fromPage, noteId: e.noteId })))
        }
      } else if (e.start && !sameColumn(e.start.column)) {
        const start = e.start
        while (j < entries.length && !entries[j].table && entries[j].start?.paragraph === start.paragraph) j++
        const relaid = layoutParagraph(start.paragraph, measure, {
          contentX: area.xPx,
          contentWidth: area.widthPx,
          startY: topY,
          defaults: noteDefaults,
          math,
          ...(start.source ? { source: { source: start.source, start: 0 } } : {}),
          // a paragraph moved whole is laid out from its start: its first line keeps its indent and list marker
          ...(start.first ? {} : { resume: { textFrom: start.textFrom, imagesFrom: start.imagesFrom } }),
        })
        for (const entry of noteParagraphEntries(relaid.lines, start.paragraph, column, start, imageIndex)) {
          out.push({ ...entry, start: entry.start && { ...entry.start, source: start.source }, fromPage: e.fromPage, noteId: e.noteId })
        }
      } else out.push(e)
      i = j
    }
    return unitsOf(out)
  }

  return {
    startPage(next, nextArea, roomFromHerePx) {
      page = next
      area = nextArea
      roomFromHere = roomFromHerePx
      placed = []
      continuedArea = false
      laid = undefined
      if (carry.length === 0) return false
      if (!(area.widthPx > 0)) {
        report(carry)
        carry = []
        return false
      }
      carry = rewrap(carry)
      while (carry.length > 0) {
        const unit = carry[0]
        if (unitFits(unit, area.topPx)) add(unit)
        // a unit after others on this page that does not fit waits to open the next page's area
        else if (placed.length === 0 && tooTall(unit, bandFor(unit))) report([unit])
        else break
        carry.shift()
      }
      // Nothing fits this page's empty note area (a later, taller page may take it): the page is open to body, and the
      // units wait for the next page.
      return placed.length > 0 && carry.length > 0
    },
    setArea(nextArea, bodyEndPx) {
      // the body's lines end at or above the room's top (spacing after the last one may run below it)
      const bodyEnd = Math.min(bodyEndPx, area.bottomPx - room())
      area = nextArea
      laid = undefined
      if (placed.length === 0) return false
      if (!(area.widthPx > 0)) {
        report([...placed, ...carry])
        placed = []
        carry = []
        return false
      }
      // The page's units and those still to continue are wrapped again together (a split paragraph is wrapped from
      // where the page's part of it starts), then the page takes them in order while they fit below the body.
      const band = continuedArea ? continuedBandPx : bandPx
      const units = rewrap([...placed, ...carry])
      placed = []
      carry = []
      let bottom = bodyEnd + band
      for (const unit of units) {
        if (carry.length === 0 && bottom + unit.heightPx <= area.bottomPx + NOTE_EPSILON_PX) {
          placed.push(unit)
          shown.add(unit.noteId)
          bottom += unit.heightPx
        } else carry.push(unit)
      }
      return carry.length > 0
    },
    bodyBottomPx: () => area.bottomPx - room(),
    fits(ids, bottomPx) {
      // continued units still wait: this line's notes go after them, on a later page
      if (carry.length > 0) return true
      // a note's first unit opens an area under the separator, its later ones under the continuation separator or, too
      // tall for that, the separator (as `continues` decides in `place`): a unit is left out only when neither takes it
      const placeable = layNotes(ids).map((note) => note.units.filter((u, i) => !tooTall(u, i === 0 ? bandPx : Math.min(bandPx, continuedBandPx)))).filter((units) => units.length > 0)
      if (placeable.length === 0) return true
      const first = placeable[0][0]
      let need = room() + (placed.length === 0 ? bandFor(first) : 0)
      for (const [i, units] of placeable.entries()) need += i < placeable.length - 1 ? units.reduce((h, u) => h + u.heightPx, 0) : units[0].heightPx
      return bottomPx <= area.bottomPx - need + NOTE_EPSILON_PX
    },
    place(ids, bottomPx) {
      const laidNotes = layNotes(ids)
      laid = undefined
      // continued units still wait (none fitted this page): this line's notes follow them, and the page stays open
      const waiting = carry.length > 0
      const placedBefore = placed.length
      let split = waiting
      for (const note of laidNotes) {
        used.add(note.id)
        if (note.tableDropped) pushNoteOverflow(page!, 'footnote-overflow')
        for (const unit of note.units) {
          if (!split && unitFits(unit, bottomPx)) add(unit)
          // one that does not fit here opens a later page's area: under the continuation separator once its note is shown
          else if (tooTall(unit, bandFor(unit))) report([unit])
          else {
            split = true
            carry.push(unit)
          }
        }
      }
      // a split closes the page only once the notes took room on it; with none placed they wait for the next page
      return split && !waiting && placed.length > placedBefore
    },
    hasUnits: () => placed.length > 0,
    pending: () => carry.length > 0,
    dropFirstPending() {
      const unit = carry.shift()
      if (unit) report([unit])
    },
    yieldTo(bodyEndPx) {
      const split = () => carry.length > 0 && placed.length > 1 && placed[placed.length - 1].noteId === carry[0].noteId && placed[placed.length - 2].noteId === carry[0].noteId
      while (split() && area.bottomPx - room() < bodyEndPx - NOTE_EPSILON_PX) carry.unshift(placed.pop()!)
    },
    areaTopPx: (target) => areaTops.get(target),
    finishPage(target) {
      if (placed.length === 0) return
      const total = placed.reduce((h, u) => h + u.heightPx, 0)
      const band = continuedArea ? continuedBandPx : bandPx
      let y = area.bottomPx - total
      const lines: LineBox[] = []
      for (const unit of placed) {
        const dy = y - unit.top
        for (const e of unit.entries) {
          lines.push(shiftLineY(e.line, dy))
          for (const box of e.images) {
            const shifted = { ...box, yPx: box.yPx + dy, clip: shiftedImageClip(box.clip, 0, dy) }
            footnoteBoxes.add(shifted)
            target.images.push(shifted)
          }
        }
        if (unit.table) {
          const shifted = { ...unit.table.box, yPx: unit.table.box.yPx + dy }
          footnoteBoxes.add(shifted)
          target.tables.push(shifted)
          if (unit.table.truncated) report([unit])
        }
        y += unit.heightPx
      }
      // Word marks a note area that opens with a continued note by a separator as wide as the text column; the rule
      // is drawn in the middle of the separator band.
      target.footnotes = { lines, separator: { xPx: area.xPx, yPx: area.bottomPx - total - band / 2, widthPx: continuedArea ? area.widthPx : 144 } }
      areaTops.set(target, area.bottomPx - total - band)
      placed = []
    },
    end(pages) {
      for (const unit of carry) pushNoteOverflow(pages.includes(unit.fromPage) ? unit.fromPage : pages[pages.length - 1] ?? unit.fromPage, 'footnote-overflow')
      carry = []
    },
  }
}

/** The blocks of the endnotes referenced on `pages`, in reference order (Word shows nothing for an unreferenced one). */
function referencedEndnoteBlocks(pages: PageLayout[], document: DocxDocument): DocxBlock[] {
  if (!document.endnotes || document.endnotes.length === 0) return []
  const noteMap = new Map(document.endnotes.map((n) => [n.id, n]))
  const referencedIds = new Set<number>()
  for (const page of pages) {
    for (const line of page.lines) {
      for (const seg of line.segs) {
        if (seg.run.endnoteReference?.id !== undefined) {
          referencedIds.add(seg.run.endnoteReference.id)
        }
      }
    }
  }
  const noteBlocks: DocxBlock[] = []
  for (const id of referencedIds) {
    const note = noteMap.get(id)
    if (note && (note.type === 'normal' || !note.type)) {
      noteBlocks.push(...note.blocks)
    }
  }
  return noteBlocks
}

/** The picture and table boxes a footnote area put on its page: footnote text, not body. */
const footnoteBoxes = new WeakSet<ImageBox | TableBox>()
/** The pictures of `page`'s body: not those of its footnotes, header or footer. */
const bodyImages = (page: PageLayout): ImageBox[] => page.images.filter((image) => !image.repeated && !footnoteBoxes.has(image))
const bodyTables = (page: PageLayout): TableBox[] => page.tables.filter((table) => !footnoteBoxes.has(table))
/** Whether `page` holds body: a text line, a table or a picture. */
const pageHoldsBody = (page: PageLayout): boolean => page.lines.length > 0 || bodyTables(page).length > 0 || bodyImages(page).length > 0
/** Where notes under the body of `page` end: its content bottom (the footer line or the bottom margin without footnotes). */
const noteBottomPx = (page: PageLayout): number => page.contentBottomPx ?? (page.footer ? page.footer.yPx - 20 : page.heightPx - 96)
/**
 * The bottom of what takes room in `page`'s body: its text lines, tables and pictures, but not a picture text runs over
 * or under, nor one that starts below the content bottom (in the bottom margin or the footer).
 */
function bodyBottomPx(page: PageLayout): number | undefined {
  const inBody = (image: ImageBox) => image.floating?.wrap !== 'none' && image.yPx < noteBottomPx(page)
  const bottoms = [
    ...page.lines.map((line) => line.yPx + line.heightPx),
    ...bodyTables(page).map((table) => table.yPx + Math.max(0, ...table.rows.map((row) => row.yPx + row.heightPx))),
    ...bodyImages(page).filter(inBody).map((image) => image.yPx + image.heightPx),
  ]
  return bottoms.length > 0 ? Math.max(...bottoms) : undefined
}

/**
 * Where the endnotes go on `page`: their column, and the top they may start at, the endnote separator band (`bandPx`)
 * under the body (Word 16.115: the separator paragraph's height, as for footnotes).
 */
function endnotePlace(page: PageLayout, bandPx: number): { xPx: number; widthPx: number; topPx: number } {
  const xPx = page.footer?.margins?.left ?? 96
  const widthPx = page.widthPx - xPx - (page.footer?.margins?.right ?? 96)
  return { xPx, widthPx, topPx: (bodyBottomPx(page) ?? xPx) + bandPx }
}

const endnoteDefaults = (defaults: { fontFamily: string; fontSizePt: number }) => ({ ...defaults, fontSizePt: Math.max(8, defaults.fontSizePt * 0.85) })

/** The endnotes laid out under the body of `page` (on a scratch page): where they end. */
function measureEndnotes(
  page: PageLayout,
  noteBlocks: DocxBlock[],
  bandPx: number,
  measure: MeasureFn,
  defaults: { fontFamily: string; fontSizePt: number },
  imageIndex: Map<CollectedDocImage, number>,
  math: DocxMathContext | undefined,
  bottomY = page.contentBottomPx ?? page.heightPx,
): { bottomPx: number } {
  const place = endnotePlace(page, bandPx)
  const scratch: PageLayout = { widthPx: 0, heightPx: 0, lines: [], tables: [], images: [] }
  return { bottomPx: layoutNoteBlocks(noteBlocks, scratch, place.xPx, place.widthPx, bottomY, place.topPx, measure, endnoteDefaults(defaults), imageIndex, math).endY }
}

/** Where endnotes may go on the pages of a pass: the top of each page's text column, its footnotes' top, a new page. */
interface EndnotePages {
  contentTops: Map<PageLayout, number>
  areaTopPx: (page: PageLayout) => number | undefined
  /** Makes the page after the last one, adds it to the pages and returns it. */
  pageAfter: () => PageLayout
  /** The endnote separator band: under the body, and (continuation separator) at the top of a later page. */
  bandPx: number
  continuedBandPx: number
}

/**
 * An endnote line, or one row of an endnote table: what a page's endnotes take, or leave for the next page, as one
 * piece. A row keeps its table's laid-out box and its index in it.
 */
interface EndnoteUnit { entries: NoteEntry[]; top: number; heightPx: number; row?: { table: NoteTable; index: number } }

/** The units of laid-out endnote entries: each line, and each table row with the lines that start in it. */
function endnoteUnits(entries: NoteEntry[]): EndnoteUnit[] {
  const units: EndnoteUnit[] = []
  const seen = new Set<NoteTable>()
  for (const entry of entries) {
    const table = entry.table
    if (table === undefined) {
      units.push({ entries: [entry], top: entry.line.yPx, heightPx: entry.line.heightPx })
      continue
    }
    if (seen.has(table)) continue
    seen.add(table)
    const rows = table.box.rows
    const rowOf = (line: LineBox) => {
      const index = rows.findIndex(row => line.yPx - table.box.yPx < row.yPx + row.heightPx - NOTE_EPSILON_PX)
      return index < 0 ? rows.length - 1 : index
    }
    const own = entries.filter(e => e.table === table)
    rows.forEach((row, index) => units.push({ entries: own.filter(e => rowOf(e.line) === index), top: table.box.yPx + row.yPx, heightPx: row.heightPx, row: { table, index } }))
  }
  return units
}

/**
 * The rows of `table` taken on one page, from `units` (in order), as a box at `topPx`: stacked from its top, as their
 * lines are, so a row after one left out (too tall for any page) follows the row before it.
 */
function endnoteTableBox(table: NoteTable, units: EndnoteUnit[], topPx: number): TableBox {
  const all = table.box.rows
  const indices = units.map(u => u.row!.index)
  let top = 0
  const rows = indices.map(index => {
    const row = all[index]
    const dy = top - row.yPx
    top += row.heightPx
    return { ...row, yPx: row.yPx + dy, cells: row.cells.map(cell => ({ ...cell, yPx: cell.yPx + dy })) }
  })
  // A cell merged down over later rows is one box, laid out over all of them: on this page it covers the rows of its
  // merge taken here, and where the merge started on an earlier page a box without text continues it, as
  // `layoutTableRows` draws a body table's merge across pages.
  for (const [start, row] of all.entries()) {
    for (const [c, cell] of row.cells.entries()) {
      if (cell.heightPx <= row.heightPx + NOTE_EPSILON_PX) continue
      const merged = (index: number) => index >= start && all[index].yPx < cell.yPx + cell.heightPx - NOTE_EPSILON_PX
      const here = indices.flatMap((index, i) => merged(index) ? [i] : [])
      if (here.length === 0) continue
      const first = rows[here[0]]
      const last = rows[here[here.length - 1]]
      const heightPx = last.yPx + last.heightPx - first.yPx
      if (indices[here[0]] === start) first.cells[c] = { ...first.cells[c], heightPx }
      else first.cells.push({ ...cell, yPx: first.yPx, heightPx })
    }
  }
  return { ...table.box, yPx: topPx, rows }
}

/**
 * The endnotes go on `pages[at]` under its body, stacked: they end at its content bottom (the footer line or the bottom
 * margin without footnotes) or, above footnotes, at the top of their separator band. Those that don't fit continue on
 * the pages after it, from the top of their text column and stacked the same way (owner, 2026-12-18), on new pages
 * once the document's pages run out; a table goes on by rows. A unit taller than an empty page's room is reported on
 * the endnote page and left out.
 */
function attachEndnotes(
  pages: PageLayout[],
  at: number,
  noteBlocks: DocxBlock[],
  where: EndnotePages,
  measure: MeasureFn,
  defaults: { fontFamily: string; fontSizePt: number },
  imageIndex: Map<CollectedDocImage, number>,
  math: DocxMathContext | undefined
): void {
  if (noteBlocks.length === 0) return
  const first = pages[at]
  const { xPx: margin, widthPx: contentWidth, topPx: startY } = endnotePlace(first, where.bandPx)
  if (!(contentWidth > 0)) { pushNoteOverflow(first, 'endnote-overflow'); return }

  // Laid out once in their column, from y 0 and without a bottom: each page then takes the units that fit its room.
  const scratch: PageLayout = { widthPx: 0, heightPx: 0, lines: [], tables: [], images: [] }
  const laid = layoutNoteBlocks(noteBlocks, scratch, margin, contentWidth, Number.POSITIVE_INFINITY, 0, measure, endnoteDefaults(defaults), imageIndex, math)
  if (laid.tableOverflow) pushNoteOverflow(first, 'endnote-overflow')
  // Pages made after the last one for the endnotes; one that takes none is dropped again at the end.
  const made = new Set<PageLayout>()
  // the endnote page's room under its body (normal separator), and that of a page made after the last, which holds
  // nothing else (continuation separator): a unit taller than both can never be shown. The later page's room is measured
  // on a page made for it, only when a unit needs it: its header may differ from the endnote page's (a title page).
  const firstTop = where.areaTopPx(first)
  const firstRoom = (firstTop === undefined ? noteBottomPx(first) : Math.min(noteBottomPx(first), firstTop)) - startY
  let laterRoom: number | undefined
  const emptyRoom = () => {
    if (laterRoom === undefined) {
      const later = where.pageAfter()
      made.add(later)
      laterRoom = noteBottomPx(later) - (where.contentTops.get(later) ?? 0) - where.continuedBandPx
    }
    return laterRoom
  }
  const units = endnoteUnits(laid.entries).filter(unit => {
    const fits = unit.heightPx <= firstRoom + NOTE_EPSILON_PX || unit.heightPx <= emptyRoom() + NOTE_EPSILON_PX
    if (!fits) pushNoteOverflow(first, 'endnote-overflow')
    return fits
  })

  let next = 0
  let shown = false
  for (let index = at; next < units.length; index++) {
    let page = pages[index]
    if (page === undefined) {
      page = where.pageAfter()
      made.add(page)
    }
    const top = index === at ? startY : (where.contentTops.get(page) ?? startY) + where.continuedBandPx
    const footnoteTop = where.areaTopPx(page)
    const bottomY = footnoteTop === undefined ? noteBottomPx(page) : Math.min(noteBottomPx(page), footnoteTop)
    let height = 0
    let end = next
    while (end < units.length && top + height + units[end].heightPx <= bottomY + NOTE_EPSILON_PX) height += units[end++].heightPx
    if (end === next) {
      // nothing fits here: a later page takes it, unless this one has nothing else on it either (a page of its own,
      // smaller than the section's); then it is reported and the page tried again with the next unit
      if (made.has(page)) {
        pushNoteOverflow(first, 'endnote-overflow')
        next++
        index--
      }
      continue
    }
    const lines: LineBox[] = []
    let y = Math.max(bottomY - height, top)
    const taken = units.slice(next, end)
    for (const [i, unit] of taken.entries()) {
      const dy = y - unit.top
      for (const e of unit.entries) {
        lines.push(shiftLineY(e.line, dy))
        for (const box of e.images) page.images.push({ ...box, yPx: box.yPx + dy, clip: shiftedImageClip(box.clip, 0, dy) })
      }
      // a table's rows on this page make one box, from its first row here
      const table = unit.row?.table
      if (table && taken[i - 1]?.row?.table !== table) {
        let k = i
        while (k < taken.length && taken[k].row?.table === table) k++
        page.tables.push(endnoteTableBox(table, taken.slice(i, k), y))
      }
      y += unit.heightPx
    }
    // Word marks endnotes continued from an earlier page by a separator as wide as the text column
    if (lines.length > 0) page.endnotes = { lines, separator: { xPx: margin, yPx: lines[0].yPx - 6, widthPx: shown ? contentWidth : 144 } }
    shown = true
    next = end
  }
  // a page made for endnotes that took none is not kept
  while (made.has(pages[pages.length - 1]) && pages[pages.length - 1].endnotes === undefined && pages[pages.length - 1].tables.length === 0) pages.pop()
}

const HIGHLIGHT_CSS: Record<string, string> = {
  yellow: '#ffff00', green: '#00ff00', cyan: '#00ffff', magenta: '#ff00ff',
  blue: '#0000ff', red: '#ff0000', darkBlue: '#00008b', darkCyan: '#008b8b',
  darkGreen: '#006400', darkMagenta: '#8b008b', darkRed: '#8b0000',
  darkYellow: '#808000', darkGray: '#a9a9a9', lightGray: '#d3d3d3',
  black: '#000000', white: '#ffffff',
}

/** Where a run's lines go, from the baseline: under the text, through it, or both. */
const decorationLines = (run: DocxTextRun, size: number): number[] => [...(run.underline ? [size * 0.15] : []), ...(run.strike ? [-size * 0.3] : [])]

/** Paint laid pages onto a 2D context already scaled so 1 unit = 1 px. */
export interface RenderPagesOptions {
  /** Registered family aliases, shared by text measurement and painting. */
  resolveFont?: FontResolver
  /** First page's number for PAGE field substitution (default 1). */
  pageNumberStart?: number
  /** Total for NUMPAGES substitution (default pages.length). */
  totalPages?: number
  /** Watermark stamped onto every page. Drawn under the content, not over it. */
  watermark?: WatermarkOptions | ResolvedWatermark
  /** Optional decoded-asset lookup for nested picture paint. */
  assets?: ContentPaintAssets
  /** The shaper the pages were laid out with (`PaintOptions.shaping`): text it measured is drawn by it. */
  shaper?: TextShaper
}

export function renderPages(
  pages: PageLayout[],
  ctx: CanvasRenderingContext2D,
  images?: Array<CanvasImageSource | undefined>,
  options?: RenderPagesOptions,
): void {
  ctx.save()
  ctx.textBaseline = 'alphabetic'
  ctx.fillStyle = '#000000'
  let lastFont = ''
  const resolveFont = options?.resolveFont ?? options?.assets?.resolveFont
  const resolveFamily = withFallbackFonts(resolveFont ? family => fontFamilyCss(resolveFont(family)) : fontFamilyCss, options?.assets?.fallbackFonts)
  const shaper = options?.shaper
  const measure = withShaper(createMeasurer(ctx, resolveFamily), shaper)
  /** Where the shaper set each unit of a piece it drew, for a recording context; undefined when it did not draw it at this width. */
  const caretsFor = (text: string, style: RunStyle, rtl: boolean | undefined, widthPx: number): Float32Array | undefined => {
    const shaped = shapedFor(shaper, text, style, rtl ? 'rtl' : 'ltr')
    return shaped && Math.abs(shaped.width - widthPx) < .5 ? shaper!.carets?.(shaped) : undefined
  }
  /** Draws text where the layout measured it: as shaped glyphs when the shaper set it, else by the canvas. */
  const drawText = (text: string, style: RunStyle, x: number, y: number, rtl: boolean | undefined): void => {
    const shaped = shapedFor(shaper, text, style, rtl ? 'rtl' : 'ltr')
    if (shaped) { shaper!.paint(ctx, shaped, x, y); return }
    // A piece the shaper cannot set still has the direction the paragraph's levels gave it: the canvas, seeing the
    // piece alone, would resolve an unpaired bracket or a number by the line's direction instead.
    const level = style.levels?.[0]
    if (level === undefined) { ctx.fillText(unsqueezed(text), x, y); return }
    const direction = ctx.direction
    ctx.direction = level & 1 ? 'rtl' : 'ltr'
    ctx.fillText(unsqueezed(text), x, y)
    ctx.direction = direction
  }
  const firstNumber = options?.pageNumberStart ?? 1
  const totalPages = options?.totalPages ?? pages.length
  pages.forEach((page, pageIndex) => {
    // The watermark goes down first, straight onto the page background, so the
    // document's own text is drawn on top of it rather than being washed out.
    if (options?.watermark) {
      paintWatermark(ctx, { widthPx: page.widthPx, heightPx: page.heightPx }, options.watermark)
    }
    const paintLines = (allLines: LineBox[]) => {
      ctx.textAlign = 'left'
      const group = (ctx as TextRecordingContext)[RECORD_GROUP]
      // Decoration scopes: one per maximal stretch of consecutive underlined or
      // struck segments on a line ('text' before each segment's draw, 'line'
      // before its line, false when the stretch ends), in today's paint order.
      const decorate = (ctx as TextRecordingContext)[PAINT_DECORATION]
      for (const line of allLines) {
        group?.(line.paragraph)
        if (line.bidi) ctx.direction = 'rtl'
        let stretch = false
        try {
          let offset = 0
          const set = line.widthPx - (line.hangPx ?? 0)
          if (line.align === 'center') offset = (line.contentWidthPx - set) / 2
          else if (line.align === 'right') offset = line.contentWidthPx - set
          let x = line.xPx + offset
          let maxAscent = 0
          for (const seg of line.segs) { const m = lineMetrics(seg.style); maxAscent = Math.max(maxAscent, m.gap + m.ascent) }
          const baseline = line.baselinePx ?? line.yPx + maxAscent
          const record = (ctx as TextRecordingContext)[RECORD_TEXT]
          if (!line.segs.length && line.logical && record) {
            if (line.defaultStyle) { ctx.font = fontCss(line.defaultStyle, resolveFamily); lastFont = ctx.font }
            record('', line.xPx, baseline, 0, line.logical)
          }
          // list marker sits left of the (indented) text
          if (line.marker?.pieces) {
            const { text, pieces, color, widthPx } = line.marker, itemSource = line.segs.find(seg => seg.logical)?.logical?.source ?? line.logical?.source
            let at = x - widthPx
            ctx.fillStyle = color ? resolveColor(color) : '#000000'
            const inked = pieces.reduce((sum, piece) => sum + piece.widthPx, 0)
            for (const piece of pieces) {
              const font = fontCss(piece.style, resolveFamily)
              if (font !== lastFont) { ctx.font = font; lastFont = font }
              // as below, search and copy see the marker as a line of its own
              if (record && itemSource) { record(text.trimEnd(), at, baseline, inked, undefined, itemSource); break }
              drawText(piece.text, piece.style, at, baseline, line.bidi)
              at += piece.widthPx
            }
          } else if (line.marker) {
            const markerStyle: RunStyle = {
              fontFamily: seg0Font(line),
              fontSizePt: seg0Size(line),
              bold: !!line.segs[0]?.run.bold,
              italic: !!line.segs[0]?.run.italic,
            }
            const font = fontCss(markerStyle, resolveFamily)
            if (font !== lastFont) {
              ctx.font = font
              lastFont = font
            }
            ctx.fillStyle = line.segs[0]?.run.color ? resolveColor(line.segs[0].run.color) : '#000000'
            const markerText = line.marker.text.trimEnd(), markerX = line.xPx - line.marker.widthPx
            // Search and copy see the marker as a line of its own that introduces the item's paragraph source.
            const itemSource = line.segs.find(seg => seg.logical)?.logical?.source ?? line.logical?.source
            if (record && itemSource) record(markerText, markerX, baseline, measure(markerText, markerStyle), undefined, itemSource)
            else drawText(markerText, markerStyle, markerX, baseline, line.bidi)
          }
          let previous: Segment | undefined
          for (const seg of line.segs) {
            const decorated = !!(seg.run.underline || seg.run.strike)
            // The gap before this piece (East Asian text beside Latin) carries a highlight or a line that both sides have.
            const before = previous
            previous = seg
            const gapBefore = seg.gapBeforePx && before && !line.bidi ? seg.gapBeforePx : 0
            const highlightGap = gapBefore && before!.run.highlight === seg.run.highlight ? gapBefore : 0
            const lineGap = gapBefore && !!before!.run.underline === !!seg.run.underline && !!before!.run.strike === !!seg.run.strike && before!.style.fontSizePt === seg.style.fontSizePt && before!.run.color === seg.run.color ? gapBefore : 0
            if (stretch && !decorated) { stretch = false; decorate?.(false) }
            if (decorated) { stretch = true; decorate?.('text') }
            const fontCssStr = fontCss(seg.style, resolveFamily)
            if (fontCssStr !== lastFont) {
              ctx.font = fontCssStr
              lastFont = fontCssStr
            }
            if (seg.transform) {
              // Direction-rotated glyphs carry absolute page placement; the
              // shared layout engine already resolved rotation and position.
              const t = seg.transform
              const size = seg.style.fontSizePt
              ctx.save()
              try {
                ctx.transform(t.a, t.b, t.c, t.d, t.e, t.f)
                if (seg.run.highlight) {
                  const hl = HIGHLIGHT_CSS[seg.run.highlight] ?? seg.run.highlight
                  ctx.fillStyle = hl
                  ctx.fillRect(0, -maxAscent, seg.widthPx, line.heightPx)
                }
                ctx.fillStyle = seg.run.color ? resolveColor(seg.run.color) : '#000000'
                if (record && seg.logical) record(seg.text, 0, 0, seg.widthPx, seg.logical)
                else drawText(seg.text, seg.style, 0, 0, line.bidi)
                if (decorated) {
                  decorate?.('line')
                  ctx.strokeStyle = ctx.fillStyle
                  ctx.lineWidth = Math.max(1, size * 0.06)
                  ctx.beginPath()
                  for (const yy of decorationLines(seg.run, size)) {
                    ctx.moveTo(0, yy)
                    ctx.lineTo(seg.widthPx, yy)
                  }
                  ctx.stroke()
                }
              } finally {
                ctx.restore()
              }
              continue
            }
            const segX = seg.penOffset !== undefined ? line.xPx + offset + seg.penOffset : x
            if (seg.run.highlight) {
              const hl = HIGHLIGHT_CSS[seg.run.highlight] ?? seg.run.highlight
              ctx.fillStyle = hl
              ctx.fillRect(segX - highlightGap, line.yPx, seg.widthPx + highlightGap, line.heightPx)
            }
            const runColor = seg.math ? seg.mathColor : seg.run.color
            const color = runColor ? resolveColor(runColor) : '#000000'
            ctx.fillStyle = color
            // Superscript rises and subscript lowers relative to the shared
            // baseline; the shrunken size alone would leave markers sitting
            // on the baseline. Rotated-glyph segments keep their resolved
            // placement (handled in the transform branch above).
            // An equation is drawn on the shared baseline: its line was sized around its box there.
            const vertDy = seg.math ? 0 : seg.run.vertAlign === 'superscript' ? -seg.style.fontSizePt * 0.35
              : seg.run.vertAlign === 'subscript' ? seg.style.fontSizePt * 0.25 : 0
            if (seg.math && seg.drawMath) {
              // The equation is drawn as paths on the shared baseline; search and copy record its linear text there.
              // A broken display equation's continuation lines carry no text: its first line recorded all of it.
              if (record && seg.text) record(seg.text, segX, baseline, seg.widthPx, seg.logical)
              // No fillText carries its glyphs: a paint observer is told which text each drawn line's box holds.
              const box = seg.math, drawMath = seg.drawMath, paintMath = (ctx as TextRecordingContext)[PAINT_MATH]
              const draw = () => drawMath(ctx, box, segX, baseline, { color })
              if (paintMath) paintMath({ text: seg.text, x: segX, y: baseline - box.ascent, width: box.width, height: box.ascent + box.descent, paint: color, ...(seg.mathLine ?? { line: 0, lines: 1 }) }, draw)
              else draw()
            } else if (record && seg.logical) {
              // Search and copy see the paragraph's text: the piece is recorded with its range, where it is painted.
              const y = baseline + vertDy
              if (seg.softHyphen) {
                // The hyphen a soft hyphen paints is not in the source and is not recorded: search and copy never see it.
                // Only the index omits it; every real canvas paints `prefix-` through fillText below.
                const hyphen = measure('-', seg.style)
                record(seg.text.slice(0, -1), segX, y, seg.widthPx - hyphen, seg.logical)
              } else record(seg.text, segX, y, seg.widthPx + (seg.justifyPx ?? 0), seg.logical, undefined, seg.justifyPx ? undefined : caretsFor(seg.text, seg.style, line.bidi, seg.widthPx))
            } else drawText(seg.text, seg.style, segX, baseline + vertDy, line.bidi)
            if (decorated) {
              decorate?.('line')
              ctx.strokeStyle = ctx.fillStyle
              ctx.lineWidth = Math.max(1, seg.style.fontSizePt * 0.06)
              ctx.beginPath()
              for (const yy of decorationLines(seg.run, seg.style.fontSizePt)) {
                ctx.moveTo(segX - lineGap, baseline + vertDy + yy)
                ctx.lineTo(segX + seg.widthPx, baseline + vertDy + yy)
              }
              ctx.stroke()
            }
            x = segX + seg.widthPx
          }
        } finally {
          if (stretch) decorate?.(false)
          if (line.bidi) ctx.direction = 'ltr'
          group?.(undefined)
        }
      }
    }
    paintTables(page.tables, ctx)
    const bodyImages = page.images.filter(image => !image.repeated)
    paintImages(bodyImages, ctx, images, 'behind', options?.assets)
    paintImages(bodyImages, ctx, images, 'front', options?.assets)
    paintLines(page.lines)
    if (page.footnotes) {
      if (page.footnotes.separator) {
        ctx.strokeStyle = '#000000'
        ctx.lineWidth = 1
        ctx.beginPath()
        ctx.moveTo(page.footnotes.separator.xPx, page.footnotes.separator.yPx)
        ctx.lineTo(page.footnotes.separator.xPx + page.footnotes.separator.widthPx, page.footnotes.separator.yPx)
        ctx.stroke()
      }
      paintLines(page.footnotes.lines)
    }
    if (page.endnotes) {
      if (page.endnotes.separator) {
        ctx.strokeStyle = '#000000'
        ctx.lineWidth = 1
        ctx.beginPath()
        ctx.moveTo(page.endnotes.separator.xPx, page.endnotes.separator.yPx)
        ctx.lineTo(page.endnotes.separator.xPx + page.endnotes.separator.widthPx, page.endnotes.separator.yPx)
        ctx.stroke()
      }
      paintLines(page.endnotes.lines)
    }
    for (const hf of [page.header, page.footer]) {
      if (!hf) continue
      const repeated = layoutRepeated(hf, measure, firstNumber + pageIndex, totalPages, page)
      ctx.save()
      ctx.beginPath()
      ctx.rect(0, hf.clipTopPx ?? 0, page.widthPx, Math.max(0, (hf.clipBottomPx ?? page.heightPx) - (hf.clipTopPx ?? 0)))
      ctx.clip()
      paintTables(repeated.tables, ctx)
      paintImages(repeated.images, ctx, images, 'behind', options?.assets)
      paintImages(repeated.images, ctx, images, 'front', options?.assets)
      lastFont = ''
      paintLines(repeated.lines)
      ctx.restore()
      lastFont = ''
    }
  })
  ctx.restore()
}

/**
 * The chart boxes one page paints, in reading order (spec 6.6): the header, the body (flow order), then the
 * footer. Header and footer content is laid out for this page, so a repeated chart appears once per page.
 */
/** An upper bound on `pageChartBoxes(page)`, counted without laying anything out (admission before construction). */
export function pageChartBound(page: PageLayout): number {
  let n = 0
  for (const image of page.images) if (!image.repeated && image.drawing?.kind === 'xlsxChart') n++
  for (const hf of [page.header, page.footer]) for (const image of hf?.imageIndex?.keys() ?? []) if (image.drawing?.kind === 'xlsxChart') n++
  return n
}
export function pageChartBoxes(page: PageLayout, measure: MeasureFn, pageNumber: number, totalPages: number): ImageBox[] {
  const charts = (boxes: readonly ImageBox[]) => boxes.filter(box => box.drawing?.kind === 'xlsxChart')
  const repeated = (hf: HFBlock | undefined) => hf && [...hf.imageIndex?.keys() ?? []].some(image => image.drawing?.kind === 'xlsxChart')
    ? charts(layoutRepeated(hf, measure, pageNumber, totalPages, page).images) : []
  return [...repeated(page.header), ...charts(page.images.filter(image => !image.repeated)), ...repeated(page.footer)]
}

/** Replace field runs (PAGE, NUMPAGES) with this page's values. */
function substituteFields(paragraphs: DocxParagraph[], pageNumber: number, totalPages: number): DocxParagraph[] {
  let needsSub = false
  for (const p of paragraphs) {
    for (const r of p.runs)
      if (r.field) {
        needsSub = true
        break
      }
    if (needsSub) break
  }
  if (!needsSub) return paragraphs
  return paragraphs.map((p) => {
    const substituted = new Map<DocxTextRun, DocxTextRun>()
    const runs = p.runs.map((r) => {
      if (!r.field) return r
      const value = r.field === 'PAGE' ? String(pageNumber) : r.field === 'NUMPAGES' ? String(totalPages) : ''
      const run = { ...r, text: value }
      substituted.set(r, run)
      return run
    })
    return {
      ...p,
      runs,
      inline: p.inline?.map((item) =>
        item.kind === 'text' ? { ...item, run: substituted.get(item.run) ?? item.run } : item
      )
    }
  })
}

interface FloatingCellAnchor { image: DocxImage; contentX: number; contentWidth: number; flowY: number }
interface RepeatedLayout { lines: LineBox[]; tables: TableBox[]; images: ImageBox[]; top: number; bottom: number; occupied: boolean }
/** Fixed-page block layout used for bounds, field measurement and painting. */
function layoutRepeated(hf: HFBlock, measure: MeasureFn, pageNumber: number, totalPages: number, page: Pick<PageLayout, 'widthPx' | 'heightPx'>): RepeatedLayout {
  const out: RepeatedLayout = { lines: [], tables: [], images: [], top: hf.yPx, bottom: hf.yPx, occupied: false }
  let y = 0
  const floating: FloatingCellAnchor[] = []
  const addLines = (lines: LineBox[], x = 0, dy = 0) => {
    for (const line of lines) {
      out.lines.push({ ...line, xPx: line.xPx + x, yPx: line.yPx + dy, baselinePx: line.baselinePx === undefined ? undefined : line.baselinePx + dy })
      for (const box of line.inlineImages ?? []) out.images.push({ ...box, xPx: box.xPx + x, yPx: box.yPx + dy, clip: shiftedImageClip(box.clip, x, dy), imageIndex: hf.imageIndex?.get(box.image) ?? -1, drawing: box.image.drawing, chartFallback: box.image.chartFallback })
    }
  }
  for (const block of hf.blocks ?? hf.paragraphs.map(paragraph => ({ kind: 'p' as const, paragraph }))) {
    if (block.kind === 'p') {
      const para = substituteFields([block.paragraph], pageNumber, totalPages)[0]
      y += twipsToPx(para.spacingBeforeTwips ?? 0)
      const laid = layoutParagraph(para, measure, { contentX: hf.xPx, contentWidth: hf.widthPx, startY: y, defaults: hf.defaults, math: hf.math })
      addLines(laid.lines)
      for (const image of para.images ?? []) if (image.floating) floating.push({ image, contentX: hf.xPx, contentWidth: hf.widthPx, flowY: y })
      y = laid.endY + twipsToPx(para.spacingAfterTwips ?? 0)
    } else {
      const substituted: DocxTable = { ...block.table, rows: block.table.rows.map(row => ({ ...row, cells: row.cells.map(cell => ({ ...cell, paragraphs: substituteFields(cell.paragraphs, pageNumber, totalPages) })) })) }
      const table = autoWidthTable(substituted, measure, hf.defaults, hf.widthPx)
      const laid = layoutTableRows(table, measure, hf.defaults, { fromRow: 0, repeatHeader: false, maxHeightPx: Infinity, allowFirstRowOverflow: true, math: hf.math })
      const tableX = hf.xPx + twipsToPx(table.indentTwips ?? 0)
      out.tables.push({ xPx: tableX, yPx: y, widthPx: laid.widthPx, rows: laid.rows })
      addLines(laid.lines, tableX, y)
      floating.push(...laid.floatingAnchors.map(anchor => ({ ...anchor, contentX: anchor.contentX + tableX, flowY: anchor.flowY + y })))
      y += laid.heightPx
    }
  }
  const offset = hf.footer ? hf.yPx - y : hf.yPx
  for (const line of out.lines) { line.yPx += offset; if (line.baselinePx !== undefined) line.baselinePx += offset }
  for (const table of out.tables) table.yPx += offset
  for (const image of out.images) { image.yPx += offset; image.clip = shiftedImageClip(image.clip, 0, offset) }
  for (const { image, flowY, contentX, contentWidth } of floating) {
    const pos = resolveFloating(image, { pageWidthPx: page.widthPx, pageHeightPx: page.heightPx, contentX, contentWidth, flowY: offset + flowY, m: hf.margins ?? { top: offset, bottom: page.heightPx - offset, left: hf.xPx, right: page.widthPx - hf.xPx - hf.widthPx } })
    out.images.push({ xPx: pos.x, yPx: pos.y, widthPx: emuToPx(image.widthEmu), heightPx: emuToPx(image.heightEmu), imageIndex: hf.imageIndex?.get(image) ?? -1, drawing: image.drawing, chartFallback: image.chartFallback, floating: floatingBox(image.floating!) })
  }
  out.occupied = y > 0 || out.lines.length > 0 || out.images.length > 0
  out.top = Math.min(offset, ...out.images.map(image => image.yPx))
  out.bottom = Math.max(offset + y, ...out.images.map(image => image.yPx + image.heightPx), ...out.lines.map(line => line.yPx + line.heightPx))
  return out
}
function refreshRepeatedImages(pages: PageLayout[], measure: MeasureFn, totalPages: number): void {
  for (const [i, page] of pages.entries()) {
    page.images = page.images.filter(image => !image.repeated)
    for (const kind of ['header', 'footer'] as const) if (page[kind]) {
      const laid = layoutRepeated(page[kind], measure, i + 1, totalPages, page)
      page.images.push(...laid.images.map(image => ({ ...image, repeated: kind })))
    }
  }
}

function seg0Font(line: LineBox): string {
  return line.segs[0]?.style.fontFamily ?? 'Calibri'
}

function seg0Size(line: LineBox): number {
  return line.segs[0]?.style.fontSizePt ?? 11
}

const BORDER_WIDTH: Record<string, number> = {
  thin: 1,
  thick: 2.5,
  double: 1,
  single: 1,
  dashed: 1,
  dotted: 1,
}

/** Draw inline images (after tables, beneath text). */
/**
 * Draw images. `pass` selects behind-document anchors (drawn before the text
 * layer) or everything else; the two calls bracket the text paint so a
 * w:behindDoc image sits under it.
 */
function paintImages(
  boxes: ImageBox[],
  ctx: CanvasRenderingContext2D,
  images: Array<CanvasImageSource | undefined> | undefined,
  pass: 'behind' | 'front',
  assets?: ContentPaintAssets
): void {
  for (const box of boxes) {
    if (pass === 'behind' ? !box.floating?.behindDoc : box.floating?.behindDoc) continue
    if (box.clip) {
      ctx.save(); ctx.beginPath(); ctx.rect(box.clip.xPx, box.clip.yPx, box.clip.widthPx, box.clip.heightPx); ctx.clip()
    }
    try {
      if (box.drawing) {
        ctx.save()
        try { ctx.translate(box.xPx, box.yPx); paintDrawing(box.drawing, ctx, box.widthPx, box.heightPx, assets) }
        finally { ctx.restore() }
      } else {
        const img = images?.[box.imageIndex]
        if (img) ctx.drawImage(img as CanvasImageSource, box.xPx, box.yPx, box.widthPx, box.heightPx)
        else if (box.chartFallback) {
          // The selected fallback picture of a chart could not be decoded: its card replaces it (spec 6.3).
          ctx.save()
          try { ctx.translate(box.xPx, box.yPx); paintChartPlaceholder(box.chartFallback, ctx, box.widthPx, box.heightPx) }
          finally { ctx.restore() }
        }
      }
    } finally { if (box.clip) ctx.restore() }
  }
}

function resolveDocxBorder(a: TableCellBorder | undefined, b: TableCellBorder | undefined): TableCellBorder | undefined {
  if (!a || a.style === 'none' || a.style === 'nil') return (b && b.style !== 'none' && b.style !== 'nil') ? b : undefined
  if (!b || b.style === 'none' || b.style === 'nil') return a
  type Border = { spec?: TableCellBorder; css: string }
  const styles = ['single', 'thick', 'double', 'dotted', 'dashed', 'dotDash', 'dotDotDash', 'triple', 'thinThickSmallGap', 'thickThinSmallGap', 'thinThickThinSmallGap', 'thinThickMediumGap', 'thickThinMediumGap', 'thinThickThinMediumGap', 'thinThickLargeGap', 'thickThinLargeGap', 'thinThickThinLargeGap', 'wave', 'doubleWave', 'dashSmallGap', 'dashDotStroked', 'threeDEmboss', 'threeDEngrave', 'outset', 'inset']
  const width = (border: Border) => border.spec?.widthPt !== undefined ? border.spec.widthPt * 4 / 3 : Math.max(1, BORDER_WIDTH[border.css] ?? 1)
  const weight = (border: Border) => {
    const style = border.spec?.style ?? border.css
    if (style === 'dotted' || style === 'dashed') return 1
    const number = style === 'single' || style === 'thin' ? 1 : style === 'thick' ? 2 : style === 'double' ? 3 : Math.max(1, styles.indexOf(style) + 3)
    // Word's conflict weight uses eighths of a point; dotted/dashed have
    // fixed weight 1, so a common pixel scale cannot be canceled here.
    return width(border) * 6 * number
  }
  const winner = (a: Border, b: Border): Border => {
    if (weight(a) !== weight(b)) return weight(a) > weight(b) ? a : b
    const ai = styles.indexOf(a.spec?.style ?? 'single'), bi = styles.indexOf(b.spec?.style ?? 'single')
    if (ai !== bi) return ai < bi ? a : b
    // Darker colors win identical-style ties; reading order settles equality.
    const brightness = (border: Border) => {
      const rgb = /^#?([0-9a-f]{6})$/i.exec(border.spec?.color ?? '000000')?.[1] ?? '000000'
      const r = parseInt(rgb.slice(0, 2), 16), g = parseInt(rgb.slice(2, 4), 16), b = parseInt(rgb.slice(4), 16)
      return [r + b + 2 * g, b + 2 * g, g]
    }
    const ab = brightness(a), bb = brightness(b)
    for (let i = 0; i < ab.length; i++) if (ab[i] !== bb[i]) return ab[i] < bb[i] ? a : b
    return a
  }
  return winner({ spec: a, css: a.style ?? 'single' }, { spec: b, css: b.style ?? 'single' }).spec
}

function hasConflict(a: TableCellBorder | undefined, b: TableCellBorder | undefined): boolean {
  if (!a || !b) return false
  if (a.style === 'none' || a.style === 'nil' || b.style === 'none' || b.style === 'nil') return true
  const wA = a.widthPt !== undefined ? a.widthPt : (BORDER_WIDTH[a.style ?? 'thin'] ? (BORDER_WIDTH[a.style ?? 'thin'] * 3) / 4 : 0.75)
  const wB = b.widthPt !== undefined ? b.widthPt : (BORDER_WIDTH[b.style ?? 'thin'] ? (BORDER_WIDTH[b.style ?? 'thin'] * 3) / 4 : 0.75)
  const cA = a.color ?? 'auto'
  const cB = b.color ?? 'auto'
  const sA = a.style ?? 'single'
  const sB = b.style ?? 'single'
  return Math.abs(wA - wB) > 0.05 || cA !== cB || sA !== sB
}

function paintTables(tables: TableBox[], ctx: CanvasRenderingContext2D): void {
  for (const table of tables) {
    for (const row of table.rows) {
      for (const cell of row.cells) {
        if (cell.fill) {
          ctx.fillStyle = resolveColor(cell.fill)
          ctx.fillRect(table.xPx + cell.xPx, table.yPx + cell.yPx, cell.widthPx, cell.heightPx)
        }
      }
    }
    // Resolved adjacent-border intervals (table-relative coords) per cell edge.
    // A shared gridline stretch between unequal-height neighbors resolves per
    // segment: the winner paints exactly its overlap, and each side keeps its
    // own spec on stretches no neighbor covers. Intervals are recorded on
    // BOTH cells of a resolved pair, so resolution is order-independent and
    // no stretch ever paints twice or drops out.
    type EdgeSide = 'left' | 'right' | 'top' | 'bottom'
    const suppressed = new Map<TableCellBox, Partial<Record<EdgeSide, Array<[number, number]>>>>()
    const addSuppressed = (cell: TableCellBox, side: EdgeSide, lo: number, hi: number): void => {
      if (!(hi > lo + 1e-9)) return
      let sides = suppressed.get(cell)
      if (!sides) { sides = {}; suppressed.set(cell, sides) }
      const list = sides[side] ?? []
      list.push([lo, hi])
      sides[side] = list
    }
    const isCovered = (cell: TableCellBox, side: EdgeSide, lo: number, hi: number): boolean =>
      (suppressed.get(cell)?.[side] ?? []).some(([a, b]) => a <= lo + 1e-6 && hi <= b + 1e-6)
    // Paint the caller's own spec on the parts of [lo, hi] no resolution covers.
    const paintUncovered = (cell: TableCellBox, side: EdgeSide, lo: number, hi: number, paint: (a: number, b: number) => void): void => {
      const covered = (suppressed.get(cell)?.[side] ?? []).slice().sort((p, q) => p[0] - q[0])
      let cursor = lo
      for (const [a, b] of covered) {
        if (a > cursor + 1e-6) paint(cursor, Math.min(a, hi))
        cursor = Math.max(cursor, b)
        if (cursor >= hi - 1e-6) break
      }
      if (cursor < hi - 1e-6) paint(cursor, hi)
    }

    // borders after fills so they sit on top of shading
    for (let ri = 0; ri < table.rows.length; ri++) {
      const row = table.rows[ri]
      for (let ci = 0; ci < row.cells.length; ci++) {
        const cell = row.cells[ci]
        const b = cell.borders
        if (!b) continue
        const cx = table.xPx + cell.xPx
        const cy = table.yPx + cell.yPx
        const draw = (side: 'left' | 'right' | 'top' | 'bottom' | 'tl2br' | 'tr2bl', x1: number, y1: number, x2: number, y2: number, customSpec?: TableCellBorder) => {
          const spec = customSpec ?? cell.borderSpecs?.[side]
          const style = spec?.style ?? b[side]
          ctx.strokeStyle = spec?.color && spec.color !== 'auto' ? resolveColor(spec.color) : '#000000'
          const lw =
            spec?.widthPt !== undefined ? (spec.widthPt * 4) / 3 : Math.max(1, BORDER_WIDTH[style ?? 'thin'] ?? 1)
          ctx.lineWidth = lw
          const offset = spec?.widthPt !== undefined ? 0 : 0.5
          if (style === 'dashed' || style === 'dotted' || style === 'dotDash') {
            ctx.save()
            if (style === 'dashed') ctx.setLineDash([lw * 4, lw * 2])
            else if (style === 'dotted') ctx.setLineDash([lw, lw * 1.5])
            else if (style === 'dotDash') ctx.setLineDash([lw * 3, lw, lw, lw])
            ctx.beginPath()
            ctx.moveTo(x1 + offset, y1 + offset)
            ctx.lineTo(x2 + offset, y2 + offset)
            ctx.stroke()
            ctx.restore()
          } else if (style === 'double') {
            const length = Math.hypot(x2 - x1, y2 - y1)
            if (length > 0) {
              ctx.save()
              try {
                ctx.lineWidth = lw / 3
                const dx = -(y2 - y1) / length * lw / 3
                const dy = (x2 - x1) / length * lw / 3
                for (const sign of [1, -1]) {
                  ctx.beginPath()
                  ctx.moveTo(x1 + offset + sign * dx, y1 + offset + sign * dy)
                  ctx.lineTo(x2 + offset + sign * dx, y2 + offset + sign * dy)
                  ctx.stroke()
                }
              } finally { ctx.restore() }
            }
          } else {
            ctx.beginPath()
            ctx.moveTo(x1 + offset, y1 + offset)
            ctx.lineTo(x2 + offset, y2 + offset)
            ctx.stroke()
          }
        }

        // Left border (own spec on stretches no conflict resolution covers)
        if (b.left) {
          paintUncovered(cell, 'left', cell.yPx, cell.yPx + cell.heightPx, (a, b2) =>
            draw('left', cx, table.yPx + a, cx, table.yPx + b2))
        }

        // Right border: resolve per shared-gridline segment against every
        // overlapping neighbor in any row (merged cells span rows).
        if (b.right) {
          const edgeX = cell.xPx + cell.widthPx
          const y0 = cell.yPx, y1 = cell.yPx + cell.heightPx
          const ownSpec = cell.borderSpecs?.right
          const neighbors = table.rows.flatMap(r => r.cells)
            .filter(c => c !== cell && Math.abs(c.xPx - edgeX) < 1.5 && c.yPx < y1 - 1e-6 && c.yPx + c.heightPx > y0 + 1e-6)
            .sort((p, q) => p.yPx - q.yPx)
          if (!neighbors.some(n => hasConflict(ownSpec, n.borderSpecs?.left))) {
            // No conflict on this edge: legacy full-edge paint, byte-identical
            // (including dash phasing and translucent overdraw).
            draw('right', cx + cell.widthPx, cy, cx + cell.widthPx, cy + cell.heightPx)
          } else {
            const paintGap = (a: number, b2: number): void => {
              paintUncovered(cell, 'right', a, b2, (pa, pb) =>
                draw('right', cx + cell.widthPx, table.yPx + pa, cx + cell.widthPx, table.yPx + pb))
            }
            let cursor = y0
            for (const n of neighbors) {
              const o0 = Math.max(y0, n.yPx), o1 = Math.min(y1, n.yPx + n.heightPx)
              if (o1 <= o0 + 1e-6) continue
              if (o0 > cursor + 1e-6) paintGap(cursor, Math.min(o0, y1))
              if (isCovered(cell, 'right', o0, o1) || isCovered(n, 'left', o0, o1)) {
                cursor = Math.max(cursor, o1)
                continue
              }
              if (hasConflict(ownSpec, n.borderSpecs?.left)) {
                const winner = resolveDocxBorder(ownSpec, n.borderSpecs?.left)
                if (winner) draw('right', cx + cell.widthPx, table.yPx + o0, cx + cell.widthPx, table.yPx + o1, winner)
                addSuppressed(cell, 'right', o0, o1)
                addSuppressed(n, 'left', o0, o1)
              } else {
                // No conflict: legacy overdraw behavior (both sides paint).
                paintGap(o0, o1)
              }
              cursor = Math.max(cursor, o1)
            }
            if (cursor < y1 - 1e-6) paintGap(cursor, y1)
          }
        }

        // Top border (own spec on stretches no conflict resolution covers)
        if (b.top) {
          paintUncovered(cell, 'top', cell.xPx, cell.xPx + cell.widthPx, (a, b2) =>
            draw('top', table.xPx + a, cy, table.xPx + b2, cy))
        }

        // Bottom border: resolve per shared-gridline segment against every
        // overlapping neighbor below (colSpan cells differ in width).
        if (b.bottom) {
          const edgeY = cell.yPx + cell.heightPx
          const x0 = cell.xPx, x1 = cell.xPx + cell.widthPx
          const ownSpec = cell.borderSpecs?.bottom
          const neighbors = table.rows.flatMap(r => r.cells)
            .filter(c => c !== cell && Math.abs(c.yPx - edgeY) < 1.5 && c.xPx < x1 - 1e-6 && c.xPx + c.widthPx > x0 + 1e-6)
            .sort((p, q) => p.xPx - q.xPx)
          if (!neighbors.some(n => hasConflict(ownSpec, n.borderSpecs?.top))) {
            // No conflict on this edge: legacy full-edge paint, byte-identical.
            draw('bottom', cx, cy + cell.heightPx, cx + cell.widthPx, cy + cell.heightPx)
          } else {
            const paintGap = (a: number, b2: number): void => {
              paintUncovered(cell, 'bottom', a, b2, (pa, pb) =>
                draw('bottom', table.xPx + pa, cy + cell.heightPx, table.xPx + pb, cy + cell.heightPx))
            }
            let cursor = x0
            for (const n of neighbors) {
              const o0 = Math.max(x0, n.xPx), o1 = Math.min(x1, n.xPx + n.widthPx)
              if (o1 <= o0 + 1e-6) continue
              if (o0 > cursor + 1e-6) paintGap(cursor, Math.min(o0, x1))
              if (isCovered(cell, 'bottom', o0, o1) || isCovered(n, 'top', o0, o1)) {
                cursor = Math.max(cursor, o1)
                continue
              }
              if (hasConflict(ownSpec, n.borderSpecs?.top)) {
                const winner = resolveDocxBorder(ownSpec, n.borderSpecs?.top)
                if (winner) draw('bottom', table.xPx + o0, cy + cell.heightPx, table.xPx + o1, cy + cell.heightPx, winner)
                addSuppressed(cell, 'bottom', o0, o1)
                addSuppressed(n, 'top', o0, o1)
              } else {
                // No conflict: legacy overdraw behavior (both sides paint).
                paintGap(o0, o1)
              }
              cursor = Math.max(cursor, o1)
            }
            if (cursor < x1 - 1e-6) paintGap(cursor, x1)
          }
        }

        // Diagonal borders
        if (b.tl2br) draw('tl2br', cx, cy, cx + cell.widthPx, cy + cell.heightPx)
        if (b.tr2bl) draw('tr2bl', cx + cell.widthPx, cy, cx, cy + cell.heightPx)
      }
    }
  }
}

/** Origin/size reference for a floating image, in page coordinates. */
function floatingOrigin(
  relativeFrom: string,
  ctx: { pageWidthPx: number; pageHeightPx: number; contentX: number; contentWidth: number; flowY: number; m: { top: number; left: number; right: number; bottom: number } },
): { x: number; y: number; width: number; height: number } {
  const pageWidth = ctx.pageWidthPx
  const pageHeight = ctx.pageHeightPx
  switch (relativeFrom) {
    case 'page':
      return { x: 0, y: 0, width: pageWidth, height: pageHeight }
    case 'margin':
      return { x: ctx.m.left, y: ctx.m.top, width: Math.max(0, pageWidth - ctx.m.left - ctx.m.right), height: Math.max(0, pageHeight - ctx.m.top - ctx.m.bottom) }
    case 'paragraph':
    case 'line':
      return { x: ctx.contentX, y: ctx.flowY, width: ctx.contentWidth, height: 0 }
    default:
      // 'column' and anything else behave like the text column
      return { x: ctx.contentX, y: ctx.flowY, width: ctx.contentWidth, height: 0 }
  }
}

/** Gap left around a wrapped float when its anchor declares none (Word writes 0.125in, 12 px). */
const WRAP_GAP_PX = 12

/** The page box's view of an anchor's wrap settings. */
function floatingBox(f: DocxFloating): NonNullable<ImageBox['floating']> {
  const d = f.distEmu ?? {}
  return {
    behindDoc: f.behindDoc,
    relativeHeight: f.relativeHeight,
    wrap: f.wrap,
    ...(f.wrapText ? { wrapText: f.wrapText } : {}),
    distPx: {
      top: emuToPx(d.top ?? 0),
      bottom: emuToPx(d.bottom ?? 0),
      left: d.left === undefined ? WRAP_GAP_PX : emuToPx(d.left),
      right: d.right === undefined ? WRAP_GAP_PX : emuToPx(d.right),
    },
  }
}

const DEFAULT_DIST_PX = { top: 0, bottom: 0, left: WRAP_GAP_PX, right: WRAP_GAP_PX }

/** The nearest bottom (distB included) of the square/tight floats overlapping `yTop`..`yBottom`, or undefined. */
export function nextWrapEdge(floats: ImageBox[], yTop: number, yBottom: number): number | undefined {
  let edge: number | undefined
  for (const f of floats) {
    if (f.floating?.wrap !== 'square' && f.floating?.wrap !== 'tight') continue
    const d = f.floating.distPx ?? DEFAULT_DIST_PX
    const top = f.yPx - d.top
    const bottom = f.yPx + f.heightPx + d.bottom
    if (top < yBottom && bottom > yTop) edge = Math.min(edge ?? bottom, bottom)
  }
  return edge
}

/**
 * Where a line spanning `yTop`..`yBottom` must move down to so it clears every top-and-bottom float (each extended by
 * its distT above and distB below), or undefined when none is in the way. Text never sits beside such a float.
 */
export function clearOfTopAndBottom(floats: ImageBox[], yTop: number, yBottom: number): number | undefined {
  let to: number | undefined
  for (const f of floats) {
    if (f.floating?.wrap !== 'topAndBottom') continue
    const d = f.floating.distPx ?? DEFAULT_DIST_PX
    const top = f.yPx - d.top
    const bottom = f.yPx + f.heightPx + d.bottom
    if (top < yBottom && bottom > yTop) to = Math.max(to ?? bottom, bottom)
  }
  return to
}

/**
 * Free horizontal bands on a page between `yTop` and `yBottom` after
 * subtracting every floating object that overlaps that band and declares a
 * wrap mode that excludes text from its side.
 *
 * `wrapTopAndBottom` is parsed but deliberately not narrowed here: pushing a
 * whole block above/below a float is a layout decision we do not make yet.
 */
export function freeBandsFor(
  floats: ImageBox[],
  yTop: number,
  yBottom: number,
  contentX: number,
  contentWidth: number,
): Array<{ x: number; width: number }> | undefined {
  const blocking = floats.flatMap(f => {
    if (!f.floating || (f.floating.wrap !== 'square' && f.floating.wrap !== 'tight')) return []
    const d = f.floating.distPx ?? DEFAULT_DIST_PX
    return f.yPx - d.top < yBottom && f.yPx + f.heightPx + d.bottom > yTop ? [{ f, d }] : []
  })
  if (blocking.length === 0) return undefined
  const columnEnd = contentX + contentWidth
  let bands: Array<{ x: number; width: number }> = [{ x: contentX, width: contentWidth }]
  for (const { f, d } of blocking) {
    let rx1 = f.xPx - d.left
    let rx2 = f.xPx + f.widthPx + d.right
    // wrapText: text stays on the named side; 'largest' keeps the wider side of the column
    let side = f.floating!.wrapText
    if (side === 'largest') side = rx1 - contentX >= columnEnd - rx2 ? 'left' : 'right'
    if (side === 'left') rx2 = Math.max(rx2, columnEnd)
    else if (side === 'right') rx1 = Math.min(rx1, contentX)
    const next: Array<{ x: number; width: number }> = []
    for (const b of bands) {
      const bx1 = b.x
      const bx2 = b.x + b.width
      if (rx2 <= bx1 || rx1 >= bx2) {
        next.push(b) // no overlap
        continue
      }
      if (rx1 > bx1) next.push({ x: bx1, width: rx1 - bx1 }) // left remainder
      if (rx2 < bx2) next.push({ x: rx2, width: bx2 - rx2 }) // right remainder
    }
    bands = next
  }
  return bands.filter((b) => b.width > 0)
}

/** Resolve a floating image's page position from its anchor. */
function resolveFloating(
  image: {
    widthEmu: number
    heightEmu: number
    floating?: {
      posH: { relativeFrom: string; offsetEmu: number; align?: string }
      posV: { relativeFrom: string; offsetEmu: number; align?: string }
    }
  },
  ctx: { pageWidthPx: number; pageHeightPx: number; contentX: number; contentWidth: number; flowY: number; m: { top: number; left: number; right: number; bottom: number } },
): { x: number; y: number } {
  const w = emuToPx(image.widthEmu)
  const h = emuToPx(image.heightEmu)
  const f = image.floating
  if (!f) return { x: ctx.contentX, y: ctx.flowY }
  const ox = floatingOrigin(f.posH.relativeFrom, ctx)
  const oy = floatingOrigin(f.posV.relativeFrom, ctx)
  let x = ox.x + emuToPx(f.posH.offsetEmu)
  let y = oy.y + emuToPx(f.posV.offsetEmu)
  const alignH = f.posH.align
  if (alignH === 'center') x = ox.x + Math.max(0, (ox.width - w) / 2)
  else if (alignH === 'right') x = ox.x + Math.max(0, ox.width - w)
  const alignV = f.posV.align
  if (alignV === 'center') y = oy.y + Math.max(0, (oy.height - h) / 2)
  else if (alignV === 'bottom') y = oy.y + Math.max(0, oy.height - h)
  return { x, y }
}

// ---------- table layout ----------

interface CellBorderCss { style?: string; color?: string }

/** A vertical merge: one cell spanning rows startRow..endRow in a column. */
interface MergeRegion {
  startRow: number
  endRow: number
  startCol: number
  colSpan: number
  fill?: string
  borders?: { left?: string; right?: string; top?: string; bottom?: string; tl2br?: string; tr2bl?: string }
  borderSpecs?: TableCellBox['borderSpecs']
}

interface CellPosition {
  cell: DocxTableCell
  col: number
  span: number
}

/** Column index of every cell, mirroring the layout loop's grid accounting. */
function rowCellPositions(table: DocxTable): CellPosition[][] {
  return table.rows.map((row) => {
    const out: CellPosition[] = []
    let col = row.gridBefore ?? 0
    for (const cell of row.cells) {
      out.push({ cell, col, span: Math.max(1, cell.gridSpan) })
      col += Math.max(1, cell.gridSpan)
    }
    return out
  })
}

/**
 * Resolve vertical merges into regions keyed by `${row}:${col}`. A
 * `vMerge` restart opens a region; following `continue` cells close it.
 */
function computeMergeRegions(table: DocxTable, positions: CellPosition[][]): Map<string, MergeRegion> {
  const regions = new Map<string, MergeRegion>()
  const key = (r: number, c: number) => `${r}:${c}`
  for (let r = 0; r < table.rows.length; r++) {
    for (const { cell, col, span } of positions[r]) {
      if (cell.vMerge !== 'restart') continue
      const tb = table.borders
      const spec = (side: 'left' | 'right' | 'top' | 'bottom'): TableCellBorder | undefined => {
        const cb = cell.borders
        if (cb && side in cb) return cb[side]
        if (tb) return tb[side] ?? (side === 'top' || side === 'bottom' ? tb.insideH : tb.insideV)
        return undefined
      }
      const cb = cell.borders
      const region: MergeRegion = {
        startRow: r,
        endRow: r,
        startCol: col,
        colSpan: span,
        fill: 'fill' in cell ? cell.fill : table.fill,
        borders: {
          left: borderCss(spec('left')),
          right: borderCss(spec('right')),
          top: borderCss(spec('top')),
          bottom: borderCss(spec('bottom')),
          tl2br: borderCss(cb && 'tl2br' in cb ? cb.tl2br : tb?.tl2br),
          tr2bl: borderCss(cb && 'tr2bl' in cb ? cb.tr2bl : tb?.tr2bl),
        },
        borderSpecs: { left: spec('left'), right: spec('right'), top: spec('top'), bottom: spec('bottom'), tl2br: cell.borders && 'tl2br' in cell.borders ? cell.borders.tl2br : tb?.tl2br, tr2bl: cell.borders && 'tr2bl' in cell.borders ? cell.borders.tr2bl : tb?.tr2bl }
      }
      // extend over following continue cells
      for (let rr = r + 1; rr < table.rows.length; rr++) {
        const cont = positions[rr].find((p) => p.col === col)
        if (!cont || cont.cell.vMerge !== 'continue') break
        region.endRow = rr
        regions.set(key(rr, col), region)
      }
      regions.set(key(r, col), region)
    }
  }
  return regions
}

/** Each table's cell positions, vertical merges and header rows, kept for the many chunks a long table is laid out in. */
const tableGeometry = new WeakMap<DocxTable, { positions: CellPosition[][]; regions: Map<string, MergeRegion>; headerIndices: number[] }>()
function tableGeometryOf(table: DocxTable): { positions: CellPosition[][]; regions: Map<string, MergeRegion>; headerIndices: number[] } {
  let geometry = tableGeometry.get(table)
  if (!geometry) {
    const positions = rowCellPositions(table)
    geometry = { positions, regions: computeMergeRegions(table, positions), headerIndices: table.rows.flatMap((row, i) => row.isHeader ? [i] : []) }
    tableGeometry.set(table, geometry)
  }
  return geometry
}

function borderCss(b: CellBorderCss | undefined): string | undefined {
  if (!b || !b.style) return undefined
  if (b.style === 'single' || b.style === 'thin') return 'thin'
  return b.style
}

/** Derive preferred widths and shrink wrappable columns to the page width. */
function autoWidthTable(
  table: DocxTable,
  measure: MeasureFn,
  defaults: { fontFamily: string; fontSizePt: number },
  availableWidth: number,
): DocxTable {
  if (!table.autoWidth) return table
  const padding = twipsToPx(table.cellMargins.leftTwips + table.cellMargins.rightTwips)
  const widths = table.gridColsTwips.map(() => Math.max(padding + 1, 1))
  const minimums = [...widths]
  const expand = (columns: number[], column: number, span: number, needed: number) => {
    const current = columns.slice(column, column + span).reduce((a, b) => a + b, 0)
    const extra = Math.max(0, needed - current) / span
    for (let c = column; c < column + span && c < columns.length; c++) columns[c] += extra
  }
  for (const row of table.rows) {
    let column = row.gridBefore ?? 0
    for (const cell of row.cells) {
      const span = Math.max(1, cell.gridSpan)
      const cm = cell.margins ?? table.cellMargins
      const padding = twipsToPx(cm.leftTwips + cm.rightTwips)
      const textWidth = Math.max(0, ...cell.paragraphs.map(paragraph =>
        // Match pushWord's measurements, including spaces. Kerning across a
        // whole string can otherwise make an intrinsically sized cell wrap.
        paragraph.runs.reduce((width, run) => width + run.text.split(/( )/)
          .reduce((sum, chunk) => sum + measure(chunk, runStyleOf(run, defaults)), 0), 0)
          + twipsToPx((paragraph.indentLeftTwips ?? 0) + (paragraph.indentRightTwips ?? 0))))
      const wordWidth = Math.max(0, ...cell.paragraphs.flatMap(paragraph =>
        paragraph.runs.flatMap(run => run.text.split(/\s+/).map(word => measure(word, runStyleOf(run, defaults))))))
      const imageWidth = Math.max(0, ...cell.paragraphs.flatMap(paragraph =>
        paragraph.images.filter(image => !image.floating).map(image => emuToPx(image.widthEmu))))
      expand(widths, column, span, Math.max(textWidth, imageWidth) + padding + 0.01)
      expand(minimums, column, span, Math.max(wordWidth, imageWidth) + padding)
      column += span
    }
  }
  const total = widths.reduce((a, b) => a + b, 0)
  if (total > availableWidth) {
    const minimum = minimums.reduce((a, b) => a + b, 0)
    for (let i = 0; i < widths.length; i++) {
      widths[i] = minimum >= availableWidth ? minimums[i] * availableWidth / minimum
        : minimums[i] + (widths[i] - minimums[i]) * (availableWidth - minimum) / (total - minimum)
    }
  }
  return { ...table, gridColsTwips: widths.map(width => width * 15) }
}

/**
 * Lay out a horizontal slice of a table — cell rects + text lines relative to
 * (0,0) at the table origin. Starts at row `fromRow`, optionally repeats the
 * header rows, and stops before exceeding `maxHeightPx` so the caller can
 * split the table across pages. `consumedRows` counts source rows placed.
 */
/** Word cell textDirection mapped onto the shared text engine. lrTb keeps the
 * ordinary horizontal path. Word tbRl
 * rotates the whole line (shared vert); tbRlV/tbLrV keep mixed upright CJK
 * (shared eaVert/mongolianVert frames for RTL/LTR column progression). */
const CELL_TEXT_DIRECTIONS = { tbRl: 'vert', tbRlV: 'eaVert', btLr: 'vert270', tbLrV: 'mongolianVert', lrTbV: 'horz' } as const
type VerticalCellMode = keyof typeof CELL_TEXT_DIRECTIONS

/** Lay a cell paragraph in its local direction bounds, projecting shared
 * placed segments into LineBoxes with absolute page-space transforms. The
 * engine resolves wrapping, glyph orientation and column order; the cell
 * keeps margins, alignment slack, merged height and document flow. */
function layoutVerticalCellParagraphs(
  paras: DocxParagraph[],
  measure: MeasureFn,
  mode: VerticalCellMode,
  contentX: number,
  startY: number,
  innerW: number,
  defaults: { fontFamily: string; fontSizePt: number },
  innerH?: number,
  cellAlign: 'top' | 'center' | 'bottom' = 'top'
): { lines: LineBox[]; endY: number; perPara: Array<{ lines: LineBox[]; endY: number }> } {
  const openType = (defaults as LayoutDefaults).openType
  // Preserve shaped authored runs and paragraph-local source provenance.
  // The shared engine handles grapheme alignment across style boundaries. All paragraphs
  // share one engine call so consecutive paragraphs continue into fresh
  // transverse columns instead of restarting on the same one.
  const sources: DocxTextRun[][] = paras.map(() => [])
  const scope = {}
  const paragraphSources = paras.map((para, order) => ({ text: (para.inline?.filter(item => item.kind === 'text').map(item => item.run) ?? para.runs).map(run => run.text.split(PAGE_BREAK).join('')).join(''), scope, order }))
  const images: DocxImage[] = []
  const bodyParagraphs: Array<DrawingTextParagraph & { paraIndex: number }> = []
  for (const [paraIndex, para] of paras.entries()) {
    const runs: Array<{ text: string; fontSizePt: number; fontFamily: string; color?: string; bold?: boolean; italic?: boolean }> = []
    const inlineSlots: NonNullable<DrawingTextParagraph['inlineSlots']> = []
    let sourceOffset = 0
    const items = para.inline ?? [...para.runs.map(run => ({ kind: 'text' as const, run })), ...para.images.map(image => ({ kind: 'image' as const, image }))]
    for (const item of items) {
      if (item.kind === 'image') {
        if (item.image.floating) continue
        const width = emuToPx(item.image.widthEmu), height = emuToPx(item.image.heightEmu)
        if (width > 0 && height > 0 && Number.isFinite(width + height)) inlineSlots.push({ id: images.push(item.image) - 1, sourceOffset, width, height })
        continue
      }
      const run = item.run
      // Word ignores a manual page break in a table cell
      const text = run.text.split(PAGE_BREAK).join('')
      if (!text) continue
      const style = {
        fontSizePt: run.fontSizePt ?? defaults.fontSizePt,
        fontFamily: run.fontFamily ?? defaults.fontFamily,
        color: run.color,
        bold: run.bold,
        italic: run.italic,
        // Rides the drawing layout's run styles back to the measurer, so a shaped run keeps its OpenType settings.
        features: runFeatures(run, run.fontSizePt ?? defaults.fontSizePt, openType)
      }
      sources[paraIndex].push(run)
      runs.push({ ...style, text }); sourceOffset += text.length
    }
    bodyParagraphs.push({ runs, inlineSlots, align: para.align, level: 0, paraIndex,
      defaultProperties: { fontFamily: defaults.fontFamily, fontSizePt: defaults.fontSizePt },
      wordLineSpacing: para.lineSpacing ?? { rule: 'auto', value: 240 },
      spaceBefore: { kind: 'points', value: (para.spacingBeforeTwips ?? 0) / 20 },
      spaceAfter: { kind: 'points', value: (para.spacingAfterTwips ?? 0) / 20 } })
  }
  if (!bodyParagraphs.length) return { lines: [], endY: startY, perPara: paras.map(() => ({ lines: [], endY: startY })) }
  // Paragraph indents ride on the engine paragraphs (twips to EMU), so every
  // paragraph keeps its resolved left/right/first-line properties instead of
  // only the first paragraph's. Multi-paragraph fixed-measure tests pin this.
  const EMU_PER_TWIP = 635
  for (const [bodyIndex, bodyPara] of bodyParagraphs.entries()) {
    const source = paras[bodyPara.paraIndex]
    const withIndents = {
      ...bodyPara,
      marginLeftEmu: (source.indentLeftTwips ?? 0) * EMU_PER_TWIP,
      marginRightEmu: (source.indentRightTwips ?? 0) * EMU_PER_TWIP,
      indentEmu: firstLineWithoutMarker(source) * EMU_PER_TWIP
    }
    bodyParagraphs[bodyIndex] = withIndents
  }
  const flowX = contentX
  const flowW = innerW
  if (flowW <= 0) return { lines: [], endY: startY, perPara: paras.map(() => ({ lines: [], endY: startY })) }
  const direction = CELL_TEXT_DIRECTIONS[mode] as TextDirection
  // Auto/atLeast rows first measure their natural writing-local flow length.
  // Exact rows and the final projection use the actual cell interior instead.
  // In particular vert270's bottom origin must be a cell bound, not a sentinel.
  const featuresOf = (style: object): string | undefined => (style as { features?: string }).features
  const localMetrics = (style: RunStyle, text?: string) => measure.metrics?.(style, text) ?? { ascent: style.fontSizePt * .8, descent: style.fontSizePt * .2, normalHeight: style.fontSizePt * 96 / 72 * 1.2 }
  const naturalFlowH = Math.max(1, ...bodyParagraphs.map(bodyPara => {
    const para = paras[bodyPara.paraIndex]
    const advance = bodyPara.runs.reduce((sum, run) => {
      const size = run.fontSizePt ?? defaults.fontSizePt
      const runStyle: RunStyle = { fontFamily: run.fontFamily ?? defaults.fontFamily, fontSizePt: size, bold: !!run.bold, italic: !!run.italic, features: featuresOf(run) }
      const width = measure(run.text, runStyle)
      const advance = direction === 'eaVert' || mode === 'tbLrV' ? graphemes(run.text).reduce((total, cluster) => {
        const orientation = clusterOrientation(cluster.text)
        const clusterWidth = measure(cluster.text, runStyle)
        const ink = localMetrics(runStyle, cluster.text)
        return total + (orientation === 'U' || orientation === 'Tu' ? Math.max(size * 96 / 72, clusterWidth, ink.ascent + ink.descent) : clusterWidth)
      }, 0) : width
      return sum + advance
    }, 0)
    return advance + (bodyPara.inlineSlots ?? []).reduce((sum, slot) => sum + (mode === 'lrTbV' ? slot.width : slot.height), 0) + twipsToPx((para.indentLeftTwips ?? 0) + (para.indentRightTwips ?? 0) + Math.max(0, para.indentFirstLineTwips ?? 0))
  }))
  const flowH = innerH === undefined ? naturalFlowH : Math.max(0, innerH)
  const isRotated = (text: string) => { const orientation = clusterOrientation(text); return orientation === 'U' || orientation === 'Tu' }
  const projectedAdvance = (text: string, style: RunStyle): number => {
    if (mode !== 'lrTbV') return measure(text, style)
    let width = 0, shaped = ''
    for (const cluster of graphemes(text)) {
      if (isRotated(cluster.text)) { const ink = localMetrics(style, cluster.text); width += measure(shaped, style) + ink.ascent + ink.descent; shaped = '' }
      else shaped += cluster.text
    }
    return width + measure(shaped, style)
  }
  const laid = layoutTextBody(
    { direction, paragraphs: bodyParagraphs, anchor: 't', wrap: true,
      insetLeftEmu: 0, insetRightEmu: 0, insetTopEmu: 0, insetBottomEmu: 0 },
    flowW, flowH, (text, style) => {
      const runStyle: RunStyle = { fontFamily: style.fontFamily ?? defaults.fontFamily, fontSizePt: style.fontSizePt ?? defaults.fontSizePt,
        bold: !!style.bold, italic: !!style.italic, features: featuresOf(style) }
      const metrics = localMetrics(runStyle, text)
      const projectedHeight = mode === 'lrTbV' ? Math.max(0, ...graphemes(text).filter(cluster => isRotated(cluster.text)).map(cluster => measure(cluster.text, runStyle))) : 0
      return { width: projectedAdvance(text, runStyle), ...metrics, normalHeight: Math.max(metrics.normalHeight ?? metrics.ascent + metrics.descent, projectedHeight) }
    }
  )
  // Group placed lines back to source paragraphs; placed paragraphIndex
  // counts body paragraphs, mapped through paraIndex. Origins are built
  // box-local in e; the cy walk below assigns absolute f per paragraph
  // (shared flow origin for vertical modes, stacked with spacing for lrTbV).
  type BuiltSeg = { seg: Segment; owner: number; flowAdvance: number; size: number; upright: boolean }
  type BuiltLine = { line: (typeof laid.lines)[number]; owner: number; para: DocxParagraph; segs: BuiltSeg[]; minE: number; maxE: number; maxSize: number; isParagraphEnd: boolean }
  const built: BuiltLine[] = []
  for (const [lineIndex, line] of laid.lines.entries()) {
    const owner = bodyParagraphs[line.paragraphIndex]?.paraIndex ?? 0
    const para = paras[owner]
    const isParagraphEnd = lineIndex === laid.lines.length - 1 || laid.lines[lineIndex + 1].paragraphIndex !== line.paragraphIndex
    const out: BuiltLine = { line, owner, para, segs: [], minE: Infinity, maxE: -Infinity, maxSize: 0, isParagraphEnd }
    if (mode === 'lrTbV') {
      // Replay measured horizontal positions, including authored indents,
      // justification and physical slots. Latin stays shaped; East Asian
      // glyphs occupy their measured CW band, centered in the resolved line.
      type Bit = { text: string; origin: DocxTextRun; style: RunStyle; advance: number; inkWidth: number; x: number; upright: boolean; start: number; end: number; runIndex: number }
      const bits: Bit[] = []
      for (const seg of line.segments) {
        const origin = sources[owner]?.[seg.runIndex]
        if (!origin) continue
        const style: RunStyle = {
          fontFamily: origin.fontFamily ?? defaults.fontFamily,
          fontSizePt: origin.fontSizePt ?? defaults.fontSizePt,
          bold: !!origin.bold,
          italic: !!origin.italic,
          features: runFeatures(origin, origin.fontSizePt ?? defaults.fontSizePt, openType)
        }
        for (const cluster of graphemes(seg.text)) {
          const orientation = clusterOrientation(cluster.text)
          const upright = orientation === 'U' || orientation === 'Tu'
          const x = seg.x + projectedAdvance(seg.text.slice(0, cluster.start), style)
          const previous = bits[bits.length - 1]
          if (!upright && previous && !previous.upright && previous.origin === origin && previous.end === seg.sourceStart + cluster.start && Math.abs(previous.x + previous.advance - x) < 1e-8 && (para.align !== 'justify' || cluster.text !== ' ' && previous.text !== ' ')) {
            previous.text += cluster.text; previous.advance = previous.inkWidth = measure(previous.text, style); previous.end = seg.sourceStart + cluster.start + cluster.text.length
          } else bits.push({ text: cluster.text, origin, style, advance: projectedAdvance(cluster.text, style), inkWidth: measure(cluster.text, style), x, upright,
            start: seg.sourceStart + cluster.start, end: seg.sourceStart + cluster.start + cluster.text.length, runIndex: seg.runIndex })
        }
      }
      for (const bit of bits) {
        out.maxSize = Math.max(out.maxSize, bit.style.fontSizePt)
        // Box-local origin (the second pass adds contentX/cy); paragraph
        // indents already ride the engine paragraphs measured above.
        const metrics = localMetrics(bit.style, bit.text)
        const e = bit.x + (bit.upright ? metrics.ascent : 0)
        const f = bit.upright ? line.y + (line.height - bit.inkWidth) / 2 : line.baseline
        out.segs.push({
          seg: {
            text: bit.text,
            run: bit.origin,
            style: bit.style,
            widthPx: bit.inkWidth,
            logical: { source: paragraphSources[owner], start: bit.start, end: bit.end, run: bit.runIndex, line: lineIndex },
            transform: bit.upright
              ? { a: 0, b: 1, c: -1, d: 0, e, f }
              : { a: 1, b: 0, c: 0, d: 1, e, f }
          },
          owner,
          flowAdvance: bit.upright ? bit.advance : bit.style.fontSizePt * 0.2,
          size: bit.style.fontSizePt,
          upright: bit.upright
        })
        out.minE = Math.min(out.minE, e)
        out.maxE = Math.max(out.maxE, e)
      }
    } else {
      for (const seg of line.segments) {
        const origin = sources[owner]?.[seg.runIndex]
        if (!origin) continue
        const style: RunStyle = {
          fontFamily: origin.fontFamily ?? defaults.fontFamily,
          fontSizePt: origin.fontSizePt ?? defaults.fontSizePt,
          bold: !!origin.bold,
          italic: !!origin.italic,
          features: runFeatures(origin, origin.fontSizePt ?? defaults.fontSizePt, openType)
        }
        out.maxSize = Math.max(out.maxSize, style.fontSizePt)
        const widthPx = measure(seg.text, style)
        const placed = seg.transform
        if (placed) {
          out.segs.push({
            seg: { text: seg.text, run: origin, style, widthPx, transform: { ...placed }, logical: { source: paragraphSources[owner], start: seg.sourceStart, end: seg.sourceEnd,
              run: seg.runIndex, line: lineIndex, flow: 'vertical', graphemeBoundaries: seg.graphemeBoundaries,
              ...(seg.orientation === 'upright' ? { ink: { ascent: localMetrics(style, seg.text).ascent, descent: localMetrics(style, seg.text).descent } } : {}) } },
            owner,
            flowAdvance: placed.b === 1 && placed.a === 0 && placed.c === -1 && placed.d === 0 ? widthPx
              : seg.orientation === 'upright' ? localMetrics(style, seg.text).descent : style.fontSizePt * 0.2,
            size: style.fontSizePt,
            upright: false
          })
          out.minE = Math.min(out.minE, placed.e)
          out.maxE = Math.max(out.maxE, placed.e)
        } else {
          out.segs.push({ seg: { text: seg.text, run: origin, style, widthPx }, owner, flowAdvance: 0, size: style.fontSizePt, upright: false })
        }
      }
    }
    for (const slot of line.inlineSlots ?? []) { out.minE = Math.min(out.minE, slot.x); out.maxE = Math.max(out.maxE, slot.x + slot.width) }
    built.push(out)
  }
  // Assign absolute origins: vertical modes share one flow origin (each
  // paragraph already continued into fresh transverse columns); lrTbV stacks
  // paragraphs with spacing like horizontal flow.
  const lines: LineBox[] = []
  const perPara: Array<{ lines: LineBox[]; endY: number }> = paras.map(() => ({ lines: [], endY: startY }))
  const horizontalSlack = mode === 'lrTbV' && innerH !== undefined ? Math.max(0, innerH - laid.height) : 0
  const cy = startY + (cellAlign === 'center' ? horizontalSlack / 2 : cellAlign === 'bottom' ? horizontalSlack : 0)
  // A rotated Word cell's vertical alignment is transverse to its paragraph
  // flow: top/center/bottom become left/center/right for bottom-to-top text.
  const transverseSlack = Math.max(0, innerW - laid.height)
  const cellShift = cellAlign === 'center' ? transverseSlack / 2 : cellAlign === 'bottom' ? transverseSlack : 0
  for (const [builtIndex, item] of built.entries()) {
    const finalSegs: Segment[] = []
    let lineFlow = 0
    // Transverse paragraph margins anchor vertical columns: the shared
    // engine narrows wrapping but always anchors at the body edge, so shift
    // RTL columns left by the right indent. btLr indents are already resolved
    // along its writing-local flow; cell alignment positions its column block.
    // lrTbV placed x already carries engine paragraph offsets.
    const ownerPara = paras[item.owner]
    const transverseShift = mode === 'tbRl' || mode === 'tbRlV'
      ? -twipsToPx(ownerPara.indentRightTwips ?? 0) - cellShift
      : mode === 'btLr' ? cellShift : 0
    for (const builtSeg of item.segs) {
      const absolute: LocalAffine | undefined = builtSeg.seg.transform
        ? { ...builtSeg.seg.transform, e: builtSeg.seg.transform.e + contentX + transverseShift, f: builtSeg.seg.transform.f + cy }
        : undefined
      finalSegs.push(absolute ? { ...builtSeg.seg, transform: absolute } : builtSeg.seg)
      if (absolute) lineFlow = Math.max(lineFlow, mode === 'btLr'
        ? flowH - builtSeg.seg.transform!.f + builtSeg.seg.widthPx
        : builtSeg.seg.transform!.f + builtSeg.flowAdvance)
    }
    const inlineImages = item.line.inlineSlots?.map(slot => ({ image: images[slot.id], xPx: contentX + transverseShift + slot.x, yPx: cy + slot.y, widthPx: slot.width, heightPx: slot.height,
      clip: innerH === undefined ? undefined : { xPx: contentX, yPx: startY, widthPx: innerW, heightPx: Math.max(0, innerH) } }))
    for (const image of inlineImages ?? []) lineFlow = Math.max(lineFlow, image.yPx + image.heightPx - cy)
    const flowTop = mode === 'btLr' && finalSegs.length ? Math.min(...finalSegs.map(seg => seg.transform!.f - seg.widthPx)) : cy + item.line.y
    const flowBottom = mode === 'btLr' && finalSegs.length ? Math.max(...finalSegs.map(seg => seg.transform!.f)) : flowTop + Math.max(item.line.height, lineFlow)
    const minE = (item.minE === Infinity ? item.line.x : item.minE) + contentX + transverseShift
    const extent = item.maxE === -Infinity ? 0 : item.maxE - item.minE
    const box: LineBox = {
      xPx: mode === 'lrTbV' ? flowX : minE,
      yPx: flowTop,
      widthPx: mode === 'lrTbV' ? innerW : Math.max(1, extent) + item.maxSize,
      heightPx: mode === 'btLr' ? flowBottom - flowTop : mode === 'lrTbV' ? item.line.height : Math.max(item.line.height, lineFlow),
      segs: finalSegs, inlineImages,
      align: mode === 'lrTbV' ? item.para.align : 'left',
      isParagraphEnd: item.isParagraphEnd,
      contentWidthPx: innerW,
      baselinePx: cy + item.line.baseline,
      logical: { source: paragraphSources[item.owner], start: item.line.inlineSlots?.[0]?.sourceOffset ?? paragraphSources[item.owner].text.length, end: item.line.inlineSlots?.[0]?.sourceOffset ?? paragraphSources[item.owner].text.length,
        line: builtIndex, ...(mode === 'lrTbV' ? {} : { flow: 'vertical' as const }) },
      defaultStyle: { fontFamily: paras[item.owner].runs[0]?.fontFamily ?? defaults.fontFamily, fontSizePt: paras[item.owner].runs[0]?.fontSizePt ?? defaults.fontSizePt, bold: !!paras[item.owner].runs[0]?.bold, italic: !!paras[item.owner].runs[0]?.italic }
    }
    lines.push(box)
    perPara[item.owner].lines.push(box)
    const endY = mode === 'lrTbV' ? cy + item.line.y + item.line.height : cy + lineFlow
    perPara[item.owner].endY = Math.max(perPara[item.owner].endY, endY)
  }
  if (mode === 'tbLrV' && lines.length) {
    // The shared mixed LTR frame preserves each column's physical pitch,
    // including images wider than the text. Anchor the complete block left.
    const leftmost = Math.min(...lines.map(line => line.xPx).filter(Number.isFinite))
    const anchor = contentX + cellShift - leftmost
    if (anchor !== 0) {
      for (const line of lines) {
        line.xPx += anchor
        for (const seg of line.segs) if (seg.transform) seg.transform = { ...seg.transform, e: seg.transform.e + anchor }
        for (const image of line.inlineImages ?? []) image.xPx += anchor
      }
    }
  }
  // Intrinsic row sizing includes the trailing paragraph margin as well as
  // glyph advances. Dropping it would make final projection wrap a row that
  // was just measured as one column.
  const endY = mode === 'btLr' && innerH === undefined ? startY + naturalFlowH : mode === 'lrTbV' ? cy + laid.height : Math.max(startY, ...perPara.map(p => p.endY))
  return { lines, endY, perPara }
}
function layoutTableRows(
  table: DocxTable,
  measure: MeasureFn,
  defaults: { fontFamily: string; fontSizePt: number },
  opts: { fromRow: number; repeatHeader: boolean; maxHeightPx: number; allowFirstRowOverflow: boolean; math?: DocxMathContext; stopBeforeRow?: number }
): { lines: LineBox[]; rows: TableRowBox[]; floatingAnchors: FloatingCellAnchor[]; widthPx: number; heightPx: number; consumedRows: number } {
  const lines: LineBox[] = []
  const floatingAnchors: FloatingCellAnchor[] = []
  const colOffsets = prefixSum(table.gridColsTwips)
  const colWidths = table.gridColsTwips
  const widthPx = twipsToPx(colOffsets[colOffsets.length - 1] ?? 0)


  const committedRows: TableRowBox[] = []
  const { positions, regions, headerIndices } = tableGeometryOf(table)
  const regionKey = (r: number, c: number) => `${r}:${c}`
  // smallest source row this chunk lays out; merges starting before it were
  // opened on an earlier page and must be continued as plain boxes here
  const minRowIndex = Math.min(opts.fromRow, ...(opts.repeatHeader ? headerIndices : []))

  const repeatedHeader = opts.repeatHeader ? headerIndices : []
  /** The repeated header rows, then the rows from `fromRow` on. */
  function* queue(): Generator<{ row: DocxTableRow; rowIndex: number; counts: boolean }> {
    for (const rowIndex of repeatedHeader) yield { row: table.rows[rowIndex], rowIndex, counts: false }
    for (let rowIndex = opts.fromRow; rowIndex < table.rows.length; rowIndex++) yield { row: table.rows[rowIndex], rowIndex, counts: true }
  }

  let yRel = 0
  let consumedRows = 0
  let contentPlaced = 0

  /** merge regions whose box is still open in this chunk */
  const openMerges = new Map<string, TableCellBox>()
  const mergedAlignments: Array<{ box: TableCellBox; lines: LineBox[]; anchors: FloatingCellAnchor[]; initialHeight: number; factor: number }> = []
  const finalDirectionLayouts: Array<{ box: TableCellBox; start: number; count: number; project: (height: number) => LineBox[] }> = []

  for (const { row, rowIndex, counts } of queue()) {
    // a row that starts a new page ends this chunk
    if (counts && opts.stopBeforeRow !== undefined && rowIndex >= opts.stopBeforeRow) break
    // lay the row into temporary coordinates (relative to its own top)
    const entries: Array<{
      cellBox: TableCellBox
      lines: LineBox[]
      anchors: FloatingCellAnchor[]
      contentH: number
      vAlign: 'top' | 'center' | 'bottom'
      col: number
      project?: (height: number) => LineBox[]
    }> = []
    let rowContentH = 0
    for (const { cell, col, span } of positions[rowIndex]) {
      if (cell.vMerge === 'continue') {
        continue
      }
      let cellW = 0
      for (let i = col; i < col + span && i < colWidths.length; i++) cellW += colWidths[i]
      const cellXPx = twipsToPx(colOffsets[col] ?? 0)
      const cm = cell.margins ?? table.cellMargins
      const margins = { top: twipsToPx(cm.topTwips), bottom: twipsToPx(cm.bottomTwips), left: twipsToPx(cm.leftTwips), right: twipsToPx(cm.rightTwips) }
      const innerW = twipsToPx(cellW) - margins.left - margins.right
      if (innerW <= 0) continue
      let cellLines: LineBox[] = []
      let project: ((height: number) => LineBox[]) | undefined
      const cellAnchors: FloatingCellAnchor[] = []
      let cy = margins.top
      const verticalMode = cell.textDirection && cell.textDirection !== 'lrTb' ? cell.textDirection : undefined
      if (verticalMode && cell.paragraphs.length) {
        // One shared engine call for the whole cell so consecutive paragraphs
        // continue into fresh transverse columns with spacing accounted.
        const layoutCell = (innerHeight?: number) => layoutVerticalCellParagraphs(cell.paragraphs, measure, verticalMode, cellXPx + margins.left, margins.top, innerW, defaults, innerHeight, cell.vAlign)
        const exactInnerH = row.heightRule === 'exact' && row.heightTwips !== undefined ? twipsToPx(row.heightTwips) - margins.top - margins.bottom : undefined
        const laid = layoutCell(exactInnerH)
        for (const para of cell.paragraphs) {
          for (const image of para.images ?? []) if (image.floating)
            cellAnchors.push({ image, contentX: cellXPx + margins.left, contentWidth: innerW, flowY: cy })
        }
        cellLines = laid.lines
        cy = laid.endY
        if (verticalMode) {
          // Row heights (including vertical merges) are known only after the
          // chunk is committed. Re-layout in that final writing-local frame;
          // paragraphs share its bottom, while wrapping uses its full height.
          project = height => {
            const final = layoutCell(height - margins.top - margins.bottom)
            return final.lines
          }
        }
      } else for (const para of cell.paragraphs) {
        cy += twipsToPx(para.spacingBeforeTwips ?? 0)
        for (const image of para.images ?? []) if (image.floating)
          cellAnchors.push({ image, contentX: cellXPx + margins.left, contentWidth: innerW, flowY: cy })
        const laid = layoutParagraph(para, measure, {
          contentX: cellXPx + margins.left,
          contentWidth: innerW,
          startY: cy,
          defaults,
          math: opts.math
        })
        cellLines = cellLines.concat(laid.lines)
        cy = laid.endY + twipsToPx(para.spacingAfterTwips ?? 0)
      }
      const contentH =
        cellLines.length > 0
          ? cy + margins.bottom
          : margins.top + margins.bottom + singleLineHeightPx(defaultRunStyle(defaults), measure) * 0.5
      rowContentH = Math.max(rowContentH, contentH)
      // borders: cell overrides, falling back to the table's outside/inside
      // border definitions
      const cb = cell.borders
      const tb = table.borders
      const spec = (side: 'left' | 'right' | 'top' | 'bottom'): TableCellBorder | undefined => {
        if (cb && side in cb) return cb[side]
        const exterior =
          side === 'left'
            ? col === 0
            : side === 'right'
              ? col + span === colWidths.length
              : side === 'top'
                ? rowIndex === 0
                : rowIndex === table.rows.length - 1
        if (tb) return exterior ? tb[side] : tb[side === 'left' || side === 'right' ? 'insideV' : 'insideH']
        return undefined
      }
      entries.push({
        cellBox: {
          xPx: cellXPx,
          yPx: yRel, // replaced when the row is committed
          widthPx: twipsToPx(cellW),
          heightPx: 0,
          fill: 'fill' in cell ? cell.fill : table.fill,
          borders: {
            left: borderCss(spec('left')),
            right: borderCss(spec('right')),
            top: borderCss(spec('top')),
            bottom: borderCss(spec('bottom')),
            tl2br: borderCss(cb && 'tl2br' in cb ? cb.tl2br : tb?.tl2br),
            tr2bl: borderCss(cb && 'tr2bl' in cb ? cb.tr2bl : tb?.tr2bl),
          },
          borderSpecs: { left: spec('left'), right: spec('right'), top: spec('top'), bottom: spec('bottom'), tl2br: cb && 'tl2br' in cb ? cb.tl2br : tb?.tl2br, tr2bl: cb && 'tr2bl' in cb ? cb.tr2bl : tb?.tr2bl }
        },
        lines: cellLines,
        anchors: cellAnchors,
        contentH,
        vAlign: cell.vAlign ?? 'top',
        col,
        project
      })
    }
    // explicit row height (atLeast semantics)
    let rowH = rowContentH
    if (row.heightTwips !== undefined) {
      const hPx = twipsToPx(row.heightTwips)
      if (row.heightRule === 'exact') rowH = hPx
      else rowH = Math.max(rowH, hPx)
    }
    if (row.heightRule !== 'exact') rowH = Math.max(rowH, singleLineHeightPx(defaultRunStyle(defaults), measure))

    // stop before overflowing the available height, unless this is the first
    // content row of the chunk and the caller allows it
    const isFirstContent = counts && contentPlaced === 0
    // A repeated body-table header cannot consume the entire new page and
    // prevent its first source row from progressing. Both may overflow.
    const overflowingHeader = !counts && contentPlaced === 0 && opts.allowFirstRowOverflow
    if (!isFirstContent && !overflowingHeader && yRel + rowH > opts.maxHeightPx) break
    if (isFirstContent && !opts.allowFirstRowOverflow && yRel + rowH > opts.maxHeightPx) break

    // commit the row: vertical alignment shifts text within the final height
    const rowCells: TableCellBox[] = []

    // merge cells: an anchor owns a box that grows over its region; a region
    // that started on an earlier page is continued here as a plain box
    for (const { col, span } of positions[rowIndex]) {
      const region = regions.get(regionKey(rowIndex, col))
      if (!region) continue
      const key = regionKey(region.startRow, region.startCol)
      if (rowIndex === region.startRow) {
        const entry = entries.find((e) => e.col === col)
        if (entry) openMerges.set(key, entry.cellBox)
        continue
      }
      if (openMerges.has(key)) continue // covered by the anchor's tall box
      if (region.startRow >= minRowIndex) continue // shouldn't happen
      // opened on a previous page: draw the continuation without text
      let cellW = 0
      for (let i = col; i < col + span && i < colWidths.length; i++) cellW += colWidths[i]
      const cont: TableCellBox = {
        xPx: twipsToPx(colOffsets[col] ?? 0),
        yPx: yRel,
        widthPx: twipsToPx(cellW),
        heightPx: 0, // finalized when the region ends (or the chunk does)
        fill: region.fill,
        borders: region.borders,
        borderSpecs: region.borderSpecs
      }
      rowCells.push(cont)
      openMerges.set(key, cont)
    }

    for (const entry of entries) {
      const slack = rowH - entry.contentH
      let entryLines = entry.lines
      const anchorShift = !entry.project && slack > 0 && entry.vAlign !== 'top' ? (entry.vAlign === 'center' ? slack / 2 : slack) : 0
      if (!entry.project && slack > 0 && entry.vAlign !== 'top') {
        const shift = entry.vAlign === 'center' ? slack / 2 : slack
        entryLines = entryLines.map((l) => shiftLineY(l, shift))
      }
      const placedLines = entryLines.map((line) => shiftLineY(line, yRel))
      const placedAnchors = entry.anchors.map(anchor => ({ ...anchor, flowY: anchor.flowY + anchorShift + yRel }))
      floatingAnchors.push(...placedAnchors)
      lines.push(...placedLines)
      entry.cellBox.yPx = yRel
      entry.cellBox.heightPx = rowH
      rowCells.push(entry.cellBox)
      if (entry.project) finalDirectionLayouts.push({ box: entry.cellBox, start: lines.length - placedLines.length, count: placedLines.length, project: entry.project })
      const region = regions.get(regionKey(rowIndex, entry.col))
      if (region && region.endRow > rowIndex && entry.vAlign !== 'top' && !entry.project) {
        mergedAlignments.push({
          box: entry.cellBox,
          lines: placedLines,
          anchors: placedAnchors,
          initialHeight: rowH,
          factor: entry.vAlign === 'center' ? 0.5 : 1
        })
      }
    }
    committedRows.push({ yPx: yRel, heightPx: rowH, cells: rowCells })
    yRel += rowH
    // close merge regions whose last row this was
    for (const [key, box] of [...openMerges]) {
      const region = [...regions.values()].find((r) => regionKey(r.startRow, r.startCol) === key)
      if (region && region.endRow === rowIndex) {
        box.heightPx = yRel - box.yPx
        openMerges.delete(key)
      }
    }
    if (counts) {
      consumedRows++
      contentPlaced++
    }
  }
  // regions still open reach the bottom of this chunk (they continue on the
  // next page, where a continuation box is emitted for them)
  for (const box of openMerges.values()) {
    box.heightPx = yRel - box.yPx
  }
  // A merge grows after its anchor row is placed. Align content against the
  // final height of this page's merged box, including its inline pictures.
  for (const entry of mergedAlignments) {
    const shift = (entry.box.heightPx - entry.initialHeight) * entry.factor
    for (const anchor of entry.anchors) anchor.flowY += shift
    for (const line of entry.lines) {
      line.yPx += shift
      if (line.baselinePx !== undefined) line.baselinePx += shift
      for (const image of line.inlineImages ?? []) image.yPx += shift
      for (const seg of line.segs) if (seg.transform) seg.transform = { ...seg.transform, f: seg.transform.f + shift }
    }
  }
  // Replace from the end so changed wrap counts do not disturb earlier slots.
  for (const entry of finalDirectionLayouts.reverse()) {
    const final = entry.project(entry.box.heightPx).map(line => shiftLineY(line, entry.box.yPx))
    lines.splice(entry.start, entry.count, ...final)
  }

  return { lines, rows: committedRows, floatingAnchors, widthPx, heightPx: yRel, consumedRows }
}

function prefixSum(widths: number[]): number[] {
  const out = new Array<number>(widths.length + 1)
  out[0] = 0
  for (let i = 0; i < widths.length; i++) out[i + 1] = out[i] + widths[i]
  return out
}
