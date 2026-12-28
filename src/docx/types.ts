/**
 * DOCX document model — a flattened, renderer-friendly view of the OOXML
 * document part. Layout (line breaking, page flow) operates on this.
 */
import type { MacroInfo } from '../core/macros'
import type { DrawingContent, DrawingContentShape } from '../drawing/content'
import type { ParsedDrawingTextBody } from '../drawing/text-parse'
import type { ImageSelection, SvgCandidate, SvgVerdict } from '../core/svg'
import type { DrawingCoverageEntry } from '../drawing/coverage'
import type { TextWarp } from '../drawing/text'
import type { EmbeddedFontFace, FontDiagnostic } from '../core/fonts/types'
import type { XmlNode } from '../core/xml'

export interface DocxTextRun {
  text: string
  bold?: boolean
  italic?: boolean
  underline?: boolean
  strike?: boolean
  fontFamily?: string
  /**
   * Unresolved per-script font candidates (w:rFonts ascii/hAnsi/eastAsia/cs,
   * theme-resolved). Lets script detection prefer an inherited East Asian
   * or complex-script family over the collapsed ASCII-preferred fontFamily.
   */
  runFonts?: { ascii?: string; hAnsi?: string; eastAsia?: string; cs?: string }
  fontSizePt?: number
  color?: string
  highlight?: string
  tabWidths?: number[]
  breakBefore?: boolean
  // A manual page break (w:br w:type="page") is a form feed (PAGE_BREAK) in `text`; layout breaks the page there in
  // the body flow and drops it everywhere else.
  /** Field instruction (e.g. 'PAGE', 'NUMPAGES') resolved at paint time. */
  field?: string
  /** Explicit DrawingML / w14:noFill suppresses glyph paint while retaining logical text. */
  noFill?: boolean
  /** WordArt fill: gradient */
  textFill?: { kind: 'gradient'; stops: Array<{ position: number; color: string }>; angle: number }
  /** WordArt outline: stroked centered on glyph edge */
  textOutline?: { color: string; widthPx: number }
  /** WordArt outer shadow */
  textShadow?: { color: string; blurPx: number; offsetX: number; offsetY: number }
  /** Linear text standing in for an Office Math equation (src/docx/math-text.ts); equations are not drawn yet. */
  mathLinear?: boolean
  /** The equation this linear-text run stands for, kept so it can be drawn instead. */
  math?: DocxMath
  /** Footnote reference pointer */
  footnoteReference?: { id: number }
  /** Endnote reference pointer */
  endnoteReference?: { id: number }
  /** Footnote reference marker glyph inside note content */
  footnoteRef?: boolean
  /** Endnote reference marker glyph inside note content */
  endnoteRef?: boolean
  /** Comment reference marker pointer */
  commentReference?: { id: number }
  /** Vertical alignment (e.g. 'superscript' | 'subscript') */
  vertAlign?: 'superscript' | 'subscript'
  /**
   * OpenType settings, used only when text is shaped (`PaintOptions.shaping`). Word kerns a run only when `w:kern`
   * names a size at or below the run's (`kernFromPt`, 0 for off), and applies only the ligatures, number forms,
   * stylistic sets and contextual alternates the w14 run properties ask for.
   */
  kernFromPt?: number
  /** `w14:ligatures`: which of standard, contextual, historical and discretional ligatures apply. */
  ligatures?: { standard: boolean; contextual: boolean; historical: boolean; discretional: boolean }
  numForm?: 'lining' | 'oldStyle'
  numSpacing?: 'proportional' | 'tabular'
  /** `w14:stylisticSets`: the set numbers (1 to 20) that are on. */
  stylisticSets?: number[]
  contextualAlternates?: boolean
}

export type ParagraphAlign = 'left' | 'center' | 'right' | 'justify'

/** Positioning of a floating (wp:anchor) drawing. */
export interface DocxFloating {
  /** w:behindDoc — drawn beneath the text layer instead of over it. */
  behindDoc: boolean
  /** w:relativeHeight — z-order among floating images on a page. */
  relativeHeight: number
  /** Text wrapping mode declared on the anchor. */
  wrap: 'none' | 'square' | 'tight' | 'through' | 'topAndBottom'
  /** wrapText on wp:wrapSquare/wrapTight/wrapThrough: the sides of the picture text may use (absent: both). */
  wrapText?: 'bothSides' | 'left' | 'right' | 'largest'
  /** distT/distB/distL/distR: the space text keeps from the picture, EMU. Only the attributes the anchor declares. */
  distEmu?: { top?: number; bottom?: number; left?: number; right?: number }
  posH: { relativeFrom: string; offsetEmu: number; align?: string }
  posV: { relativeFrom: string; offsetEmu: number; align?: string }
}

export interface DocxImage {
  /** Raw encoded bytes (png/jpeg/gif/webp). */
  data: Uint8Array
  mime?: string
  /** Display size in EMU from wp:extent. */
  widthEmu: number
  heightEmu: number
  /** Vertical space reserved by wp:effectExtent, outside the image. */
  effectExtentEmu?: { top: number; bottom: number }
  /** Present for wp:anchor drawings; absent means inline (in the text flow). */
  floating?: DocxFloating
  /** Vector content stored in the package rather than an encoded picture. */
  drawing?: DocxDrawing
  /** Selected vector payload relationship, when this image carries one. */
  referenceId?: string
  /** svgBlip candidate preferred over the raster `data` when preflight allows. */
  svg?: SvgCandidate
  /** Preflight verdict when the primary `data` bytes are themselves SVG. */
  primarySvgVerdict?: SvgVerdict
  /** Explicitly false when an SVG candidate exists but no raster fallback does. */
  hasRaster?: boolean
  /** Owner-part media path hint for reliable SVG detection. */
  pathHint?: string
  /** Parse/decode selection record shared with the drawing coverage entry. */
  imageSelection?: ImageSelection
  /** Set on a picture selected as a chart's fallback: the chart's card, painted if the picture fails to decode. */
  chartFallback?: import('../xlsx/chartModel').XlsxChartModel
}

/** Compatibility aliases: Word owns its paragraph/text layout. */
export type DocxDrawingShape = DrawingContentShape<ParsedDrawingTextBody>
export type DocxDrawing = DrawingContent<DocxParagraph, ParsedDrawingTextBody>

/**
 * `math`: an equation whose linear text is empty (nothing to show as text) but which may still draw, e.g. an empty
 * `m:borderBox`. Its `run` (text '', never in `runs`) carries the equation in `run.math` and the inherited style.
 */
export type DocxInline = { kind: 'text'; run: DocxTextRun } | { kind: 'image'; image: DocxImage } | { kind: 'math'; run: DocxTextRun }

export interface DocxListMarkerFormat {
  run: Partial<DocxTextRun>
  /** Marks without a script of their own (such as a bullet) take the East Asian font (w:rFonts w:hint="eastAsia"). */
  eastAsianMarks?: true
  /** What stands between the marker and the text (w:suff); a tab when absent. */
  suffix?: 'space' | 'nothing'
  /** Which part of the marker stands at the first line's start (w:lvlJc); its left edge when absent. */
  align?: 'center' | 'right'
}

/** A paragraph's first-line indent where its list marker is not drawn: the hanging part is the marker's room, so nothing hangs without it. */
export const firstLineWithoutMarker = (para: DocxParagraph): number =>
  para.listMarkerFormat ? Math.max(0, para.indentFirstLineTwips ?? 0) : para.indentFirstLineTwips ?? 0

export interface DocxParagraph {
  /** Formatting of the paragraph mark, used for an empty line. */
  paragraphMark?: Partial<DocxTextRun>
  runs: DocxTextRun[]
  images: DocxImage[]
  /** Text and drawings in source order, when the paragraph contains drawings. */
  inline?: DocxInline[]
  align: ParagraphAlign
  /** Indents in twips. */
  indentLeftTwips?: number
  indentRightTwips?: number
  indentFirstLineTwips?: number
  /** Spacing in twips. */
  spacingBeforeTwips?: number
  spacingAfterTwips?: number
  lineSpacing?: { rule: 'auto' | 'exact' | 'atLeast'; value: number }
  outlineLevel?: number
  /** Resolved list marker (e.g. "1.", "a)", "•") from w:numPr. */
  listMarker?: string
  /** List level (0-based) from w:numPr/w:ilvl. */
  listLevel?: number
  /**
   * How the marker is set: the paragraph mark's formatting under the list level's own, never the item's text. Absent
   * where a reader gives none (ODT, RTF): the marker then takes the look of the item's first run.
   */
  listMarkerFormat?: DocxListMarkerFormat
  /** Preset WordArt warp configuration for text routed through this paragraph */
  textWarp?: TextWarp
  /** Right-to-left BiDi paragraph flag (w:bidi) */
  bidi?: boolean
  /** Drop cap paragraph formatting (w:framePr dropCap) */
  dropCap?: 'drop' | 'margin'
  /** Suppress automatic hyphenation for this paragraph (w:suppressAutoHyphens) */
  suppressAutoHyphens?: boolean
  /** w:pageBreakBefore, direct or from the paragraph's style: the paragraph starts a new page in the body flow. */
  pageBreakBefore?: boolean
  /**
   * Word's line and page rules that are on unless the paragraph or its style turns them off (so `undefined` is on):
   * `w:kinsoku` (East Asian marks that may not start or end a line), `w:overflowPunct` (a closing mark may stand past
   * the right margin), `w:autoSpaceDE` / `w:autoSpaceDN` (a gap between East Asian text and Latin letters / digits),
   * `w:widowControl` (no first or last line alone on a page).
   */
  kinsoku?: boolean
  overflowPunct?: boolean
  autoSpaceDE?: boolean
  autoSpaceDN?: boolean
  widowControl?: boolean
  /** Unsupported appearance or warp diagnostics associated with this paragraph */
  diagnostics?: Array<{ kind: 'unsupported-text-alignment' | 'unsupported-text-appearance' | 'unsupported-text-warp' | 'unsupported-math'; feature: string; message: string }>
}

export interface DocxPageMargins {
  topTwips: number
  rightTwips: number
  bottomTwips: number
  leftTwips: number
  headerTwips: number
  footerTwips: number
  gutterTwips: number
}

export interface DocxSection {
  /** This section's start relative to the previous section (default nextPage). */
  type?: 'nextPage' | 'continuous' | 'evenPage' | 'oddPage' | 'nextColumn'
  margins: DocxPageMargins
  pageSize: { widthTwips: number; heightTwips: number; orientation: 'portrait' | 'landscape' }
  paragraphs: DocxParagraph[]
  /** All flow content in document order (paragraphs and tables). */
  blocks: DocxBlock[]
  /** Header paragraphs (w:headerReference), painted on every page. */
  header?: DocxParagraph[]
  /** Footer paragraphs (w:footerReference), painted on every page. */
  footer?: DocxParagraph[]
  /** w:titlePg — the first page uses these instead. */
  /** Ordered repeated content; provided lists (even empty) override paragraph arrays. */
  headerBlocks?: DocxBlock[]
  footerBlocks?: DocxBlock[]
  firstHeaderBlocks?: DocxBlock[]
  firstFooterBlocks?: DocxBlock[]
  titlePg?: boolean
  firstHeader?: DocxParagraph[]
  firstFooter?: DocxParagraph[]
}

export interface DocxNote {
  id: number
  type?: 'normal' | 'separator' | 'continuationSeparator' | 'continuationNotice'
  paragraphs: DocxParagraph[]
  blocks: DocxBlock[]
}

export interface DocxComment {
  id: number
  author?: string
  date?: string
  initials?: string
  text: string
  paragraphs: DocxParagraph[]
}

/** The Office Math element behind a linear-text run. `node` is the `m:oMath`, or the `m:oMathPara` holding it. */
export interface DocxMath {
  node: XmlNode
  name: 'oMath' | 'oMathPara'
  /** Whether it sits in an `m:oMathPara` (display), not inline. */
  display: boolean
  /** Index among the `m:oMath` children of its `m:oMathPara` (0 when inline); matches `MathBox.equation` from layout. */
  equation: number
  /**
   * The equation's own colour, size and super/subscript (its first `w:rPr` inside `m:r` or `m:ctrlPr`), over the run's
   * when it is drawn as math. Its linear text (the run) keeps the paragraph's properties, as stage 0 showed it.
   */
  runProps?: Pick<DocxTextRun, 'color' | 'fontSizePt' | 'vertAlign'>
}

export interface DocxDocument {
  drawingCoverage?: DrawingCoverageEntry[]
  sections: DocxSection[]
  defaultFontFamily: string
  defaultFontSizePt: number
  styleDefaults: Map<string, { fontFamily?: string; fontSizePt?: number }>
  embeddedFonts?: EmbeddedFontFace[]
  fontDiagnostics?: FontDiagnostic[]
  /** The macros the file carries (a VBA project, Excel 4.0 macro sheets) and what refers to them. Absent when it carries none. They are never run. */
  macros?: MacroInfo[]
  /** Parsed footnotes from word/footnotes.xml */
  footnotes?: DocxNote[]
  /** Parsed endnotes from word/endnotes.xml */
  endnotes?: DocxNote[]
  /** Parsed comments from word/comments.xml */
  comments?: DocxComment[]
  /** Explicit comment diagnostics */
  commentDiagnostics?: Array<{ id: number; author?: string; text: string }>
  /** Document-level automatic hyphenation setting */
  autoHyphenation?: boolean
  /** settings.xml `w:compatSetting compatibilityMode` (15 = Word 2013 and later); unset when the document has none. */
  compatibilityMode?: number
  /**
   * False when settings.xml turns OpenType features off (`w:compatSetting enableOpenTypeFeatures` 0): shaped text then
   * ignores the runs' ligature, number-form, stylistic-set and contextual-alternate settings. Unset otherwise.
   */
  openTypeFeatures?: false
  /** The distance between default tab stops (w:defaultTabStop), twips; 720 when absent. */
  defaultTabStopTwips?: number
  /** False when settings.xml keeps a justified line that ends at a line break from stretching (`w:doNotExpandShiftReturn`). */
  expandLineBreaks?: false
  /** The `m:mathPr` element of word/settings.xml, read so its nodes carry namespaces (see `ommlNode`). */
  mathPr?: XmlNode
}

export type TableCellBorder = { style?: string; color?: string; widthPt?: number }

export interface DocxTableBorders {
  top?: TableCellBorder
  bottom?: TableCellBorder
  left?: TableCellBorder
  right?: TableCellBorder
  insideH?: TableCellBorder
  insideV?: TableCellBorder
  tl2br?: TableCellBorder
  tr2bl?: TableCellBorder
}

export interface DocxTableCellMargins {
  topTwips: number
  rightTwips: number
  bottomTwips: number
  leftTwips: number
}

export interface DocxTableCell {
  paragraphs: DocxParagraph[]
  /** Number of grid columns this cell spans (default 1). */
  gridSpan: number
  /** Resolved cell-specific padding, inherited field by field. */
  margins?: DocxTableCellMargins
  /** Vertical merge state: 'restart' starts a merged region, 'continue' extends it. */
  vMerge?: 'restart' | 'continue'
  /** Shading fill color (hex RGB). */
  fill?: string
  /** Borders override for this cell. */
  borders?: DocxTableBorders
  /** w:tcW (type=dxa) — used to derive column widths when tblGrid is absent. */
  widthTwips?: number
  /** w:vAlign — vertical text placement within the cell. */
  vAlign?: 'top' | 'center' | 'bottom'
  /** w:textDirection — vertical cell text flow. Absent/invalid means lrTb (ordinary horizontal). */
  textDirection?: 'lrTb' | 'tbRl' | 'btLr' | 'lrTbV' | 'tbRlV' | 'tbLrV'
}

export interface DocxTableRow {
  /** Grid columns omitted before/after a ragged row. */
  gridBefore?: number
  gridAfter?: number
  cells: DocxTableCell[]
  heightTwips?: number
  heightRule?: 'atLeast' | 'exact' | 'auto'
  /** w:trPr/w:tblHeader — repeat this row at the top of each continuation page. */
  isHeader?: boolean
}

export interface DocxTable {
  gridColsTwips: number[]
  /** No grid or cell widths: size columns from their content during layout. */
  autoWidth?: boolean
  rows: DocxTableRow[]
  fill?: string
  borders?: DocxTableBorders
  cellMargins: DocxTableCellMargins
  /** w:tblInd in twips (dxa or untyped; may be negative). */
  indentTwips?: number
}

/** A flow content block: paragraph or table, in document order. */
export type DocxBlock = { kind: 'p'; paragraph: DocxParagraph } | { kind: 'table'; table: DocxTable }

/** A manual page break (w:br w:type="page") inside a run's text. */
export const PAGE_BREAK = '\f'
