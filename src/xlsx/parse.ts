/** Parse XLSX parts into the XlsxDocument model. */
import { bindProject } from '../core/vba/access'
import { detectMacros } from '../core/macros'
import { checkWorkbook } from './vba/admission'
import { cfKeyFontStyle } from './rowFont'
import { admittedFormatCode } from './formatCodeLimit'
import type { OfficePackage } from '../core/zip'
import type { ChartDocumentContext } from '../charts/context'
import { attrs, elementNamespaceUri, getChildren, textOf, type XmlNode } from '../core/xml'
import type { XlsxCell, XlsxCellStyle, XlsxDocument, XlsxMergeRange, XlsxRow, XlsxSheet } from './types'
import type {
  CalcSettings,
  DefinedNameMetadata,
  ResolvedSemantics,
  TableMetadata,
  WorkbookSheetIdentity,
} from './formula/types'
import { parseDefinedNames } from './formula/names'
import { parseTableMetadata, isTablePartSource } from './formula/tables'
import { collectDeclaredTable, createDeclaredBudget, declaredSheetBuilder, hasDeclaredFiltering, parseDeclaredContainer, type DeclaredSheetFilters } from './view/declaredFilters'
import { parseWorksheetDrawings, placeCellPicture, type CellPictureEdges, collectXlsxImages, settleChartFallbacks } from './drawing'
import { hasXlsxCharts, loadChartModule } from './chartLoader'
import { ensureCfParser, hasConditionalFormatting } from './cfLoader'
import { frozenPaneFrom, sheetViewRightToLeft } from './frozenPane'
import { cellDisplayText, computeMetrics } from './render'
import { drawingPartContext, resolvePartTarget } from '../drawing/parts'
import { parseThemeContext, type ThemeContext } from '../drawing/style'
import { computeDocumentClockTaint, evaluateWorkbookFormulas, markSavedValuesOnly, type WorkbookEvaluationOptions } from './formula/workbook'
import { recordDocumentLoadClock } from './formula/loadClock'
import { initializeSavedSpills } from './formula/saved-spills'
import { dynamicMetadataIndices } from './metadata'
import { PYTHON_RELATIONSHIP, readPython, unsavedPythonCells, type PythonCellPicture } from './python'
import { openRichValues } from './richValues'
import { decodeXlsxString } from './strings'
import { resolveSheetColor, type SheetColorContext } from './sheetColors'
import { defaultColumnWidthPx, defaultRowPtOf, maxDigitWidthPx, sheetFormat } from './columnWidth'
import { pageMarginsFrom, pageSetupFrom } from './pageSetup'
import { MAX_COLS, MAX_ROWS, formatA1 } from './view/coordinates'
import { PackageError } from '../core/package-error'
import { parseSparklineGroups, SPARKLINE_EXTENSION_URI, SPREADSHEETML_NS, X14_SPARKLINE_NS, MAX_POINTS_PER_SHEET, MAX_SPARKLINE_GROUPS_PER_SHEET } from './sparklines/parseGroups'
import type { SparklineDiagnostic, XlsxSparklineGroup } from './sparklines/model'
import { resolveWorkbookSparklines } from './sparklines/resolve'
import { controlIds, isNoteRelationship, NOTE_PART_MAX_BYTES, noteCells, parsePivotRegion, PIVOT_PART_MAX_BYTES, recordNoteCells, type ControlPartRef } from './pivots/stub'
import { attachPivotTables, loadSheetControls } from './pivotLoader'
import { regionOption } from './region'

/** Convert "A1" / "BC23" to 0-based [row, col]. */
export function parseRef(ref: string): [number, number] {
  const m = /^([A-Z]+)(\d+)$/.exec(ref)
  if (!m) return [0, 0]
  let col = 0
  for (const ch of m[1]) col = col * 26 + (ch.charCodeAt(0) - 64)
  return [parseInt(m[2], 10) - 1, col - 1]
}

/** "A1:B3" -> 0-based inclusive range. */
export function parseMergeRange(ref: string): XlsxMergeRange {
  const [a, b] = ref.split(':')
  const [r1, c1] = parseRef(a)
  const [r2, c2] = b ? parseRef(b) : [r1, c1]
  return { minRow: Math.min(r1, r2), minCol: Math.min(c1, c2), maxRow: Math.max(r1, r2), maxCol: Math.max(c1, c2) }
}

/** Ruling S4-ROW-UNIFORM (fix round 2): the shared-string indices whose `<si>` holds rich-text runs (`<r>`). */
const RICH_SHARED_STRINGS = new WeakMap<string[], ReadonlySet<number>>()
async function sharedStrings(pkg: OfficePackage): Promise<string[]> {
  const root = await pkg.xml('xl/sharedStrings.xml')
  if (!root) return []
  const out: string[] = []
  const rich = new Set<number>()
  RICH_SHARED_STRINGS.set(out, rich)
  for (const si of getChildren(root, 'si')) {
    // A rich-text run or a phonetic run/its phoneticPr (fix round 3) may name any font.
    if (['r', 'rPh', 'phoneticPr'].some(tag => getChildren(si, tag).length > 0)) rich.add(out.length)
    // si may be plain t, or rich text runs (r/t), or phonetic — concatenate all t
    let s = ''
    const direct = si['t']
    if (direct !== undefined) {
      s += decodeXlsxString(textOf(asNode(direct)))
    }
    for (const r of getChildren(si, 'r')) {
      s += decodeXlsxString(textOf(getChildren(r, 't')[0]))
    }
    out.push(s)
  }
  return out
}

function asNode(v: unknown): XmlNode {
  if (v && typeof v === 'object') return v as XmlNode
  return { '@attrs': {}, '#text': v === null || v === undefined ? '' : String(v) }
}

interface Styles {
  colorContext: SheetColorContext
  /** Only the table-style subtrees are retained for the later lazy painter. */
  tableStyleSource?: import('./tableStyles/model').TableStyleSource
  /** The whole styleSheet, read at parse time only, for custom slicer and timeline styles (x14 extLst). */
  styleSheet?: import('./tableStyles/model').TableStyleSource
  numFmtIds: number[]
  /** Authored custom number formats (styles.xml <numFmts>), keyed by numFmtId;
   * null marks a code over MAX_FORMAT_CODE_UNITS, which displays as General. */
  numFmts: Map<number, string | null>
  fonts: Array<{ bold: boolean; italic: boolean; sizePt?: number; color?: string; name?: string; underline?: XlsxCellStyle['underline']; strike?: boolean; underlineOff?: true; strikeOff?: true }>
  fills: Array<{ rgb?: string; pattern?: string }>
  borders: Array<{ left?: string; right?: string; top?: string; bottom?: string; colors?: { left?: string; right?: string; top?: string; bottom?: string } }>
  xfs: Array<{ numFmtId: number; fontId: number; fillId: number; borderId: number; textRotation?: number; horizontal?: string; vertical?: string; wrapText?: boolean; shrinkToFit?: boolean; indent?: number }>
}

export { MAX_FORMAT_CODE_UNITS } from './formatCodeLimit'

const OFF = new Set(['0', 'false'])
const UNDERLINES = new Set(['single', 'double', 'singleAccounting', 'doubleAccounting'])
/** `<u/>` is single; `none` and unknown values are no underline. */
function fontUnderline(val: unknown): XlsxCellStyle['underline'] {
  const v = val === undefined ? 'single' : String(val)
  return UNDERLINES.has(v) ? v as XlsxCellStyle['underline'] : undefined
}

async function parseStyles(pkg: OfficePackage, themePalette?: Readonly<Record<string, string>>): Promise<Styles> {
  const root = await pkg.xml('xl/styles.xml')
  const styles: Styles = { colorContext: themePalette ? { theme: themePalette } : {}, numFmtIds: [], numFmts: new Map(), fonts: [], fills: [], borders: [], xfs: [] }
  if (!root) return styles
  // Indexed and theme colour references resolve here, once, for every path.
  const indexed = getChildren(getChildren(root, 'colors')[0], 'indexedColors')[0]
  const colorContext: SheetColorContext = {
    ...(themePalette ? { theme: themePalette } : {}),
    ...(indexed ? { indexed: getChildren(indexed, 'rgbColor').map(node => String(attrs(node).rgb ?? '')) } : {}),
  }
  styles.colorContext = colorContext
  const stylesNode = getChildren(root, 'styleSheet')[0] ?? root
  styles.styleSheet = { root: stylesNode, colors: colorContext }
  const dxfsNode = getChildren(stylesNode, 'dxfs')[0]
  const tableStylesNode = getChildren(stylesNode, 'tableStyles')[0]
  if (dxfsNode || tableStylesNode) {
    styles.tableStyleSource = {
      root: { ...(dxfsNode ? { dxfs: dxfsNode } : {}), ...(tableStylesNode ? { tableStyles: tableStylesNode } : {}) },
      colors: colorContext,
    }
  }
  const colorOf = (node: XmlNode | undefined) => node ? resolveSheetColor(attrs(node), colorContext) : undefined
  for (const numFmtsN of getChildren(root, 'numFmts')) {
    for (const nf of getChildren(numFmtsN, 'numFmt')) {
      const a = attrs(nf)
      const id = parseInt(a.numFmtId ?? '', 10)
      const code = typeof a.formatCode === 'string' ? a.formatCode : undefined
      if (Number.isFinite(id) && code !== undefined) styles.numFmts.set(id, admittedFormatCode(code))
    }
  }
  for (const f of getChildren(root, 'fonts').flatMap((n) => getChildren(n, 'font'))) {
    const font = {
      bold: f['b'] !== undefined,
      italic: f['i'] !== undefined,
      sizePt: f['sz'] !== undefined ? parseFloat(attrs(asNode(f['sz'])).val ?? '11') : undefined,
      color: colorOf(asNode(f['color'])),
      name: attrs(asNode(f['name'])).val as string | undefined,
      underline: f['u'] !== undefined ? fontUnderline(attrs(asNode(f['u'])).val) : undefined,
      strike: f['strike'] !== undefined && !OFF.has(String(attrs(asNode(f['strike'])).val)) ? true : undefined,
      // An authored `<u val="none"/>` or `<strike val="0"/>` states the decoration off: kept
      // apart from an absent element so an own font can clear a table/pivot style's decoration.
      ...(f['u'] !== undefined && fontUnderline(attrs(asNode(f['u'])).val) === undefined ? { underlineOff: true as const } : {}),
      ...(f['strike'] !== undefined && OFF.has(String(attrs(asNode(f['strike'])).val)) ? { strikeOff: true as const } : {}),
    }
    styles.fonts.push(font)
  }
  for (const fillsN of getChildren(root, 'fills')) {
    for (const fill of getChildren(fillsN, 'fill')) {
      const pattern = getChildren(fill, 'patternFill')[0]
      const fg = pattern ? getChildren(pattern, 'fgColor')[0] : undefined
      styles.fills.push({ rgb: colorOf(fg), pattern: attrs(asNode(pattern)).patternType as string | undefined })
    }
  }
  for (const bordersN of getChildren(root, 'borders')) {
    for (const border of getChildren(bordersN, 'border')) {
      const side = (n: string) => {
        const node = getChildren(border, n)[0]
        return node ? (attrs(node).style as string | undefined) : undefined
      }
      // Side colours (auto and system indexed 64 keep the black default).
      const colors: Record<string, string> = {}
      for (const n of ['left', 'right', 'top', 'bottom']) {
        const node = getChildren(border, n)[0]
        const rgb = node && side(n) ? colorOf(getChildren(node, 'color')[0]) : undefined
        if (rgb) colors[n] = rgb
      }
      styles.borders.push({ left: side('left'), right: side('right'), top: side('top'), bottom: side('bottom'), ...(Object.keys(colors).length ? { colors } : {}) })
    }
  }
  for (const cellXfsN of getChildren(root, 'cellXfs')) {
    for (const xf of getChildren(cellXfsN, 'xf')) {
      const a = attrs(xf)
      const rotation = Number(attrs(getChildren(xf, 'alignment')[0]).textRotation)
      const textRotation = Number.isInteger(rotation) && (rotation === 255 || (rotation >= 1 && rotation <= 180)) ? rotation : undefined
      const align = attrs(getChildren(xf, 'alignment')[0])
      const horizontal = typeof align.horizontal === 'string' && align.horizontal !== '' ? align.horizontal : undefined
      const vertical = typeof align.vertical === 'string' && align.vertical !== '' ? align.vertical : undefined
      const wrapText = align.wrapText === '1' || align.wrapText === 'true' ? true : align.wrapText === '0' || align.wrapText === 'false' ? false : undefined
      const shrinkToFit = align.shrinkToFit === '1' || align.shrinkToFit === 'true' ? true : align.shrinkToFit === '0' || align.shrinkToFit === 'false' ? false : undefined
      const indent = Number(align.indent)
      styles.xfs.push({
        numFmtId: parseInt(a.numFmtId ?? '0', 10),
        fontId: parseInt(a.fontId ?? '0', 10),
        fillId: parseInt(a.fillId ?? '0', 10),
        borderId: parseInt(a.borderId ?? '0', 10),
        textRotation,
        horizontal,
        vertical,
        wrapText,
        shrinkToFit,
        ...(Number.isInteger(indent) && indent > 0 && indent <= 250 ? { indent } : {}),
      })
    }
  }
  return styles
}

export interface ParseXlsxOptions {
  /** Load-time evaluator resource caps (large-source admission, design note §4.3), and the load-time clock and zone a
   * validation run pins (the evaluator already honoured both at runtime; no production caller passes them). Unset =
   * today's behaviour. */
  evaluation?: Pick<WorkbookEvaluationOptions, 'maxArrayCells' | 'maxArraySide' | 'maxMaterializedCells' | 'timeZone' | 'now'>
  /** 'cached' shows saved values only: no load-time evaluation, so a formula
   * without a cached value stays unavailable (hasCachedValue false). Default 'engine'. */
  valuePolicy?: 'engine' | 'cached'
  /** The document's chart context (F0); unset, the lazy chart chunk creates one per parse. */
  chartContext?: ChartDocumentContext
  /** Cells with the same xf share one `style`/`borders` object; the caller must not mutate them. Default: each cell its own. */
  shareCellStyles?: boolean
  /**
   * The region of the workbook's contents, as a BCP 47 tag: what Excel would take from the computer's regional
   * settings (built-in dates, separators, currency, text-date order). One of en-US (default), en-GB, zh-TW, zh-CN,
   * zh-HK, ja-JP, ko-KR, de-DE, es-ES, or a tag near one of them; any other tag is en-US.
   */
  region?: string
}

/** The workbook default (Normal style, font 0) maximum digit width. */
export function workbookDigitWidth(styles: Styles): number {
  const font = styles.fonts[0]
  return font ? maxDigitWidthPx(font.name, font.sizePt) : 7
}

/** One cellXfs entry resolved to the cell style (fonts/fills/borders/numFmt):
 * the single resolution both the object parser and the paged import use. */
export function resolveXfStyle(styles: Styles, xf: Styles['xfs'][number]): XlsxCellStyle {
  const font = styles.fonts[xf.fontId]
  const fill = styles.fills[xf.fillId]
  const border = styles.borders[xf.borderId]
  const code = styles.numFmts.get(xf.numFmtId)
  return {
    // An overlong authored code (null) is General, even over a built-in id.
    numFmtId: code === null ? 0 : xf.numFmtId,
    formatCode: code ?? undefined,
    bold: font?.bold,
    italic: font?.italic,
    fontSizePt: font?.sizePt,
    color: font?.color,
    fillColor: fill?.pattern === 'solid' ? fill.rgb : undefined,
    borders: border ? { left: border.left, right: border.right, top: border.top, bottom: border.bottom } : undefined,
    ...(border?.colors ? { borderColors: { ...border.colors } } : {}),
    textRotation: xf.textRotation,
    horizontal: xf.horizontal,
    vertical: xf.vertical,
    wrapText: xf.wrapText,
    ...(xf.shrinkToFit !== undefined ? { shrinkToFit: xf.shrinkToFit } : {}),
    ...(font?.underline ? { underline: font.underline } : {}),
    ...(font?.strike ? { strike: true } : {}),
    ...(font?.name ? { fontName: font.name } : {}),
    ...(xf.indent ? { indent: xf.indent } : {}),
    ...(xf.fontId !== 0 ? { ownFont: true as const } : {}),
    ...(xf.fontId !== 0 && (font?.underlineOff || font?.strikeOff) ? { fontCleared: { ...(font.underlineOff ? { underline: true as const } : {}), ...(font.strikeOff ? { strike: true as const } : {}) } } : {}),
  }
}

export async function parseXlsx(pkg: OfficePackage, options: ParseXlsxOptions = {}): Promise<XlsxDocument> {
  const workbook = await pkg.xml('xl/workbook.xml')
  if (!workbook) throw new Error('xl/workbook.xml missing — not a valid xlsx?')
  const rels = await pkg.xml('xl/_rels/workbook.xml.rels')
  const relMap = new Map<string, string>()
  const relTypes = new Map<string, string>()
  let themePath: string | undefined
  // Actual calcChain provenance: detected from the workbook relationship
  // inventory only (never inferred from a producer or a missing part).
  let calcChainPresent = false
  let metadataPath: string | undefined
  let pythonPath: string | undefined
  if (rels) {
    for (const rel of getChildren(rels, 'Relationship')) {
      const a = attrs(rel)
      if (a.Id && a.Target && a.TargetMode !== 'External') relMap.set(a.Id, a.Target as string)
      if (a.Id && a.Type) relTypes.set(a.Id, a.Type as string)
      if (a.Type?.endsWith('/theme') && a.TargetMode !== 'External' && a.Target) themePath = resolvePartTarget('xl/workbook.xml', a.Target)
      if (a.Type?.endsWith('/calcChain') && a.TargetMode !== 'External' && a.Target) calcChainPresent = true
      if (a.Type === 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/sheetMetadata' && a.TargetMode !== 'External' && a.Target) metadataPath = resolvePartTarget('xl/workbook.xml',a.Target)
      if (a.Type === PYTHON_RELATIONSHIP && a.TargetMode !== 'External' && a.Target) pythonPath = resolvePartTarget('xl/workbook.xml', a.Target)
    }
  }
  const strings = await sharedStrings(pkg)
  let dynamicIndices:ReadonlySet<number> = new Set()
  if(metadataPath){
    try { const text=await pkg.text(metadataPath);if(text)dynamicIndices=dynamicMetadataIndices(text) }
    catch { /* Unverified optional metadata never upgrades a fixed array. */ }
  }
  drawingPartContext(pkg).chart = options.chartContext
  let theme: ThemeContext = parseThemeContext()
  let themeParsed = false
  if (themePath) {
    try { theme = parseThemeContext(await pkg.xmlOrdered(themePath)); themeParsed = true }
    catch { /* optional theme cannot invalidate usable cells */ }
  }
  const styles = await parseStyles(pkg, themeParsed ? theme.palette : undefined)

  // shareCellStyles: one style object per xf, shared by every cell of every sheet that names it.
  const cellStyles: Array<XlsxCellStyle | undefined> | undefined = options.shareCellStyles ? [] : undefined

  const sheets: XlsxSheet[] = []
  const workbookSheets: WorkbookSheetIdentity[] = []
  const sheetPartPaths: string[] = []
  const sheetsNode = getChildren(workbook, 'sheets')[0]
  let workbookIndex = 0
  for (const sheetNode of getChildren(sheetsNode, 'sheet')) {
    const a = attrs(sheetNode)
    const name = (a.name as string) ?? 'Sheet'
    const sheetId = typeof a.sheetId === 'string' && a.sheetId !== '' ? a.sheetId : String(workbookIndex + 1)
    const relId = (a['r:id'] ?? a.id ?? '') as string
    const target = relMap.get(relId) ?? ''
    const relType = relTypes.get(relId) ?? ''
    const kind = relType.endsWith('/worksheet') ? 'worksheet' : relType !== '' ? 'other' : 'worksheet'
    const path = target.startsWith('/') ? target.slice(1) : `xl/${target.replace(/^\.\.\//, '')}`
    // An Excel 4.0 macro sheet is a grid of macro formulas. It is never read as a worksheet, so its
    // formulas reach neither the cell model nor the evaluator: the tab stays, empty, and says why.
    const sheet: XlsxSheet = /\/xl(?:Intl)?Macrosheet$/.test(relType)
      ? { name, sourcePartPath: path, sheetId, workbookIndex, kind, rows: [], cols: [], merges: [], mergeRanges: [], diagnostics: [{ kind: 'unsupported', feature: 'macro-sheet', message: 'Excel 4.0 macro sheet: its contents are not shown and its macros are never run' }] }
      : await parseSheet(pkg, path, name, strings, styles, theme, sheetId, workbookIndex, kind, dynamicIndices, cellStyles, workbookDigitWidth(styles))
    sheets.push(sheet)
    sheetPartPaths.push(path)
    workbookSheets.push({ sheetId, workbookIndex, name, kind })
    workbookIndex++
  }
  // Charts without cached values (openpyxl) read their series from the cells.
  const drawingCoverage = sheets.flatMap((sheet, unit) => {
    const entries = (sheet.drawingCoverage ?? []).map(entry => ({ ...entry, unit }))
    const metrics = sheet.drawings?.length ? computeMetrics(sheet) : undefined
    const requested = metrics?.requestedDrawingBounds, retained = metrics?.retainedDrawingBounds
    if (requested && retained && (requested.right > retained.right || requested.bottom > retained.bottom)) entries.push({
      partPath: sheet.sourcePartPath ?? 'xl/worksheets/unknown.xml', treePath: sheet.name, element: 'viewport', feature: 'viewport',
      status: 'unsupported' as const, selectedRepresentation: 'none' as const, representation: 'native' as const, reason: 'drawing viewport limit', scope: 'diagnostic' as const, unit,
      limit: requested.right > 16384 || requested.bottom > 16384 ? 16384 : 16777216,
      requestedExtent: { width: requested.right, height: requested.bottom }, retainedExtent: { width: retained.right, height: retained.bottom },
    })
    return entries
  })
  const workbookPrNode = getChildren(workbook, 'workbookPr')[0]
  const workbookPrAttrs = workbookPrNode ? attrs(workbookPrNode) : {}
  const dateSystem = workbookPrAttrs.date1904 === '1' || workbookPrAttrs.date1904 === 'true' ? '1904' : '1900'

  const calcPrNode = getChildren(workbook, 'calcPr')[0]
  const calcPrAttrs = calcPrNode ? attrs(calcPrNode) : {}
  const calcModeRaw = calcPrAttrs.calcMode
  const calcMode = calcModeRaw === 'manual' || calcModeRaw === 'autoNoTable' ? calcModeRaw : 'auto'
  const fullCalcOnLoad = calcPrAttrs.fullCalcOnLoad === '1' || calcPrAttrs.fullCalcOnLoad === 'true'
  const iterate = calcPrAttrs.iterate === '1' || calcPrAttrs.iterate === 'true'
  const iterateCountRaw = parseInt(calcPrAttrs.iterateCount ?? '', 10)
  const iterateCount = Number.isFinite(iterateCountRaw) && iterateCountRaw >= 0 ? iterateCountRaw : 100
  const iterateDeltaRaw = parseFloat(calcPrAttrs.iterateDelta ?? '')
  const iterateDelta = Number.isFinite(iterateDeltaRaw) && iterateDeltaRaw >= 0 ? iterateDeltaRaw : 0.001
  const calc: CalcSettings = { calcMode, fullCalcOnLoad, iterate, iterateCount, iterateDelta }

  const definedNames: DefinedNameMetadata[] = parseDefinedNames(workbook)

  // Tables resolve exclusively through each worksheet's tableParts and that
  // worksheet's own relationship part — never through workbook rels.
  // Tables resolve exclusively through each worksheet's tableParts and that
  // worksheet's own internal table-typed relationships — never through
  // workbook rels, external targets, or untyped table-like content. A declared
  // tablePart that cannot be fully resolved leaves the inventory unavailable
  // (tables undefined), distinct from a complete known-empty registry ([]).
  // Usable scalar cells are always preserved.
  const resolvedTables: TableMetadata[] = []
  let declaredTableParts = 0
  let tableInventoryComplete = true
  const declaredFilters: DeclaredSheetFilters[] = []
  // One retained-size budget for the whole document's declarations.
  const declaredBudget = createDeclaredBudget()
  const tableSourceChecks = new Map<string, boolean>()
  for (let i = 0; i < sheets.length; i++) {
    const sheetPath = sheetPartPaths[i]
    const identity = workbookSheets[i]
    if (!sheetPath || !identity) continue
    const sheetEntry: DeclaredSheetFilters = {
      sheetId: identity.sheetId, name: identity.name, workbookIndex: identity.workbookIndex, partPath: sheetPath, tableAutoFilters: [],
    }
    const sheetDeclared = declaredSheetBuilder(sheetEntry, declaredBudget)
    try {
      const wsRoot = await pkg.xml(sheetPath)
      // A referenced worksheet that cannot be inspected has unknown table
      // inventory — unless it is a non-worksheet part, which never declares
      // tableParts. The readable no-tableParts worksheet below stays [].
      if (!wsRoot) {
        if (identity.kind === 'worksheet') { tableInventoryComplete = false; sheets[i]!.tablesUnknown = true }
        continue
      }
      const wsData = getChildren(wsRoot, 'worksheet')[0] ?? wsRoot
      // S8.3: declared worksheet filter/sort state is diagnostics only. The
      // worksheet XML is already in hand; stored order and hidden rows below
      // are never touched by this. sortState is valid both as a direct child
      // and nested inside <autoFilter>; direct wins with a duplicate flag.
      const worksheetDeclared = parseDeclaredContainer(wsData, declaredBudget)
      if (worksheetDeclared.autoFilter) sheetEntry.worksheetAutoFilter = worksheetDeclared.autoFilter
      if (worksheetDeclared.sortState) sheetEntry.worksheetSortState = worksheetDeclared.sortState
      // Every tablePart element is a declaration (CT_TablePart requires
      // r:id): one without a resolvable id is unavailable inventory, never
      // evidence of zero declarations.
      const tablePartDecls: Array<string | undefined> = []
      for (const parts of getChildren(wsData, 'tableParts')) {
        for (const part of getChildren(parts, 'tablePart')) {
          const rid = attrs(part).id
          tablePartDecls.push(typeof rid === 'string' && rid !== '' ? rid : undefined)
        }
      }
      const slash = sheetPath.lastIndexOf('/')
      const wsRelsPath = `${slash < 0 ? '' : `${sheetPath.slice(0, slash)}/`}_rels/${slash < 0 ? sheetPath : sheetPath.slice(slash + 1)}.rels`
      let wsRels: XmlNode | undefined
      let wsRelsUnreadable = false
      try { wsRels = await pkg.xml(wsRelsPath) } catch { wsRelsUnreadable = true }
      const wsRelTargets = new Map<string, { target: string; type: string }>()
      if (wsRels) {
        for (const rel of getChildren(wsRels, 'Relationship')) {
          const ra = attrs(rel)
          if (ra.Id && ra.Target && ra.TargetMode !== 'External') {
            wsRelTargets.set(ra.Id, { target: ra.Target as string, type: (ra.Type ?? '') as string })
          }
        }
      }
      const controls = controlIds(wsRoot)
      const sheet = sheets[i]!
      if (wsRelsUnreadable) {
        (sheet.diagnostics ??= []).push({
          kind: 'unsupported', feature: 'pivot-control-refs-unreadable',
          message: `Worksheet relationships could not be read from ${wsRelsPath}`,
        })
      }
      const resolveControls = (ids: string[], suffix: string): ControlPartRef[] | undefined => {
        const refs = ids.flatMap(id => {
          const rel = wsRelTargets.get(id)
          if (!rel || !rel.type.endsWith(suffix)) return []
          return [{ partPath: resolvePartTarget(sheetPath, rel.target) }]
        })
        return refs.length ? refs : undefined
      }
      sheet.slicerRefs = resolveControls(controls.slicerIds, '/slicer')
      sheet.timelineRefs = resolveControls(controls.timelineIds, '/timeline')
      for (const rel of wsRelTargets.values()) {
        if (!rel.type.endsWith('/pivotTable')) continue
        const partPath = resolvePartTarget(sheetPath, rel.target)
        try {
          const parsed = parsePivotRegion(await pkg.prefixText(partPath, PIVOT_PART_MAX_BYTES), partPath)
          if (parsed.region) (sheet.pivotRegions ??= []).push(parsed.region)
          else if (parsed.unreadable) (sheet.diagnostics ??= []).push({ kind: 'unsupported', feature: 'pivot-location-unreadable', message: `Pivot location could not be read from ${partPath}` })
        } catch {
          (sheet.diagnostics ??= []).push({ kind: 'unsupported', feature: 'pivot-location-unreadable', message: `Pivot location could not be read from ${partPath}` })
        }
      }
      // Ruling S3-AC: a pivot sheet's noted cells count as occupied when the pivot grows (unreadable: all of them).
      if (sheet.pivotRegions?.length) for (const rel of wsRelTargets.values()) {
        if (!isNoteRelationship(rel.type)) continue
        let cells: number[] | undefined
        try { cells = noteCells(await pkg.prefixText(resolvePartTarget(sheetPath, rel.target), NOTE_PART_MAX_BYTES)) } catch { cells = undefined }
        recordNoteCells(sheet, cells)
      }
      if (tablePartDecls.length === 0) {
        if (hasDeclaredFiltering(sheetEntry)) declaredFilters.push(sheetEntry)
        continue
      }
      declaredTableParts += tablePartDecls.length
      if (wsRelsUnreadable) { tableInventoryComplete = false; sheets[i]!.tablesUnknown = true }
      for (const rid of tablePartDecls) {
        // A declaration without a required relationship id cannot resolve.
        if (rid === undefined) {
          { tableInventoryComplete = false; sheets[i]!.tablesUnknown = true }
          continue
        }
        const rel = wsRelTargets.get(rid)
        // Only an internal recognized table relationship establishes table
        // ownership: missing rels, unresolved r:ids, external targets and
        // wrong relationship types all leave the inventory unavailable.
        if (!rel || !rel.type.endsWith('/table')) {
          { tableInventoryComplete = false; sheets[i]!.tablesUnknown = true }
          continue
        }
        const partPath = resolvePartTarget(sheetPath, rel.target)
        try {
          // The root-QName check depends only on the part's bytes, so repeated
          // references to one part reuse it instead of re-parsing the text.
          let sourceOk = tableSourceChecks.get(partPath)
          if (sourceOk === undefined) {
            sourceOk = isTablePartSource(await pkg.text(partPath))
            tableSourceChecks.set(partPath, sourceOk)
          }
          if (!sourceOk) {
            { tableInventoryComplete = false; sheets[i]!.tablesUnknown = true }
            continue
          }
          const tableRoot = await pkg.xml(partPath)
          const tableNode = getChildren(tableRoot, 'table')[0] ?? tableRoot
          // S8.3 diagnostics: declared table filter/sort state, parsed
          // independently of metadata validity and attributed by part path
          // (repeated references to one part are diagnosed once).
          if (tableNode) collectDeclaredTable(sheetDeclared, tableNode, partPath)
          const meta = parseTableMetadata(tableNode, identity.sheetId, partPath)
          if (!meta) {
            { tableInventoryComplete = false; sheets[i]!.tablesUnknown = true }
            continue
          }
          resolvedTables.push(meta)
          ;(sheet.tables ??= []).push(meta)
        } catch {
          // An unreadable table part leaves the inventory unavailable;
          // usable cells are preserved below.
          { tableInventoryComplete = false; sheets[i]!.tablesUnknown = true }
        }
      }
      if (hasDeclaredFiltering(sheetEntry)) declaredFilters.push(sheetEntry)
    } catch {
      // Worksheet-level discovery failure with declared parts is unavailable,
      // never a false complete registry. Worksheet declarations already read
      // survive independently of the table failure.
      { tableInventoryComplete = false; sheets[i]!.tablesUnknown = true }
      if (hasDeclaredFiltering(sheetEntry)) declaredFilters.push(sheetEntry)
    }
  }
  // Completeness first: any failed discovery keeps the inventory
  // unavailable even when zero declarations were observed. Only a fully
  // inspected workbook with no tableParts declarations is complete [].
  // Resident pivot definitions load here, from the lazy pivots chunk (Ruling AD).
  await attachPivotTables(pkg, sheets)
  const tables: TableMetadata[] | undefined = !tableInventoryComplete
    ? undefined
    : declaredTableParts === 0
      ? []
      : resolvedTables

  // No verified workbook Unicode metadata exists in this inventory; producer
  // text never proves compatibility. Parsed workbooks resolve to the
  // workbook-default compatibility (version 1).
  let timeZone = 'UTC'
  try {
    const resolved = Intl.DateTimeFormat().resolvedOptions().timeZone
    if (typeof resolved === 'string' && resolved !== '') timeZone = resolved
  } catch { /* keep UTC fallback */ }
  const semantics: ResolvedSemantics = {
    dateSystem: dateSystem as '1900' | '1904',
    unicode: { version: 1, source: 'workbook-default' },
    locale: regionOption(options.region),
    timeZone,
    epochNowMs: Date.now(),
  }
  // Propagate the resolved semantics to every parsed sheet so the renderer can
  // decode serials with the SAME date system the evaluator used, without
  // callers injecting it manually (paint.ts keeps calling renderSheet(sheet,…)).
  for (const sheet of sheets) sheet.semantics = semantics

  const doc: XlsxDocument = {
    sheets,
    images: collectXlsxImages(sheets),
    drawingCoverage,
    workbookSheets,
    definedNames,
    tables,
    calc,
    calcChainPresent,
    semantics,
    cellStyles: styles.xfs.map(xf => resolveXfStyle(styles, xf)),
    ...(declaredFilters.length > 0 ? { declaredFilters } : {}),
  }
  for (const sheet of sheets) {
    if ((sheet.tables?.some(table => Boolean(table.styleInfo?.name)) || sheet.pivotTables?.length || sheet.conditionalFormatting !== undefined) && styles.tableStyleSource) sheet.tableStyleSource = styles.tableStyleSource
  }
  initializeSavedSpills(doc)
  // The across-midnight follow-up (brief cf-midnight): one clock sample for the load, read through the same seam a
  // validation run pins, shared by the load-time evaluation and the recorded load clock (`formula/loadClock.ts`).
  const loadNow = options.evaluation?.now ?? Date.now
  const loadEpochMs = loadNow()
  const unsavedPython = unsavedPythonCells(sheets)
  if (options.valuePolicy === 'cached') markSavedValuesOnly(doc)
  else evaluateWorkbookFormulas(doc, { fullCalcOnLoad, ...options.evaluation, now: () => loadEpochMs })
  recordDocumentLoadClock(doc, { epochMs: loadEpochMs, timeZone: options.evaluation?.timeZone ?? doc.semantics?.timeZone ?? timeZone, dateSystem: doc.semantics?.dateSystem ?? semantics.dateSystem, taint: computeDocumentClockTaint(doc) })
  // Labels are formatted with the chart's output cap (no builder grows past it).
  const CHART_LABEL_OUTPUT = 256
  // Charts without cached values (openpyxl) read their series from the cells
  // once values and the date system are final: formatted category text,
  // workbook defined names, and the document's value policy.
  if (sheets.some(sheet => hasXlsxCharts(sheet.drawings))) {
    // Under the cached policy an uncached formula has no value (view/values isValueUnavailable).
    const cached = options.valuePolicy === 'cached'
    try {
      // The fill's new storage is admitted to the document's chart workspace (the one its parsed models are
      // owned by) before it is built, and stays charged for the models' lifetime (D0).
      (await loadChartModule()).fillWorkbookCharts(sheets, { workspace: drawingPartContext(pkg).chart?.workspace, names: definedNames, text: (sheet, cell, allocation) => cellDisplayText(sheet, cell as XlsxCell, { maxOutput: CHART_LABEL_OUTPUT, allocate: bytes => allocation?.allocate(bytes), release: bytes => allocation?.release(bytes), retain: (targets, bytes, commit, kind) => allocation?.retain ? allocation.retain(targets, bytes, commit, kind) : commit() }), available: cell => !(cached && ((cell as XlsxCell).formula !== undefined || (cell as XlsxCell).sharedFormula !== undefined) && (cell as XlsxCell).hasCachedValue !== true) })
    } catch { /* charts keep their placeholder state; the workbook stays usable */ }
    // A chart Choice refused once its data was read gives way to its fallback (spec 6.3), coverage included.
    let replaced = false
    for (const [unit, sheet] of sheets.entries()) if (await settleChartFallbacks(sheet, doc.drawingCoverage, unit)) replaced = true
    // A selected fallback's pictures join the document's media (each picture paints through its index).
    if (replaced) doc.images = collectXlsxImages(sheets)
  }
  // Sparkline points are read from the final cell values (same policy as the grid and the chart fill above).
  resolveWorkbookSparklines(sheets, { cached: options.valuePolicy === 'cached' })
  // Python cells are reported, never run: each keeps the result the file saved.
  const workbookRelTypes = new Map<string, string>()
  for (const [id, type] of relTypes) { const target = relMap.get(id); if (target !== undefined) workbookRelTypes.set(type, resolvePartTarget('xl/workbook.xml', target)) }
  // The rich values are opened by a module-level function: a closure here would pin `pkg` in this scope's context.
  const cellPictures: PythonCellPicture[] = []
  const python = await readPython(pkg, pythonPath, sheets, unsavedPython, openRichValues, metadataPath, workbookRelTypes, cellPictures)
  if (python) {
    doc.python = python
    // A plot saved as a picture inside its cell is drawn there, like any worksheet picture.
    let placed = false
    const edges: CellPictureEdges = new Map()
    for (const picture of cellPictures) {
      if (placeCellPicture(picture.sheet, picture.cell.row, picture.cell.col, picture.cell.ref, picture, edges)) placed = true
      // A picture that could not be placed leaves the cell with what the file saved under it, not with nothing.
      else Object.assign(picture.cell, picture.fallback)
    }
    // The pictures are indexed for decoding once more, now that these are among them.
    if (placed) doc.images = collectXlsxImages(sheets)
  }
  const macros = await detectMacros(pkg, 'xlsx')
  if (macros) {
    doc.macros = macros
    bindProject(doc, macros, pkg)
    await checkWorkbook(doc, pkg, workbook)
  }
  return doc
}

async function parseSheet(
  pkg: OfficePackage,
  path: string,
  name: string,
  strings: string[],
  styles: Styles,
  theme: ThemeContext,
  sheetId: string,
  workbookIndex: number,
  kind: 'worksheet' | 'other',
  dynamicIndices:ReadonlySet<number>,
  cellStyles: Array<XlsxCellStyle | undefined> | undefined,
  digitWidth = 7,
): Promise<XlsxSheet> {
  const root = await pkg.xml(path)
  const sheet: XlsxSheet = { name, sourcePartPath: path, sheetId, workbookIndex, kind, rows: [], cols: [], merges: [], mergeRanges: [] }
  if (!root) return sheet
  const data = getChildren(root, 'worksheet')[0] ?? root
  const sheetMainNs = elementNamespaceUri(data)
  const sparklineDiagnostics: SparklineDiagnostic[] = []
  const sparklineGroups: XlsxSparklineGroup[] = []
  for (const extList of getChildren(data, 'extLst')) {
    if (sheetMainNs !== SPREADSHEETML_NS || elementNamespaceUri(extList) !== sheetMainNs) continue
    for (const ext of getChildren(extList, 'ext')) {
      if (elementNamespaceUri(ext) !== sheetMainNs || attrs(ext).uri !== SPARKLINE_EXTENSION_URI) continue
      for (const groupsNode of getChildren(ext, 'sparklineGroups')) {
        if (elementNamespaceUri(groupsNode) === X14_SPARKLINE_NS) sparklineGroups.push(...parseSparklineGroups(groupsNode, styles.colorContext, sparklineDiagnostics))
      }
    }
  }
  if (sparklineGroups.length > MAX_SPARKLINE_GROUPS_PER_SHEET) {
    sparklineGroups.length = MAX_SPARKLINE_GROUPS_PER_SHEET
    sparklineDiagnostics.push({ kind: 'unsupported', feature: 'sparkline-group-limit', message: `Worksheet exceeds ${MAX_SPARKLINE_GROUPS_PER_SHEET} sparkline groups` })
  }
  let sparklinePoints = 0
  for (const group of sparklineGroups) for (const sparkline of group.sparklines) {
    if (!sparkline.data) continue
    const points = (sparkline.data.r1 - sparkline.data.r0 + 1) * (sparkline.data.c1 - sparkline.data.c0 + 1)
    if (sparklinePoints + points > MAX_POINTS_PER_SHEET) {
      sparkline.data = undefined
      sparklineDiagnostics.push({ kind: 'unsupported', feature: 'sparkline-sheet-point-limit', message: `Worksheet exceeds ${MAX_POINTS_PER_SHEET} sparkline source points` })
    } else sparklinePoints += points
  }
  if (sparklineGroups.length) sheet.sparklineGroups = sparklineGroups
  if (sparklineDiagnostics.length) {
    for (const diagnostic of sparklineDiagnostics) {
      if (!sheet.diagnostics?.some(item => item.feature === diagnostic.feature && item.message === diagnostic.message)) (sheet.diagnostics ??= []).push(diagnostic)
    }
  }
  // Conditional formatting: the lexical presence check costs no import, account
  // or cache on CF-free sheets. The lazy chunk parses, admits and attaches.
  // The first sheet view carries the frozen panes and the reading order that `context` data bars follow.
  const firstView = getChildren(getChildren(data, 'sheetViews')[0], 'sheetView')[0]
  if (hasConditionalFormatting(data)) {
    const rtl = sheetViewRightToLeft(firstView ? attrs(firstView).rightToLeft as string | undefined : undefined)
    try {
      const cf = await ensureCfParser(true)
      if (cf) {
        const dxfsNode = styles.styleSheet ? getChildren(styles.styleSheet.root, 'dxfs')[0] : undefined
        const lease = cf.parseCfSheet(
          data,
          { colors: styles.colorContext, dxfNodes: dxfsNode ? getChildren(dxfsNode, 'dxf') : [] },
          cf.cfMemoryFor(styles),
          { sheetId, partPath: path, ...(rtl !== undefined ? { sheetRightToLeft: rtl } : {}) },
        )
        cf.attachCfSheetRules(sheet, lease)
        for (const diagnostic of lease.value.diagnostics) {
          if ((sheet.diagnostics?.length ?? 0) >= 64) break
          if (!sheet.diagnostics?.some(item => item.feature === diagnostic.feature && item.message === diagnostic.message)) {
            (sheet.diagnostics ??= []).push(diagnostic)
          }
        }
      }
    } catch {
      // No partial attachment above: cells paint with their stored formatting.
      if ((sheet.diagnostics?.length ?? 0) < 64) {
        (sheet.diagnostics ??= []).push({ kind: 'unsupported', feature: 'cf-parser-unavailable', message: 'Conditional formatting could not be parsed; cells paint with their stored formatting' })
      }
    }
  }
  // Excel's column pixel model; set before drawings are placed against the grid.
  const format = sheetFormat(attrs(getChildren(data, 'sheetFormatPr')[0]))
  const columns = { maxDigitWidthPx: digitWidth, defaultWidthPx: defaultColumnWidthPx(format, digitWidth) }
  // Ruling S4-DEFAULT-ROW: the authored height of rows without `ht`, for the icon frame only.
  const defaultRowPt = defaultRowPtOf(format)
  if (defaultRowPt !== undefined) sheet.defaultRowHeightPt = defaultRowPt
  if (columns.maxDigitWidthPx !== 7 || columns.defaultWidthPx !== 64) sheet.columnMetrics = columns
  // Ruling S4-ROW-UNIFORM (fix round 2): empty cells take xf 0 (the Normal style's font).
  { const xf0 = styles.xfs[0]; if (!xf0 || !cfKeyFontStyle(resolveXfStyle(styles, xf0))) sheet.rowFontsBlocked = true }
  const colsNode = getChildren(data, 'cols')[0]
  if (colsNode) {
    for (const col of getChildren(colsNode, 'col')) {
      const a = attrs(col)
      sheet.cols.push({
        min: parseInt(a.min ?? '1', 10) - 1,
        max: parseInt(a.max ?? '1', 10) - 1,
        widthChars: a.width !== undefined ? parseFloat(a.width as string) : undefined,
        hidden: a.hidden === '1' || a.hidden === 'true',
      })
      // Ruling S4-ROW-UNIFORM (fix round 2): a column style other than Calibri 11 regular (or an unknown one) reaches
      // every row's empty cells in that column.
      if (a.style !== undefined) {
        const xf = styles.xfs[parseInt(a.style as string, 10)]
        if (!xf || !cfKeyFontStyle(resolveXfStyle(styles, xf))) sheet.rowFontsBlocked = true
      }
    }
  }
  const mergeCells = getChildren(data, 'mergeCells')[0]
  if (mergeCells) {
    for (const mc of getChildren(mergeCells, 'mergeCell')) {
      const ref = attrs(mc).ref as string
      if (ref) sheet.merges.push(ref)
    }
    sheet.mergeRanges = sheet.merges.map(parseMergeRange)
  }
  const pane = getChildren(firstView, 'pane')[0]
  const frozen = pane ? frozenPaneFrom(attrs(pane) as Record<string, string | undefined>) : undefined
  if (frozen) sheet.frozen = frozen
  const setupPr = getChildren(getChildren(data, 'sheetPr')[0], 'pageSetUpPr')[0]
  const setupNode = getChildren(data, 'pageSetup')[0]
  if (setupNode || setupPr) sheet.pageSetup = pageSetupFrom(attrs(setupNode), setupPr ? attrs(setupPr).fitToPage : undefined)
  // Excel defaults (inches) when the element is absent.
  sheet.pageMargins = pageMarginsFrom(attrs(getChildren(data, 'pageMargins')[0]))
  const sheetData = getChildren(data, 'sheetData')[0]
  // Excel's implicit positions: a <row> without r follows the previous row and
  // a <c> without r follows the previous cell of its row (A1-relative start).
  // An implicit position past the worksheet (more ref-less rows or cells than
  // it has) is a typed refusal, like the paged reader's, never a thrown
  // coordinate error. A row number repeated explicitly is merged into its
  // first record (later cells replace same-column ones) with a sheet
  // diagnostic; the paged reader refuses such a file instead (documented).
  let previousRow = -1
  const rowsByIndex = new Map<number, XlsxRow>()
  for (const rowNode of getChildren(sheetData, 'row')) {
    const ra = attrs(rowNode)
    const explicitRow = ra.r !== undefined ? parseInt(ra.r as string, 10) - 1 : NaN
    const explicit = Number.isInteger(explicitRow) && explicitRow >= 0
    const rowIndex = explicit ? explicitRow : previousRow + 1
    if (!explicit && rowIndex >= MAX_ROWS) throw new PackageError('unsupported', `a worksheet row without a row number follows row ${rowIndex}, past the last worksheet row`, path)
    previousRow = rowIndex
    let previousCol = -1
    const row: XlsxRow = {
      index: rowIndex,
      heightPt: ra.ht !== undefined ? parseFloat(ra.ht as string) : undefined,
      customHeight: ra.customHeight === '1',
      hidden: ra.hidden === '1' || ra.hidden === 'true',
      ...(ra.customFormat === '1' || ra.customFormat === 'true' ? { styled: true } : {}),
      cells: [],
    }
    for (const cNode of getChildren(rowNode, 'c')) {
      const ca = attrs(cNode)
      // Ruling S4-ROW-UNIFORM (fix round 3): a cell showing phonetics draws them in its phonetic font.
      if (ca.ph === '1' || ca.ph === 'true') row.richText = true
      const explicitRef = typeof ca.r === 'string' && /^[A-Z]+\d+$/.test(ca.r) ? ca.r : undefined
      const [rowIdx, colIdx] = explicitRef ? parseRef(explicitRef) : [rowIndex, previousCol + 1]
      if (!explicitRef && (rowIdx >= MAX_ROWS || colIdx >= MAX_COLS)) {
        throw new PackageError('unsupported', `row ${rowIndex + 1} has a cell without a reference past the last worksheet column`, path)
      }
      const ref = explicitRef ?? formatA1({ row: rowIdx, col: colIdx })
      previousCol = colIdx
      const t = ca.t as string | undefined
      const sIdx = parseInt(ca.s ?? '0', 10)
      let value: string | number | boolean | null = null
      let formula: string | undefined
      let sharedFormula: { si: number; ref?: string } | undefined
      let arrayRef: string | undefined
      let formulaType: string | undefined
      const vNode = getChildren(cNode, 'v')[0]
      const isNode = getChildren(cNode, 'is')[0]
      let calcAlways = ca.ca === '1' || ca.ca === 'true'
      const fNode = getChildren(cNode, 'f')[0]
      if (fNode) {
        const rawF = textOf(fNode)
        if (rawF !== '') formula = rawF
        const fa = attrs(fNode)
        // Preserve the raw formula type verbatim; array/shared have dedicated
        // fields, `dataTable` is the what-if type the calc policy must exclude.
        if (typeof fa.t === 'string' && fa.t !== '') formulaType = fa.t
        // ECMA-376 Part 1 §18.3.1.40: ca attribute on <f>
        if (fa.ca === '1' || fa.ca === 'true') {
          calcAlways = true
        }
        // Legacy fixed array formula: <f t="array" ref="A1:B2">. The declared
        // output rectangle is preserved verbatim; t=array alone is NOT dynamic
        // provenance (SPILLS.md).
        if (fa.t === 'array') {
          arrayRef = (fa.ref as string) || undefined
        }
        if (fa.t === 'shared') {
          const si = parseInt(fa.si ?? '0', 10)
          sharedFormula = {
            si: Number.isFinite(si) ? si : 0,
            ref: (fa.ref as string) || undefined,
          }
        }
      }
      if (t === 's') {
        const idx = vNode ? parseInt(textOf(vNode), 10) : NaN
        value = Number.isFinite(idx) ? (strings[idx] ?? '') : ''
        // Ruling S4-ROW-UNIFORM (fix round 2): a run-formatted string may name any font.
        if (Number.isFinite(idx) && RICH_SHARED_STRINGS.get(strings)?.has(idx)) row.richText = true
      } else if (t === 'inlineStr') {
        if (isNode && ['r', 'rPh', 'phoneticPr'].some(tag => getChildren(isNode, tag).length > 0)) row.richText = true
        value = isNode ? decodeXlsxString(textOf(getChildren(isNode,'t')[0]))+
          getChildren(isNode,'r').map(r=>decodeXlsxString(textOf(getChildren(r,'t')[0]))).join('') : ''
      } else if (t === 'b') {
        value = vNode ? textOf(vNode) === '1' : false
      } else if (t === 'str') {
        value = vNode ? decodeXlsxString(textOf(vNode)) : ''
      } else if (t === 'e') {
        value = vNode ? textOf(vNode) : null
      } else {
        // numeric
        const raw = vNode ? textOf(vNode) : ''
        value = raw !== '' && Number.isFinite(parseFloat(raw)) ? parseFloat(raw) : raw === '' ? null : raw
      }
      // An empty NUMERIC <v/> carries NO cached value (Excel recalculates —
      // missing cache); an explicit t="str" cell with an EMPTY cached <v/>
      // holds a legitimate cached EMPTY STRING and stays cached. Only a
      // non-empty cached text or an inline string is a cache otherwise.
      const cachedText = vNode ? textOf(vNode) : undefined
      const emptyStringCache = t === 'str' && cachedText === ''
      const hasCached = (cachedText !== undefined && cachedText !== '') || isNode !== undefined || emptyStringCache
      const cell: XlsxCell = {
        ref,
        row: rowIdx,
        col: colIdx,
        value,
        hasCachedValue: hasCached,
        valueIsError: t === 'e',
        styleIndex: Number.isFinite(sIdx) ? sIdx : 0,
        formula,
        sharedFormula,
        arrayRef,
        ...(/^\d+$/.test(ca.cm??'')&&dynamicIndices.has(Number(ca.cm))&&formulaType==='array'?{dynamicArray:true}:{}),
        ...(formula !== undefined && /^\d{1,9}$/.test(ca.vm ?? '') ? { valueMeta: Number(ca.vm) } : {}),
        formulaType,
        ca: calcAlways ? true : undefined,
      }
      const xf = styles.xfs[cell.styleIndex]
      if (xf) cell.style = cellStyles ? cellStyles[cell.styleIndex] ??= resolveXfStyle(styles, xf) : resolveXfStyle(styles, xf)
      row.cells.push(cell)
    }
    const earlier = rowsByIndex.get(row.index)
    if (earlier) {
      const replaced = new Set(row.cells.map(cell => cell.col))
      earlier.cells = [...earlier.cells.filter(cell => !replaced.has(cell.col)), ...row.cells].sort((a, b) => a.col - b.col)
      const diagnostic = { kind: 'parse', feature: 'duplicate-row', message: `row ${row.index + 1} appears more than once; its cells were merged` }
      if (!sheet.diagnostics?.some(d => d.feature === diagnostic.feature && d.message === diagnostic.message)) (sheet.diagnostics ??= []).push(diagnostic)
      continue
    }
    rowsByIndex.set(row.index, row)
    sheet.rows.push(row)
  }
  // Slicer and timeline frames take their AlternateContent Choice only with these resolved (Task 12).
  const controls = await loadSheetControls(pkg, sheet, path, root, theme, styles.styleSheet)
  await parseWorksheetDrawings(pkg, sheet, path, data, theme, undefined, controls)
  return sheet
}

export { parseStyles }
export type { Styles }
