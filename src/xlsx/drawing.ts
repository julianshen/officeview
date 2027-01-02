/** Worksheet DrawingML adapter. Placement belongs to the worksheet anchor. */
import { bindShape, bindButtons } from './vba/bindings'
import { DEFAULT_COLUMN_METRICS, columnWidthPx } from './columnWidth'
import type { OfficePackage } from '../core/zip'
import { attrs, getChildren, orderedChildren, textOf, type XmlNode } from '../core/xml'
import { sniffImageMime } from '../core/images'
import { findSvgBlip, looksLikeSvg, scanSelfContainedSvg, svgCandidate, svgStateCandidate, type ImageSelection, type SvgCandidate, type SvgVerdict } from '../core/svg'
import { parseGeometry } from '../drawing/geometry'
import { choiceEquationCount } from '../drawing/math-choice'
import { XLSX_REQUIREMENTS, chartChoiceFeature, controlChoiceFeature, controlKind, ommlChoice, coverageIssueMatchesEntry, supportedChoiceRequirements, xlsxNodeCoverage, xlsxRequirements, type DrawingCoverageEntry } from '../drawing/coverage'
import { attemptedMalformedRelationshipIssue, cardChart, chartCard, markExhausted, malformedRelationshipAttempt, prepareCompatibleDrawingContent, prepareDrawingContent, reserveDrawingContent } from '../drawing/content'
import { contentDiagnostic, drawingPartContext, DOCUMENT_DRAWING_NODE_LIMIT, DRAWING_GROUP_DEPTH, partRelationships, referencedPart, reserveDrawingNode, shadowParseAsync } from '../drawing/parts'
import { parseGroupShapeProperties, resolveDrawingStyle, type DrawingStyle, type ThemeContext } from '../drawing/style'
import { parseTextBody, textFontDefaults } from '../drawing/text-parse'
import { parseVmlContainer, type VmlNode } from '../drawing/vml'
import type { XlsxDrawing, XlsxDrawingAnchors, XlsxSheet } from './types'
import type { XlsxChartModel } from './chartModel'
import type { SheetControls, XlsxControlContent } from './pivots/slicers/model'
import { loadChartModule } from './chartLoader'
import { ANCHOR_ELEMENTS, DRAWING_ROOT, anchorId, anchorRecord, rootLocalName } from './anchorRecords'

function vmlNodeToXlsx(node: VmlNode, owner: string): XlsxDrawing | undefined {
  if (node.kind === 'shape') {
    const vml = node.result
    const widthPt = Number.isFinite(vml.widthPt) ? (vml.widthPt as number) : 200
    const heightPt = Number.isFinite(vml.heightPt) ? (vml.heightPt as number) : 50
    const leftPt = Number.isFinite(vml.leftPt) ? (vml.leftPt as number) : 0
    const topPt = Number.isFinite(vml.topPt) ? (vml.topPt as number) : 0
    const xEmu = Math.round(leftPt * 12700)
    const yEmu = Math.round(topPt * 12700)
    const widthEmu = Math.round(widthPt * 12700)
    const heightEmu = Math.round(heightPt * 12700)
    if (![xEmu, yEmu, widthEmu, heightEmu].every(Number.isFinite)) return undefined
    const treePath = `legacyDrawing/${node.sourcePath}`
    const drawing: XlsxDrawing = {
      xEmu,
      yEmu,
      widthEmu,
      heightEmu,
      textBody: vml.textBody,
      transformValid: true,
      ...(vml.rotationDeg !== undefined && Number.isFinite(vml.rotationDeg) ? { rotationDeg: vml.rotationDeg } : {}),
      ...(vml.flipH ? { flipH: true } : {}),
      ...(vml.flipV ? { flipV: true } : {}),
      source: {
        partPath: owner,
        treePath,
        element: 'shape',
        ...(vml.shapeId ? { id: vml.shapeId, name: vml.shapeId } : {}),
        representation: 'native',
      },
    }
    return drawing
  }
  const children: XlsxDrawing[] = []
  for (const c of node.children) {
    const d = vmlNodeToXlsx(c, owner)
    if (d && [d.xEmu, d.yEmu, d.widthEmu, d.heightEmu].every(Number.isFinite)) children.push(d)
  }
  if (![node.xEmu, node.yEmu, node.widthEmu, node.heightEmu].every(Number.isFinite)) return undefined
  const group = {
    off: { x: node.xEmu, y: node.yEmu },
    ext: { width: node.widthEmu, height: node.heightEmu },
    chOff: { x: Math.round(node.coordorigin.x * 12700), y: Math.round(node.coordorigin.y * 12700) },
    chExt: { width: Math.round(node.coordsize.width * 12700), height: Math.round(node.coordsize.height * 12700) },
  }
  const treePath = `legacyDrawing/${node.sourcePath}`
  const drawing: XlsxDrawing = {
    xEmu: node.xEmu,
    yEmu: node.yEmu,
    widthEmu: node.widthEmu,
    heightEmu: node.heightEmu,
    group,
    children,
    transformValid: true,
    ...(node.rotationDeg !== undefined && Number.isFinite(node.rotationDeg) ? { rotationDeg: node.rotationDeg } : {}),
    ...(node.flipH ? { flipH: true } : {}),
    ...(node.flipV ? { flipV: true } : {}),
    source: {
      partPath: owner,
      treePath,
      element: 'group',
      ...(node.groupId ? { id: node.groupId, name: node.groupId } : {}),
      representation: 'native',
    },
  }
  return drawing
}

function pushVmlXlsxDiagnostics(
  nodes: VmlNode[],
  containerDiagnostics: import('../drawing/vml').VmlWordArtDiagnostic[] | undefined,
  context: {
    diagnostics: Array<{
      kind: 'unsupported-fill' | 'unsupported-effect' | 'unsupported-line' | 'missing-part' | 'malformed-part' | 'external-reference' | 'content-cycle' | 'content-depth' | 'group-depth' | 'node-budget' | 'unsupported-content' | 'malformed-vml-container' | 'unsupported-geometry'
      partPath: string
      feature?: string
      identity?: string
      sourcePath?: string
      message: string
    }>
  },
  owner: string,
): void {
  const hasOne = (candidate: { kind: string; partPath: string; feature?: string; identity?: string; sourcePath?: string; message: string }): boolean =>
    context.diagnostics.some(
      e =>
        e.kind === candidate.kind &&
        e.partPath === candidate.partPath &&
        (e.feature ?? '') === (candidate.feature ?? '') &&
        (e.identity ?? '') === (candidate.identity ?? '') &&
        (e.sourcePath ?? '') === (candidate.sourcePath ?? '') &&
        e.message === candidate.message,
    )
  const pushOne = (d: import('../drawing/vml').VmlWordArtDiagnostic, sourcePath: string, authoredId: string | undefined): void => {
    const fullPath = `legacyDrawing/${sourcePath}`
    const candidate = {
      kind: d.kind,
      partPath: owner,
      feature: d.feature ?? 'vml-wordart',
      identity: authoredId ?? fullPath,
      sourcePath: fullPath,
      message: authoredId ? `${d.message} (shape ${authoredId})` : d.message,
    }
    if (!hasOne(candidate)) context.diagnostics.push(candidate)
  }
  const walk = (n: VmlNode): void => {
    if (n.kind === 'shape') {
      for (const d of n.result.diagnostics ?? []) pushOne(d, n.sourcePath, n.result.shapeId)
    } else {
      for (const d of n.diagnostics ?? []) pushOne(d, n.sourcePath, n.groupId)
      for (const c of n.children) walk(c)
    }
  }
  for (const n of nodes) walk(n)
  for (const d of containerDiagnostics ?? []) {
    const fullPath = d.sourcePath ? `legacyDrawing/${d.sourcePath}` : 'legacyDrawing'
    const candidate = {
      kind: d.kind,
      partPath: owner,
      feature: d.feature ?? 'vml-wordart',
      identity: d.identity ?? fullPath,
      sourcePath: fullPath,
      message: d.message,
    }
    if (!hasOne(candidate)) context.diagnostics.push(candidate)
  }
}

const EMU = 9525
const MAX_COLS = 4096
const MAX_ROWS = 16384
const MAX_COMPATIBILITY_DEPTH = 128
const child = (node: XmlNode | undefined, name: string) => getChildren(node, name)[0]
const finite = (raw: string | undefined): number | undefined => raw !== undefined && raw.trim() !== '' && Number.isFinite(Number(raw)) ? Number(raw) : undefined
const bool = (raw: string | undefined) => raw === '1' || raw === 'true'
const contentTheme = (theme: ThemeContext) => ({ colors: new Map(Object.entries(theme.palette).map(([key, value]) => [key, value.replace(/^#/, '')])), fonts: new Map([['minorHAnsi', theme.fonts.minor.latin ?? 'Calibri']]) })
// Worksheet charts use the shared default parseChart (drawing/content.ts, the lazy
// chart engine); an unsupported type is not content, so compatibility fallbacks
// still win (a placeholder follows).
const contentAdapters = (theme: ThemeContext, pkg: OfficePackage) => ({ chartContext: drawingPartContext(pkg).chart, parseDiagramText: (body: XmlNode, shape: XmlNode) => parseTextBody(body, theme, undefined, textFontDefaults(getChildren(shape, 'style')[0], theme)), parseParagraph: (p: XmlNode) => parseTextBody({ p }, theme).paragraphs[0] })

/**
 * The worksheet's slicers and timelines while its drawings parse (Task 12), resolved by the lazy pivots chunk
 * beforehand. Present only then: a slicer or timeline Choice is understood with them, else its Fallback is taken.
 */
const controlsFor = new WeakMap<OfficePackage, SheetControls>()
/** A slicer or timeline frame's content: the named control the chunk resolved, else undefined. */
function controlContent(pkg: OfficePackage, graphicData: XmlNode | undefined): XlsxControlContent | undefined {
  const controls = controlsFor.get(pkg), kind = controls && controlKind(graphicData)
  if (!kind) return undefined
  const name = attrs(child(graphicData, kind === 'slicer' ? 'slicer' : 'timeslicer')).name
  const slicer = kind === 'slicer' && name ? controls.slicers.get(name) : undefined
  if (slicer) return { kind: 'slicer', slicer }
  const timeline = kind === 'timeline' && name ? controls.timelines.get(name) : undefined
  return timeline ? { kind: 'timeline', timeline } : undefined
}
/** The Choice's requirement set: the control prefixes count only for a Choice that is a slicer/timeline frame. */
function choiceRequirements(pkg: OfficePackage, choice: XmlNode): readonly string[] {
  if (!controlsFor.has(pkg)) return XLSX_REQUIREMENTS
  const objects = orderedChildren(choice).filter(([name]) => name !== '#text')
  return xlsxRequirements(objects.length > 0 && objects.every(([name, node]) => name === 'graphicFrame' && controlKind(child(child(node, 'graphic'), 'graphicData')) !== undefined))
}

/** Whether a graphic frame names a chart part (directly or inside a compatibility branch). */
function referencesChart(node: XmlNode, depth = 0): boolean {
  if (depth > 8) return false
  for (const [name, descendant] of orderedChildren(node)) {
    if (name === 'chart') return true
    if (name !== '#text' && referencesChart(descendant, depth + 1)) return true
  }
  return false
}

/** The card shown for a chart frame nothing could draw (spec 6.3): the attempted chart's own card
 * (reason and title), else an unreadable-chart card. The chart part is never read again here. */
function chartPlaceholder(node: XmlNode, prepared: XlsxDrawing['content']): XlsxDrawing['content'] {
  return chartCard(node) ?? { kind: 'xlsxChart', chart: cardChart(prepared ? 'This chart could not be drawn' : 'Chart data could not be read', prepared?.kind === 'xlsxChart' ? prepared.chart.title : undefined) }
}

/** A fallback with nothing usable (spec 6.3): every object is a picture without a usable image part
 * (missing, external or absent), or a group of only such objects. Any shape, text, frame or nested
 * alternative keeps the fallback. */
async function fallbackUnusable(pkg: OfficePackage, owner: string, fallback: XmlNode): Promise<boolean> {
  const rels = await partRelationships(pkg, owner)
  const unusable = (node: XmlNode, depth: number): boolean => {
    const items = orderedChildren(node).filter(([name]) => name !== '#text' && name !== 'nvGrpSpPr' && name !== 'grpSpPr')
    return items.length > 0 && depth < 16 && items.every(([name, item]) => {
      if (name === 'grpSp') return unusable(item, depth + 1)
      if (name !== 'pic') return false
      const rel = rels.get(attrs(child(child(item, 'blipFill'), 'blip')).embed)
      return !rel?.path || rel.external || !pkg.has(rel.path)
    })
  }
  return unusable(fallback, 0)
}

/** Decide MC branches from their selected descendants only. Empty supported Choices are valid. */
async function selectedAlternative(pkg: OfficePackage, owner: string, alternate: XmlNode, theme: ThemeContext, depth: number, carrier?: XmlNode): Promise<{ branch: XmlNode; mode: 'choice' | 'fallback'; unusable?: boolean; chartFallback?: XlsxChartModel } | undefined> {
  if (depth >= MAX_COMPATIBILITY_DEPTH) {
    contentDiagnostic(drawingPartContext(pkg), 'unsupported-content', owner, 'AlternateContent', { identity: owner, reason: 'compatibility-depth', limit: MAX_COMPATIBILITY_DEPTH })
    return undefined
  }
  const diagnostics = drawingPartContext(pkg).diagnostics
  const failed = new Set<(typeof diagnostics)[number]>()
  const discardFailed = () => { for (let i = diagnostics.length - 1; i >= 0; i--) if (failed.has(diagnostics[i])) diagnostics.splice(i, 1) }
  for (const choice of getChildren(alternate, 'Choice')) {
    if (!supportedChoiceRequirements(choice, choiceRequirements(pkg, choice)).supported) continue
    const before = diagnostics.length
    if (await branchAvailable(pkg, owner, choice, theme, depth + 1, carrier)) { discardFailed(); return { branch: choice, mode: 'choice' } }
    for (const diagnostic of diagnostics.slice(before)) failed.add(diagnostic)
  }
  const fallback = child(alternate, 'Fallback')
  // No representation remains (no fallback, or its picture is unusable): an attempted chart Choice shows its card (spec 6.3).
  // Only the outermost selection places it, so a card never makes an enclosing Choice available.
  const card = getChildren(alternate, 'Choice').find(choice => supportedChoiceRequirements(choice, XLSX_REQUIREMENTS).supported && chartCard(choice))
  const unusable = !!card && !!fallback && await fallbackUnusable(pkg, owner, fallback)
  // The actual result: nothing usable here (an unusable fallback is not a representation), so the failure propagates.
  if (!fallback || unusable) markExhausted(alternate)
  const available = !!fallback && !unusable && await branchAvailable(pkg, owner, fallback, theme, depth + 1, carrier)
  // The fallback's actual resolution failed (an unsupported chart, a nested exhausted wrapper): nothing usable here.
  if (fallback && !unusable && !available) markExhausted(alternate)
  if (available) {
    discardFailed()
    // The chart's card travels with its selected fallback pictures, painted if one fails to decode.
    return { branch: fallback, mode: 'fallback', ...(card ? { chartFallback: chartCard(card)!.chart } : {}) }
  }
  if (card && depth === 0) {
    if (unusable) contentDiagnostic(drawingPartContext(pkg), 'unsupported-content', owner, 'chart', { reason: 'chart-fallback-unusable', message: `chart-fallback-unusable: ${chartCard(card)?.chart.unsupported ?? 'the fallback picture cannot be used'}` })
    return { branch: card, mode: 'choice', ...(unusable ? { unusable } : {}) }
  }
  return undefined
}

/**
 * A chart Choice selected while its data is still to be read (spec 6.3): the XLSX fill and stage 1 may refuse a
 * chart in it later (data-dependent binning, an unavailable point). Each such AlternateContent is one wrapper:
 * `members` are the objects its selected branch produced (the branch is the unit; a grouped chart included),
 * `parse` re-selects its Fallback (parsed then, never eagerly), `placement` is the worksheet anchor's box when the
 * branch is top-level. Wrappers form a hierarchy: a nested AlternateContent's wrapper has the enclosing one as its
 * `parent`, and a drawing maps to its innermost wrapper, so the first usable inner fallback is tried before an
 * enclosing one. A wrapper is `done` once its charts are final; one still waiting on data (a paged chart whose
 * referenced sheet is importing) stays open, and the paged reader re-reads that sheet's drawings when it completes.
 */
interface FallbackWrapper { parse: () => Promise<XlsxDrawing[]>; members: XlsxDrawing[]; placement?: Partial<XlsxDrawing>; parent?: FallbackWrapper; done?: boolean }
const innermostWrapper = new WeakMap<XlsxDrawing, FallbackWrapper>()
type DrawingChart = Extract<NonNullable<XlsxDrawing['content']>, { kind: 'xlsxChart' }>['chart']
const outermost = (wrapper: FallbackWrapper): FallbackWrapper => { let w = wrapper; while (w.parent) w = w.parent; return w }
const wrapperDepth = (wrapper: FallbackWrapper): number => { let n = 0; for (let w = wrapper.parent; w; w = w.parent) n++; return n }
/**
 * Places `drawings` under `parent` (registration, or an inner replacement): a drawing with its own wrappers keeps
 * them, its outermost one gaining `parent`; a drawing with none maps to `parent` directly.
 */
function adoptUnder(drawings: XlsxDrawing[], parent: FallbackWrapper | undefined): void {
  for (const drawing of drawings) {
    const own = innermostWrapper.get(drawing)
    if (own) { const top = outermost(own); if (top !== parent) top.parent = parent }
    else if (parent) innermostWrapper.set(drawing, parent)
  }
}
/** The charts a branch drew, nested ones included. */
function branchCharts(members: XlsxDrawing[]): DrawingChart[] {
  const out: DrawingChart[] = []
  const walk = (nodes: XlsxDrawing[]) => { for (const node of nodes) { if (node.content?.kind === 'xlsxChart') out.push(node.content.chart); if (node.children) walk(node.children) } }
  walk(members)
  return out
}
const chartWaiting = (chart: DrawingChart) => Boolean(chart.categoryPending || chart.groups.some(group => group.series.some(series => series.pending)))

/**
 * After the charts' data is read: every Choice branch with a chart that is now refused or unsupported gives way, as
 * a whole, to its AlternateContent fallback (spec 6.3), innermost wrapper first; an inner replacement takes the
 * replaced objects' place in the enclosing wrapper's branch. Coverage says so (status and representation
 * `fallback`, the chart's feature kept, the refusal as the reason). With no usable fallback the chart's card stays,
 * and its coverage is recomputed (never a stale native entry). `documentCoverage`/`unit`: the document-level copy of
 * this sheet's entries. Returns whether any branch was replaced (the caller re-indexes the sheet's media).
 */
export async function settleChartFallbacks(sheet: XlsxSheet, documentCoverage?: DrawingCoverageEntry[], unit = 0): Promise<boolean> {
  let replaced = false
  const recover = (drawings: XlsxDrawing[], top: boolean, replacement: XlsxDrawing[], chart: DrawingChart) => {
    const entries = (replacement.length ? replacement : drawings).flatMap((object, index) => xlsxNodeCoverage(object, unit, top && index === 0 ? 'original' : 'descendant'))
    // The chart's own feature: a ChartEx model (its card's feature, or its still-ChartEx group) is `ChartEx`.
    const feature = chart.feature ?? (chart.groups.some(group => group.kind === 'chartEx') ? 'ChartEx' : 'chart')
    if (replacement.length && entries[0]) Object.assign(entries[0], { feature, status: 'fallback', representation: 'fallback', reason: chart.unsupported })
    const covers = (entry: DrawingCoverageEntry) => drawings.some(d => entry.partPath === d.source.partPath && (entry.treePath === d.source.treePath || entry.treePath.startsWith(`${d.source.treePath}/`)))
    const replace = (coverage: DrawingCoverageEntry[] | undefined, withUnit: boolean) => {
      if (!coverage) return
      const mine = (entry: DrawingCoverageEntry) => covers(entry) && (!withUnit || entry.unit === unit)
      const at = coverage.findIndex(mine)
      const rest = coverage.filter(entry => !mine(entry))
      coverage.splice(0, coverage.length, ...rest)
      coverage.splice(at < 0 ? coverage.length : at, 0, ...entries.map(entry => ({ ...entry, unit: withUnit ? unit : entry.unit })))
    }
    replace(sheet.drawingCoverage, false)
    replace(documentCoverage, true)
  }
  /** Settles one wrapper whose branch sits in `list` (sets `replaced` when its branch was replaced). */
  const settle = async (wrapper: FallbackWrapper, list: XlsxDrawing[], top: boolean): Promise<void> => {
    const members = wrapper.members, at = list.indexOf(members[0])
    const contiguous = at >= 0 && members.every((member, k) => list[at + k] === member)
    const charts = branchCharts(members)
    const refused = charts.find(chart => chart.unsupported)
    if (refused && contiguous) {
      let replacement: XlsxDrawing[] = []
      try { replacement = await wrapper.parse() } catch { replacement = [] }
      if (replacement.length) {
        // The selected fallback keeps the chart's feature, as one selected at parse does (A7 `chartChoiceFeature`).
        const original = refused.feature ?? (refused.groups.some(group => group.kind === 'chartEx') ? 'ChartEx' : 'chart')
        // The pictures carry the chart's card (no model storage): the replaced branch's models are released below.
        const card = cardChart(refused.unsupported!, refused.title, original === 'ChartEx' ? original : undefined)
        const carry = (drawings: XlsxDrawing[]): void => { for (const d of drawings) { if (d.image) d.chartFallback = card; carry(d.children ?? []) } }
        carry(replacement)
        for (const object of replacement) object.source.feature = original
        const placement = wrapper.placement
        if (top && placement) for (const object of replacement) {
          Object.assign(object, placement)
          if (object.source.element === 'contentPart') object.transformValid = true
          if (object.group) { object.group.off = { x: placement.xEmu!, y: placement.yEmu! }; object.group.ext = { width: placement.widthEmu!, height: placement.heightEmu! } }
        }
        recover(members, top, replacement, refused)
        list.splice(at, members.length, ...replacement)
        // Every chart of the replaced branch is dropped: its workspace charge is returned now (D0), never at GC.
        const engine = await loadChartModule().catch(() => undefined)
        for (const chart of charts) engine?.releaseChartModel(chart)
        // Every enclosing wrapper whose (flattened) branch held the replaced objects now holds the replacement there.
        const parent = wrapper.parent
        for (let ancestor = parent; ancestor; ancestor = ancestor.parent) {
          const k = ancestor.members.indexOf(members[0])
          if (k >= 0) ancestor.members.splice(k, members.length, ...replacement)
          if (placement && !ancestor.placement) ancestor.placement = placement
        }
        adoptUnder(replacement, parent)
        wrapper.done = true
        replaced = true
        return
      }
    }
    // Final (every chart native, or a refusal this wrapper cannot answer: the enclosing one may). Waiting: open.
    if (!charts.some(chartWaiting) || refused) wrapper.done = true
  }
  const visit = async (list: XlsxDrawing[], top: boolean): Promise<void> => {
    // Nested lists (group children) first.
    for (const drawing of list) if (drawing.children) await visit(drawing.children, false)
    // Then this list's wrappers, innermost first, each at most once in this pass: one still waiting on data stays
    // open for a later call. A replacement re-opens the scan (the list changed) and its ancestors (their branches did).
    const seen = new Set<FallbackWrapper>()
    for (;;) {
      const open = new Set<FallbackWrapper>()
      for (const drawing of list) for (let w = innermostWrapper.get(drawing); w; w = w.parent) if (!w.done && !seen.has(w) && w.members.includes(drawing)) open.add(w)
      const next = [...open].sort((a, b) => wrapperDepth(b) - wrapperDepth(a))[0]
      if (!next) break
      seen.add(next)
      const before = replaced
      replaced = false
      await settle(next, list, top)
      const changed = replaced
      replaced = before || changed
      if (changed) {
        for (let ancestor = next.parent; ancestor; ancestor = ancestor.parent) seen.delete(ancestor)
        for (const drawing of list) if (drawing.children) await visit(drawing.children, false)
      }
    }
    // A chart refused with no wrapper able to replace it keeps its card; a native coverage entry for it is stale.
    for (const drawing of list) {
      const chart = drawing.content?.kind === 'xlsxChart' ? drawing.content.chart : undefined
      if (chart?.unsupported && sheet.drawingCoverage?.some(entry => entry.partPath === drawing.source.partPath && entry.treePath === drawing.source.treePath && entry.selectedRepresentation === 'chart')) recover([drawing], top, [], chart)
    }
  }
  await visit(sheet.drawings ?? [], true)
  return replaced
}

async function branchAvailable(pkg: OfficePackage, owner: string, node: XmlNode, theme: ThemeContext, depth: number, carrier?: XmlNode): Promise<boolean> {
  if (depth >= MAX_COMPATIBILITY_DEPTH) return false
  let selected = false, failed = false
  for (const [name, descendant] of orderedChildren(node)) {
    if (name === '#text') continue
    if (name === 'sp' || name === 'pic' || name === 'grpSp' || name === 'cxnSp') { selected = true; continue }
    // A slicer/timeline frame is available only when the pivots chunk resolved that control (Task 12).
    if ((name === 'slicer' || name === 'timeslicer') && controlKind(node)) {
      if (controlContent(pkg, node)) selected = true
      else failed = true
      continue
    }
    if (name === 'AlternateContent') {
      if (await selectedAlternative(pkg, owner, descendant, theme, depth + 1, carrier)) selected = true
      else failed = true
      continue
    }
    if (name === 'chart' || name === 'relIds' || name === 'contentPart' || name === 'wsp') {
      const probe = await prepareDrawingContent(pkg, { ...(carrier ? { '@attrs': attrs(carrier) } : {}), [name]: descendant }, owner, contentTheme(theme), theme, contentAdapters(theme, pkg))
      // The probe only decides the branch (the selected one is parsed again): a probed chart's charge is returned.
      // One release per probe model (final-fix and C1 fixed the same leak; this is the single remaining release).
      if (probe?.kind === 'xlsxChart') (await loadChartModule()).releaseChartModel(probe.chart)
      if (probe) selected = true
      else failed = true
      continue
    }
    if (name === 'graphicFrame' || name === 'graphic' || name === 'graphicData') {
      if (await branchAvailable(pkg, owner, descendant, theme, depth + 1, name === 'graphicData' ? descendant : carrier)) selected = true
      else failed = true
    }
  }
  return selected || !failed
}

/** Physical prefixes may extend to a meaningful anchor, regardless of the output viewport. */
function prefixes(sheet: XlsxSheet, axis: 'col' | 'row', through: number): number[] {
  const limit = axis === 'col' ? MAX_COLS : MAX_ROWS
  const n = Math.min(limit, Math.max(1, through + 1))
  // The same Excel column model and stored row heights the cell grid uses.
  const columns = sheet.columnMetrics ?? DEFAULT_COLUMN_METRICS
  const values = new Array<number>(n).fill(axis === 'col' ? columns.defaultWidthPx : 20)
  if (axis === 'col') {
    for (const spec of sheet.cols) {
      if (!Number.isSafeInteger(spec.min) || !Number.isSafeInteger(spec.max)) continue
      for (let i = Math.max(0, spec.min); i <= spec.max && i < n; i++) values[i] = spec.hidden ? 0 : spec.widthChars !== undefined && Number.isFinite(spec.widthChars) && spec.widthChars >= 0 ? columnWidthPx(spec.widthChars, columns.maxDigitWidthPx) : columns.defaultWidthPx
    }
  } else {
    for (const row of sheet.rows) if (Number.isSafeInteger(row.index) && row.index >= 0 && row.index < n) {
      values[row.index] = row.hidden ? 0 : row.heightPt !== undefined && Number.isFinite(row.heightPt) && row.heightPt >= 0 ? Math.round(row.heightPt * 96 / 72) : 20
    }
  }
  const out = [0]
  for (const value of values) out.push(out[out.length - 1] + value)
  return out
}

/** Worksheet CSS px start of a column/row. A paged sheet supplies its own (an
 * O(log n) axis lookup over the geometry its cells paint with); the default
 * walks the parsed sheet's prefixes. */
export interface AnchorOffsets { col(index: number): number; row(index: number): number }
function marker(sheet: XlsxSheet, node: XmlNode | undefined, offsets?: AnchorOffsets): { x: number; y: number; col: number; row: number } | undefined {
  const col = finite(textOf(child(node, 'col'))), row = finite(textOf(child(node, 'row')))
  const xo = finite(textOf(child(node, 'colOff'))), yo = finite(textOf(child(node, 'rowOff')))
  if (col === undefined || row === undefined || xo === undefined || yo === undefined || !Number.isSafeInteger(col) || !Number.isSafeInteger(row) || col < 0 || row < 0 || col >= MAX_COLS || row >= MAX_ROWS) return undefined
  sheet.drawingMarkers ??= { maxCol: 0, maxRow: 0 }
  sheet.drawingMarkers.maxCol = Math.max(sheet.drawingMarkers.maxCol, col)
  sheet.drawingMarkers.maxRow = Math.max(sheet.drawingMarkers.maxRow, row)
  const x = offsets ? offsets.col(col) : prefixes(sheet, 'col', col)[col], y = offsets ? offsets.row(row) : prefixes(sheet, 'row', row)[row]
  return { x: (x * EMU) + xo, y: (y * EMU) + yo, col, row }
}

function transform(node: XmlNode | undefined): Pick<XlsxDrawing, 'xEmu' | 'yEmu' | 'widthEmu' | 'heightEmu' | 'rotationDeg' | 'flipH' | 'flipV' | 'transformValid'> {
  const oa = attrs(child(node, 'off')), ea = attrs(child(node, 'ext')), xa = attrs(node)
  const x = finite(oa.x), y = finite(oa.y), w = finite(ea.cx), h = finite(ea.cy), rot = xa.rot === undefined ? 0 : finite(xa.rot)
  const valid = x !== undefined && y !== undefined && w !== undefined && h !== undefined && rot !== undefined && w >= 0 && h >= 0
  return { xEmu: x ?? 0, yEmu: y ?? 0, widthEmu: w ?? 0, heightEmu: h ?? 0, rotationDeg: (rot ?? 0) / 60000, flipH: bool(xa.flipH), flipV: bool(xa.flipV), transformValid: valid }
}

function anchorPlacement(sheet: XlsxSheet, name: string, node: XmlNode, offsets?: AnchorOffsets): Pick<XlsxDrawing, 'xEmu' | 'yEmu' | 'widthEmu' | 'heightEmu'> | undefined {
  if (name === 'absoluteAnchor') {
    const pa = attrs(child(node, 'pos')), ea = attrs(child(node, 'ext'))
    const x = finite(pa.x), y = finite(pa.y), w = finite(ea.cx), h = finite(ea.cy)
    return x !== undefined && y !== undefined && w !== undefined && h !== undefined && w >= 0 && h >= 0 ? { xEmu: x, yEmu: y, widthEmu: w, heightEmu: h } : undefined
  }
  const from = marker(sheet, child(node, 'from'), offsets)
  if (!from) return undefined
  if (name === 'oneCellAnchor') {
    const ea = attrs(child(node, 'ext')), w = finite(ea.cx), h = finite(ea.cy)
    return w !== undefined && h !== undefined && w >= 0 && h >= 0 ? { xEmu: from.x, yEmu: from.y, widthEmu: w, heightEmu: h } : undefined
  }
  const to = marker(sheet, child(node, 'to'), offsets)
  return to && to.x >= from.x && to.y >= from.y ? { xEmu: from.x, yEmu: from.y, widthEmu: to.x - from.x, heightEmu: to.y - from.y } : undefined
}

function rectFractions(node: XmlNode | undefined): { l: number; t: number; r: number; b: number } | undefined {
  if (!node) return undefined
  const a = attrs(node), values = [a.l, a.t, a.r, a.b].map(value => value === undefined ? 0 : finite(value))
  if (values.some(value => value === undefined)) return undefined
  return { l: values[0]! / 100000, t: values[1]! / 100000, r: values[2]! / 100000, b: values[3]! / 100000 }
}

async function imageFor(pkg: OfficePackage, owner: string, node: XmlNode, shape: XlsxDrawing, selections: Map<string, ImageSelection>): Promise<void> {
  const fill = child(node, 'blipFill') ?? child(child(node, 'spPr'), 'blipFill')
  const blip = child(fill, 'blip'), rid = attrs(blip).embed
  const svgBlip = findSvgBlip(blip)
  const svgRid = svgBlip?.embed
  if (!rid && !svgRid) return
  if (rid) shape.source.referenceId = rid
  const diagnosticStart = drawingPartContext(pkg).diagnostics.length
  let path: string | undefined
  if (rid) {
    path = await referencedPart(pkg, owner, rid)
    if (!path) malformedRelationshipAttempt(pkg, owner, rid, 'image', diagnosticStart)
  }
  let data: Uint8Array | undefined
  if (path) {
    try { data = await pkg.bytes(path) }
    catch { contentDiagnostic(drawingPartContext(pkg), 'malformed-part', path, 'image', { identity: path, reason: 'unreadable-media' }) }
  }
  let svgPath: string | undefined, svgData: Uint8Array | undefined
  if (svgRid) {
    svgPath = await referencedPart(pkg, owner, svgRid)
    if (svgPath) { try { svgData = await pkg.bytes(svgPath) } catch { svgData = undefined } }
  }
  if (!data && !svgData) return
  let opacity = 1
  for (const effect of getChildren(blip, 'alphaModFix')) {
    const amount = finite(attrs(effect).amt)
    if (amount !== undefined && amount >= 0 && amount <= 100000) opacity *= amount / 100000
  }
  const svgStateKey = svgData ? 'bytes' : svgBlip?.link ? 'link-only' : svgRid ? ((await partRelationships(pkg, owner)).get(svgRid)?.external ? 'external' : 'unresolved') : 'none'
  const key = `${path ?? ''}\u0000${svgPath ?? ''}\u0000${svgStateKey}\u0000${data ? 'raster' : 'svg-only'}`
  let selection = selections.get(key)
  if (!selection) { selection = { phase: 'pending', representation: 'none' }; selections.set(key, selection) }
  let svg: SvgCandidate | undefined
  let primarySvgVerdict: SvgVerdict | undefined
  if (svgData) {
    // Retain the candidate even when rejected (complete-pair keys, truthful reasons).
    const candidate = svgCandidate(svgData, svgPath, svgRid)
    svg = candidate
    selection.representation = candidate.verdict.ok ? 'svg' : (data ? 'raster' : 'none')
    selection.reason = candidate.verdict.ok ? undefined : candidate.verdict.reason
  } else if (svgBlip?.link) {
    selection.representation = data ? 'raster' : 'none'; selection.reason = 'svg:link-only'
    svg = svgStateCandidate('svg:link-only')
  } else if (svgRid) {
    const rel = (await partRelationships(pkg, owner)).get(svgRid)
    const reason = rel?.external ? 'svg:external' : 'svg:unresolved'
    selection.representation = data ? 'raster' : 'none'; selection.reason = reason
    svg = svgStateCandidate(reason, undefined, svgRid)
  } else if (data && looksLikeSvg(data, sniffImageMime(data), path)) {
    const verdict = scanSelfContainedSvg(data)
    primarySvgVerdict = verdict
    selection.representation = verdict.ok ? 'svg' : 'none'
    selection.reason = verdict.ok ? undefined : verdict.reason
  } else {
    selection.representation = data ? 'raster' : 'none'
  }
  shape.image = { data: data ?? svgData!, mime: sniffImageMime(data ?? svgData!), partPath: path ?? svgPath, pathHint: path ?? svgPath, opacity, hasRaster: !!data,
    ...(svg ? { svg } : {}),
    ...(primarySvgVerdict ? { primarySvgVerdict } : {}),
    imageSelection: selection,
    srcRect: rectFractions(child(fill, 'srcRect')),
    fillRect: rectFractions(child(child(fill, 'stretch'), 'fillRect')) }
}

function source(owner: string, path: string, name: string, node: XmlNode, representation: 'native' | 'choice' | 'fallback'): XlsxDrawing['source'] {
  const nv = child(node, name === 'grpSp' ? 'nvGrpSpPr' : name === 'pic' ? 'nvPicPr' : name === 'graphicFrame' ? 'nvGraphicFramePr' : 'nvSpPr')
  const a = attrs(child(nv, 'cNvPr'))
  return { partPath: owner, treePath: path, element: name, id: a.id ?? (name === 'contentPart' ? attrs(node).id : undefined), name: a.name, representation }
}

async function parseObject(pkg: OfficePackage, owner: string, name: string, node: XmlNode, theme: ThemeContext, path: string, depth: number, representation: 'native' | 'choice' | 'fallback' = 'native', parentCarrier?: XmlNode, anchorTopLevel = false, selections: Map<string, ImageSelection> = new Map(), groupStyle?: Partial<DrawingStyle>, math = false): Promise<XlsxDrawing | undefined> {
  const context = drawingPartContext(pkg)
  if (name === 'grpSp' && depth >= DRAWING_GROUP_DEPTH) {
    contentDiagnostic(context, 'group-depth', owner, path, { identity: attrs(child(child(node, 'nvGrpSpPr'), 'cNvPr')).id, reason: 'group-depth', limit: DRAWING_GROUP_DEPTH })
    return undefined
  }
  if (!reserveDrawingNode(context, owner)) return undefined
  const spPr = child(node, name === 'grpSp' ? 'grpSpPr' : 'spPr')
  const localTransform = child(spPr, 'xfrm')
  const t = transform(localTransform ?? (name === 'graphicFrame' ? child(node, 'xfrm') : undefined))
  // A worksheet anchor owns the top-level box. Pictures and native shapes may
  // omit their optional local transform, but an explicitly malformed one is invalid.
  if (anchorTopLevel && !localTransform && (name === 'sp' || name === 'cxnSp' || name === 'pic')) t.transformValid = true
  // A top-level graphic frame is placed by its anchor; an xfrm without off/ext
  // (openpyxl writes `<xdr:xfrm/>`) carries no geometry of its own.
  const frameTransform = name === 'graphicFrame' ? child(node, 'xfrm') : undefined
  if (anchorTopLevel && name === 'graphicFrame' && !localTransform && (!frameTransform || (!child(frameTransform, 'off') && !child(frameTransform, 'ext')))) t.transformValid = true
  const result: XlsxDrawing = { ...t, source: source(owner, path, name, node, representation) }
  if (anchorTopLevel && representation === 'native' && (name === 'sp' || name === 'pic')) bindShape(result, node)
  if (name === 'grpSp') {
    const currentGroupStyle = parseGroupShapeProperties(spPr, theme, groupStyle)
    result.drawingStyle = currentGroupStyle
    const xfrm = child(spPr, 'xfrm'), ca = attrs(child(xfrm, 'chOff')), ce = attrs(child(xfrm, 'chExt'))
    const cx = finite(ca.x), cy = finite(ca.y), cw = finite(ce.cx), ch = finite(ce.cy)
    if (cx === undefined || cy === undefined || cw === undefined || ch === undefined || cw <= 0 || ch <= 0) { result.transformValid = false; return result }
    result.group = { off: { x: t.xEmu, y: t.yEmu }, ext: { width: t.widthEmu, height: t.heightEmu }, chOff: { x: cx, y: cy }, chExt: { width: cw, height: ch } }
    result.children = await parseObjects(pkg, owner, node, theme, path, depth + 1, representation, parentCarrier, false, selections, currentGroupStyle, math)
  } else if (name === 'sp' || name === 'cxnSp') {
    result.drawingGeometry = parseGeometry(spPr)
    result.drawingStyle = resolveDrawingStyle(spPr, child(node, 'style'), theme, name === 'cxnSp' ? { ...groupStyle, fill: { kind: 'none' } } : groupStyle)
    const body = child(node, 'txBody')
    if (body) result.textBody = parseTextBody(body, theme, undefined, textFontDefaults(child(node, 'style'), theme), undefined, math ? { math } : undefined)
    await imageFor(pkg, owner, node, result, selections)
  } else if (name === 'pic') await imageFor(pkg, owner, node, result, selections)
  else if (name === 'graphicFrame' || name === 'contentPart') {
    const control = name === 'graphicFrame' ? controlContent(pkg, child(child(node, 'graphic'), 'graphicData')) : undefined
    if (control) { result.content = control; return result }
    const palette = contentTheme(theme), adapters = contentAdapters(theme, pkg)
    const graphic = child(child(node, 'graphic'), 'graphicData')
    const carrier = name === 'contentPart' ? { ...(parentCarrier ? { '@attrs': attrs(parentCarrier) } : {}), contentPart: node } : graphic
    if (carrier || name === 'graphicFrame') {
      const direct = carrier ? await prepareDrawingContent(pkg, carrier, owner, palette, theme, adapters) : undefined
      const compatible = !direct && name === 'graphicFrame' ? await prepareCompatibleDrawingContent(pkg, node, owner, palette, theme, adapters) : undefined
      const prepared = direct ?? compatible?.content
      const reference = compatible?.reference ?? child(carrier, 'chart') ?? child(carrier, 'relIds') ?? child(carrier, 'contentPart')
      result.source.referenceId = attrs(reference).id ?? attrs(reference).dm
      const selected = compatible?.selections.at(-1)
      if (selected) {
        result.source.representation = selected.representation
        result.source.reason = selected.reason
        result.source.emptySelection = !prepared && orderedChildren(selected.node).every(([childName]) => childName === '#text')
      }
      if (prepared && reserveDrawingContent(pkg, prepared, owner, false)) {
        result.content = prepared
      }
      else if (t.widthEmu > 0 && t.heightEmu > 0) {
        const native = await parseObjects(pkg, owner, node, theme, `${path}/native`, depth, 'native', undefined, false, selections, groupStyle, math)
        if (native.length) {
          result.group = { off: { x: t.xEmu, y: t.yEmu }, ext: { width: t.widthEmu, height: t.heightEmu }, chOff: { x: 0, y: 0 }, chExt: { width: t.widthEmu, height: t.heightEmu } }
          result.children = native
        }
      }
      // A chart nothing could draw (unsupported type, no usable fallback) keeps a card.
      if (!result.content && !result.children?.length && !result.source.emptySelection && name === 'graphicFrame' && referencesChart(node)) {
        result.content = chartPlaceholder(node, prepared)
      }
    }
  }
  return result
}

async function parseObjects(pkg: OfficePackage, owner: string, container: XmlNode, theme: ThemeContext, path: string, depth = 0, representation: 'native' | 'choice' | 'fallback' = 'native', carrier?: XmlNode, anchorTopLevel = false, selections: Map<string, ImageSelection> = new Map(), groupStyle?: Partial<DrawingStyle>, math = false): Promise<XlsxDrawing[]> {
  const out: XlsxDrawing[] = []
  let index = 0
  for (const [name, node] of orderedChildren(container)) {
    if (name === '#text' || name === 'clientData') continue
    if (!['AlternateContent', 'sp', 'cxnSp', 'pic', 'grpSp', 'graphicFrame', 'contentPart', 'graphic', 'graphicData'].includes(name)) continue
    const treePath = `${path}/${name}[${index++}]`
    if (name === 'AlternateContent') {
      const selected = await selectedAlternative(pkg, owner, node, theme, 0, carrier)
      const branch = selected ? await parseObjects(pkg, owner, selected.branch, theme, treePath, depth, selected.mode, carrier, anchorTopLevel, selections, groupStyle, math) : []
      // The card replaces an unusable fallback picture and records why, beside its own reason.
      if (selected?.unusable) for (const drawing of branch) if (drawing.content?.kind === 'xlsxChart') drawing.source.reason = `chart-fallback-unusable: ${drawing.content.chart.unsupported}`
      const carry = (drawings: XlsxDrawing[]): void => { for (const drawing of drawings) { if (drawing.image) drawing.chartFallback = selected!.chartFallback; carry(drawing.children ?? []) } }
      if (selected?.chartFallback) carry(branch)
      const original = selected?.mode === 'fallback' ? chartChoiceFeature(node) ?? controlChoiceFeature(node) : undefined
      if (original) for (const drawing of branch) drawing.source.feature = original
      // A selected chart Choice keeps its usable fallback for a refusal once its data is read (spec 6.3).
      // The whole branch is the unit: every object it produced gives way together.
      const fallback = selected?.mode === 'choice' && !selected.unusable ? child(node, 'Fallback') : undefined
      const drawsChart = (drawings: XlsxDrawing[]): boolean => drawings.some(d => d.content?.kind === 'xlsxChart' || drawsChart(d.children ?? []))
      if (fallback && branch.length && drawsChart(branch) && !(await fallbackUnusable(pkg, owner, fallback))) {
        // A nested AlternateContent in this branch keeps its own wrapper, now under this one (inner first).
        const wrapper: FallbackWrapper = { members: [...branch], parse: () => parseObjects(pkg, owner, fallback, theme, treePath, depth, 'fallback', carrier, anchorTopLevel, selections, groupStyle) }
        adoptUnder(branch, wrapper)
      }
      // The saved picture stands for an equation: keep the equation Choice beside it, read on the side (no diagnostics, charges or shared image state).
      const equation = selected?.mode === 'fallback' && branch.length ? ommlChoice(node) : undefined
      if (equation) {
        const choice = await shadowParseAsync(pkg, () => parseObjects(pkg, owner, equation, theme, `${treePath}/choice`, depth, 'choice', carrier, anchorTopLevel, new Map(), groupStyle, true))
        // A Choice cut short (drawing budget, nesting limit) is kept empty and incomplete: it never replaces the picture.
        if (choice?.value.length) branch[0].mathAlternate = { choice: choice.complete ? choice.value : [], fallbackCount: branch.length, equations: choiceEquationCount(equation), ...(choice.complete ? {} : { incomplete: true as const }) }
      }
      out.push(...branch)
    } else if (name === 'graphic' || name === 'graphicData') {
      out.push(...await parseObjects(pkg, owner, node, theme, treePath, depth, representation, name === 'graphicData' ? node : carrier, anchorTopLevel, selections, groupStyle, math))
    } else if (['sp', 'cxnSp', 'pic', 'grpSp', 'graphicFrame', 'contentPart'].includes(name)) {
      const drawing = await parseObject(pkg, owner, name, node, theme, treePath, depth, representation, carrier, anchorTopLevel, selections, groupStyle, math)
      if (drawing) out.push(drawing)
    }
  }
  return out
}

/** Placement-only anchor records for the viewer's structural guards (S3.3), read
 * before and independently of content parsing; a top-level anchor wrapped in
 * mc:AlternateContent is counted unresolved, never assumed absent. */
function collectAnchorRecords(drawingRoot: XmlNode, owner: string, anchors: XlsxDrawingAnchors): void {
  let index = 0
  for (const [name, anchor] of orderedChildren(drawingRoot)) {
    if (name === 'AlternateContent') { anchors.unresolved++; continue }
    if (!ANCHOR_ELEMENTS.has(name)) continue
    const fields = (node: XmlNode | undefined) => node && Object.fromEntries(['col', 'row', 'colOff', 'rowOff'].map(key => [key, textOf(child(node, key))]))
    const record = anchorRecord(name, anchorId(owner, index++), {
      from: fields(child(anchor, 'from')), to: fields(child(anchor, 'to')), ext: child(anchor, 'ext') && attrs(child(anchor, 'ext')), pos: child(anchor, 'pos') && attrs(child(anchor, 'pos')),
    })
    if (record) anchors.records.push(record)
    else anchors.unresolved++
  }
}

/** Resolve each worksheet-owned drawing relationship and retain anchor order. `controls`: the sheet's slicers
 * and timelines, when the lazy pivots chunk resolved them (their frames then take the Choice, else the Fallback). */
export async function parseWorksheetDrawings(pkg: OfficePackage, sheet: XlsxSheet, worksheetPath: string, root: XmlNode, theme: ThemeContext, offsets?: AnchorOffsets, controls?: SheetControls): Promise<void> {
  const previous = controlsFor.get(pkg)
  if (controls) controlsFor.set(pkg, controls)
  else controlsFor.delete(pkg)
  try { await parseSheetDrawings(pkg, sheet, worksheetPath, root, theme, offsets) }
  finally {
    if (previous) controlsFor.set(pkg, previous)
    else controlsFor.delete(pkg)
  }
}

async function parseSheetDrawings(pkg: OfficePackage, sheet: XlsxSheet, worksheetPath: string, root: XmlNode, theme: ThemeContext, offsets?: AnchorOffsets): Promise<void> {
  const context = drawingPartContext(pkg), start = context.diagnostics.length
  const imageSelections = new Map<string, ImageSelection>()
  sheet.drawingCoverage = []
  const anchors: XlsxDrawingAnchors = sheet.drawingAnchors = { records: [], unresolved: 0 }
  const anchoredParts = new Set<string>()
  for (const drawingRef of getChildren(root, 'drawing')) {
    const id = attrs(drawingRef).id
    if (!id) { anchors.unresolved++; continue }
    const owner = await referencedPart(pkg, worksheetPath, id)
    if (!owner) { anchors.unresolved++; continue }
    let drawingRoot: XmlNode | undefined
    try { drawingRoot = await pkg.xmlOrdered(owner) }
    catch { anchors.unresolved++; contentDiagnostic(context, 'malformed-part', owner, undefined, { identity: id, reason: 'invalid-drawing-xml' }); continue }
    if (!drawingRoot) { anchors.unresolved++; continue }
    if (!anchoredParts.has(owner)) {
      anchoredParts.add(owner)
      // A well-formed part whose document element is not wsDr holds no readable anchors: unknown, not "none".
      if (rootLocalName((await pkg.text(owner)) ?? '') === DRAWING_ROOT) collectAnchorRecords(drawingRoot, owner, anchors)
      else anchors.unresolved++
    }
    // Resolve relationships through the shared cached optional-part path.
    await partRelationships(pkg, owner)
    let anchorIndex = 0
    for (const [name, anchor] of orderedChildren(drawingRoot)) {
      if (!['oneCellAnchor', 'twoCellAnchor', 'absoluteAnchor'].includes(name)) continue
      const anchorPath = `${name}[${anchorIndex++}]`
      const placement = anchorPlacement(sheet, name, anchor, offsets)
      if (!placement) {
        contentDiagnostic(context, 'unsupported-content', owner, name, { identity: anchorPath, reason: 'invalid-anchor' })
        sheet.drawingCoverage.push({ partPath: owner, treePath: anchorPath, element: name, feature: 'anchor', status: 'malformed', selectedRepresentation: 'none', representation: 'native', reason: 'invalid-anchor', scope: 'original', unit: 0 })
        continue
      }
      const objects = await parseObjects(pkg, owner, anchor, theme, anchorPath, 0, 'native', undefined, true, imageSelections)
      if (!objects.length) {
        const exhausted = context.nodes >= DOCUMENT_DRAWING_NODE_LIMIT && context.diagnostics.some(issue => issue.kind === 'node-budget' && issue.reason === 'document-budget')
        const selected = await Promise.all(getChildren(anchor, 'AlternateContent').map(alternate => selectedAlternative(pkg, owner, alternate, theme, 0)))
        const blank = selected.find(choice => choice && orderedChildren(choice.branch).every(([childName]) => childName === '#text'))
        sheet.drawingCoverage.push({ partPath: owner, treePath: anchorPath, element: name,
          feature: blank ? 'empty-choice' : 'anchor', status: blank ? blank.mode === 'fallback' ? 'fallback' : 'native' : 'unsupported', selectedRepresentation: blank ? 'blank' : 'none',
          representation: blank?.mode ?? 'native', reason: blank ? 'Selected empty compatibility branch' : exhausted ? 'document-budget' : 'No selected drawing object',
          limit: exhausted ? DOCUMENT_DRAWING_NODE_LIMIT : undefined, scope: 'original', unit: 0 })
      }
      // The anchor places each top-level object; a group's own frame becomes the anchor's.
      const place = (object: XlsxDrawing): void => {
        Object.assign(object, placement)
        if (object.source.element === 'contentPart') object.transformValid = true
        if (object.group) { object.group.off = { x: placement.xEmu, y: placement.yEmu }; object.group.ext = { width: placement.widthEmu, height: placement.heightEmu } }
      }
      for (const [objectIndex, object] of objects.entries()) {
        place(object)
        // The equation Choice stands where its saved picture does.
        for (const shape of object.mathAlternate?.choice ?? []) place(shape)
        for (let wrapper = innermostWrapper.get(object); wrapper; wrapper = wrapper.parent) wrapper.placement = placement
        ;(sheet.drawings ??= []).push(object)
        sheet.drawingCoverage.push(...xlsxNodeCoverage(object, 0, objectIndex === 0 ? 'original' : 'descendant'))
      }
    }
  }
  for (const legacyRef of getChildren(root, 'legacyDrawing')) {
    const id = attrs(legacyRef)['r:id'] ?? attrs(legacyRef).id
    if (!id) continue
    const owner = await referencedPart(pkg, worksheetPath, id)
    if (!owner) continue
    let vmlRoot: XmlNode | undefined
    try { vmlRoot = await pkg.xmlOrdered(owner) }
    catch { continue }
    if (!vmlRoot) continue
    bindButtons(sheet, vmlRoot)
    let container
    try {
      container = parseVmlContainer(vmlRoot)
    } catch (err) {
      const candidate = {
        kind: 'malformed-vml-container' as const,
        partPath: owner,
        feature: 'vml-wordart',
        identity: 'legacyDrawing',
        sourcePath: 'legacyDrawing',
        message: err instanceof Error ? err.message : String(err),
      }
      if (!context.diagnostics.some(e => e.kind === candidate.kind && e.partPath === candidate.partPath && e.sourcePath === candidate.sourcePath)) {
        context.diagnostics.push(candidate)
      }
      continue
    }
    if (container.nodes.length > 0 || (container.diagnostics && container.diagnostics.length > 0)) {
      pushVmlXlsxDiagnostics(container.nodes, container.diagnostics, context, owner)
    }
    for (const vmlNode of container.nodes) {
      const object = vmlNodeToXlsx(vmlNode, owner)
      if (object) {
        const pushWithDescendants = (n: XlsxDrawing): void => {
          ;(sheet.drawings ??= []).push(n)
          // Children are retained hierarchically; drawings list holds top-level nodes only.
        }
        // Top-level nodes only; children stay hierarchical for composed paint.
        pushWithDescendants(object)
      }
    }
  }
  sheet.drawingDiagnostics = context.diagnostics.slice(start)
  // A cached relationship failure may have been recorded on an earlier sheet.
  // Match by both owner part and selected relationship, so an identical rId in
  // another drawing part cannot inherit this failure.
  for (const issue of context.diagnostics) {
    if (attemptedMalformedRelationshipIssue(pkg, issue)) continue
    const affected = sheet.drawingCoverage.filter(entry => coverageIssueMatchesEntry(issue, entry))
    if (issue.kind === 'malformed-part' && issue.feature === 'image') for (const entry of sheet.drawingCoverage) {
      if (!entry.referenceId || affected.includes(entry) || entry.element === 'graphicFrame' || entry.element === 'contentPart') continue
      const relation = (await partRelationships(pkg, entry.partPath)).get(entry.referenceId)
      if (relation?.path === issue.partPath) affected.push(entry)
    }
    if (affected.length && ['missing-part', 'malformed-part', 'external-reference', 'unsupported-content', 'content-cycle', 'content-depth', 'group-depth'].includes(issue.kind)) {
      for (const entry of affected) {
        if (issue.kind === 'missing-part' || issue.kind === 'malformed-part') entry.status = 'malformed'
        else if (issue.kind === 'external-reference') entry.status = 'unsupported'
        entry.reason = issue.reason ?? issue.message
        entry.limit = issue.limit
        if ((entry.element === 'contentPart' || entry.element === 'graphicFrame') && entry.selectedRepresentation !== 'raster-fallback' && !sheet.drawings?.some(drawing => drawing.source.treePath === entry.treePath && drawing.content)) entry.selectedRepresentation = 'none'
      }
      continue
    }
    if (!sheet.drawingDiagnostics.includes(issue)) continue
    if (issue.kind === 'node-budget' && issue.reason === 'document-budget' && sheet.drawingCoverage.some(entry => entry.partPath === issue.partPath && entry.reason === 'document-budget' && entry.limit === issue.limit)) continue
    if (sheet.drawingCoverage.some(entry => entry.partPath === issue.partPath && entry.treePath === (issue.sourcePath ?? issue.identity) && (entry.feature ?? entry.element) === (issue.feature ?? issue.kind) && entry.reason === (issue.reason ?? issue.message))) continue
    sheet.drawingCoverage.push({ partPath: issue.partPath, treePath: issue.sourcePath ?? issue.identity ?? issue.partPath, element: issue.kind,
      id: issue.identity, feature: issue.feature ?? issue.kind, status: issue.kind === 'missing-part' || issue.kind === 'malformed-part' ? 'malformed' : 'unsupported', selectedRepresentation: 'none',
      representation: 'native', reason: issue.reason ?? issue.message, scope: 'diagnostic', unit: 0, limit: issue.limit })
  }
  sheet.drawingTheme = theme
}

/** A raster's pixel size from its header (PNG, GIF or JPEG), or undefined when it cannot be read. */
function rasterSize(bytes: Uint8Array): { width: number; height: number } | undefined {
  const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength)
  const ok = (width: number, height: number) => width > 0 && height > 0 ? { width, height } : undefined
  if (bytes.length >= 24 && bytes[0] === 0x89 && bytes[1] === 0x50) return ok(view.getUint32(16), view.getUint32(20))
  if (bytes.length >= 10 && bytes[0] === 0x47 && bytes[1] === 0x49) return ok(view.getUint16(6, true), view.getUint16(8, true))
  if (bytes.length >= 4 && bytes[0] === 0xff && bytes[1] === 0xd8) {
    for (let at = 2; at + 9 <= bytes.length;) {
      if (bytes[at] !== 0xff) return undefined
      const kind = bytes[at + 1]!, length = view.getUint16(at + 2)
      if (kind >= 0xc0 && kind <= 0xcf && kind !== 0xc4 && kind !== 0xc8 && kind !== 0xcc) return ok(view.getUint16(at + 7), view.getUint16(at + 5))
      if (length < 2) return undefined
      at += 2 + length
    }
  }
  return undefined
}

/** Column and row starts per sheet, shared between calls of `placeCellPicture`. */
export type CellPictureEdges = Map<XlsxSheet, { xs: number[]; ys: number[] }>

/**
 * A picture saved inside a cell (a Python plot returned as an Excel value), as a picture drawing over that cell: the
 * whole picture, in its own proportions, centred in the cell's box (the merge's box when the cell starts one). It goes
 * through the same decode and paint path as any worksheet picture. Nothing is added when the box is empty or the
 * picture's size cannot be read.
 */
export function placeCellPicture(sheet: XlsxSheet, row: number, col: number, ref: string, image: { part: string; data: Uint8Array; mime: string }, edges?: CellPictureEdges): boolean {
  if (!Number.isSafeInteger(row) || !Number.isSafeInteger(col) || row < 0 || col < 0 || row >= MAX_ROWS || col >= MAX_COLS) return false
  const size = rasterSize(image.data)
  if (!size) return false
  const merge = sheet.mergeRanges.find(range => range.minRow === row && range.minCol === col)
  const lastRow = Math.min(MAX_ROWS - 1, merge?.maxRow ?? row), lastCol = Math.min(MAX_COLS - 1, merge?.maxCol ?? col)
  // With a shared `edges`, a sheet's column and row starts are worked out once for all its pictures, not once each.
  let known = edges?.get(sheet)
  if (!known || known.xs.length <= lastCol + 1 || known.ys.length <= lastRow + 1) {
    known = { xs: prefixes(sheet, 'col', edges ? Math.max(lastCol + 1, (known?.xs.length ?? 0) * 2) : lastCol + 1), ys: prefixes(sheet, 'row', edges ? Math.max(lastRow + 1, (known?.ys.length ?? 0) * 2) : lastRow + 1) }
    edges?.set(sheet, known)
  }
  const { xs, ys } = known
  // One pixel in from each edge, so the cell's grid lines stay visible.
  const x = xs[col]! + 1, y = ys[row]! + 1, width = (xs[lastCol + 1] ?? x) - x - 1, height = (ys[lastRow + 1] ?? y) - y - 1
  if (!(width > 0 && height > 0)) return false
  const scale = Math.min(width / size.width, height / size.height)
  const w = size.width * scale, h = size.height * scale
  // The picture belongs to its cell, and is recorded as anchored there: the viewer's sort and filter guards read
  // these records, not the drawings, to know which rows and columns an operation may not move.
  sheet.drawingAnchors ??= { records: [], unresolved: 0 }
  sheet.drawingAnchors.records.push({ id: `python/${ref}`, kind: 'twoCell', from: { col, row, colOffEmu: 0, rowOffEmu: 0 }, to: { col: lastCol + 1, row: lastRow + 1, colOffEmu: 0, rowOffEmu: 0 } })
  sheet.drawingMarkers ??= { maxCol: 0, maxRow: 0 }
  sheet.drawingMarkers.maxCol = Math.max(sheet.drawingMarkers.maxCol, lastCol + 1)
  sheet.drawingMarkers.maxRow = Math.max(sheet.drawingMarkers.maxRow, lastRow + 1)
  ;(sheet.drawings ??= []).push({
    source: { partPath: image.part, treePath: `python/${ref}`, element: 'pythonCellPicture', representation: 'native' },
    xEmu: (x + (width - w) / 2) * EMU, yEmu: (y + (height - h) / 2) * EMU, widthEmu: w * EMU, heightEmu: h * EMU, transformValid: true,
    image: { data: image.data, mime: image.mime, partPath: image.part, pathHint: image.part, hasRaster: true },
  })
  return true
}

export { collectXlsxImages } from './drawingImages'
