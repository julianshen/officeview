/** Package-scoped drawing traversal state. Cached source XML is theme-independent. */
import { attrs, getChildren, orderedChildren, type XmlNode } from '../core/xml'
import type { ChartDocumentContext } from '../charts/context'
import type { OfficePackage } from '../core/zip'

export const CONTENT_REFERENCE_DEPTH = 32
export const DRAWING_GROUP_DEPTH = 64
export const DOCUMENT_DRAWING_NODE_LIMIT = 10000
export interface ContentDiagnostic {
  kind: 'missing-part' | 'malformed-part' | 'external-reference' | 'content-cycle' | 'content-depth' | 'group-depth' | 'node-budget' | 'unsupported-content' | 'unsupported-fill' | 'unsupported-effect' | 'unsupported-line' | 'malformed-vml-container' | 'unsupported-geometry'
  message: string
  partPath: string
  feature?: string
  /** Relationship ID or resolved part which led to this branch. */
  identity?: string
  /** Structural VML source path (distinct per node/group/pict occurrence); authored ID stays in identity. */
  sourcePath?: string
  /** Source part whose relationship selected this target, when partPath names the target. */
  ownerPartPath?: string
  /** Relationship on the original drawing owner that selected this content chain. */
  sourceReferenceId?: string
  reason?: string
  limit?: number
}
export interface DrawingPartContext {
  nodes: number
  diagnostics: ContentDiagnostic[]
  coverage: { loaded: number; repeated: number; fallbacks: number }
  relationships: Map<string, Promise<Map<string, { path?: string; external: boolean; type?: string }>>>
  relationshipNodes: Map<string, Promise<XmlNode[]>>
  placements: Set<string>
  /** The document chart context (charts/context.ts), set once per parse. */
  chart?: ChartDocumentContext
  /**
   * The drawing nodes every shadow parse (`shadowParse`) of the document has charged, held against its own
   * `DOCUMENT_DRAWING_NODE_LIMIT`: what the document keeps on the side is bounded too, apart from its own budget.
   */
  shadowNodes?: number
  /** How many times `reserveDrawingNode` refused a node: a parse that saw it rise was cut short. */
  nodeRefusals?: number
  /** A shadow parse is running: one inside it (an equation alternate nested in a Choice) does not run. */
  shadowing?: boolean
}
const contexts = new WeakMap<OfficePackage, DrawingPartContext>()
export function drawingPartContext(pkg: OfficePackage): DrawingPartContext {
  let context = contexts.get(pkg)
  if (!context) {
    context = { nodes: 0, diagnostics: [], coverage: { loaded: 0, repeated: 0, fallbacks: 0 }, relationships: new Map(), relationshipNodes: new Map(), placements: new Set() }
    contexts.set(pkg, context)
  }
  return context
}
/** End a parse: drop the package's parse-time reads (relationship maps and trees, placements, chart context). The
 * counters and the diagnostics list stay: the list holds the same objects the parsed document already owns. */
export function dropDrawingPartReads(pkg: OfficePackage): void {
  const context = contexts.get(pkg)
  if (!context) return
  context.relationships.clear()
  context.relationshipNodes.clear()
  context.placements.clear()
  context.chart = undefined
}
export function contentDiagnostic(context: DrawingPartContext, kind: ContentDiagnostic['kind'], partPath: string, feature?: string, details: Pick<ContentDiagnostic, 'identity' | 'reason' | 'limit' | 'ownerPartPath' | 'sourceReferenceId' | 'sourcePath'> & { message?: string } = {}): void {
  // A chart diagnostic carries its human reason in the message (spec 6.6); others keep the generic text.
  context.diagnostics.push({ kind, partPath, feature, ...details, message: details.message ?? `Drawing content ${kind}${feature ? `: ${feature}` : ''}` })
}
/** Diagnostics that say a parse stopped before reading everything (a budget or a nesting limit). */
const TRUNCATION_KINDS: ReadonlySet<ContentDiagnostic['kind']> = new Set(['node-budget', 'group-depth', 'content-depth'])
/**
 * Starts a shadow parse: it charges the document's shadow budget instead of its own, and the returned function puts
 * back what the parse charged to the document's drawing context (nodes, diagnostics, coverage counters, placements),
 * keeps the shadow charge, and says whether the parse was cut short (a refused node or a truncation diagnostic).
 */
function shadowPoint(pkg: OfficePackage): () => boolean {
  const context = drawingPartContext(pkg)
  const nodes = context.nodes, diagnostics = context.diagnostics.length, coverage = { ...context.coverage }, placements = new Set(context.placements)
  const refusals = context.nodeRefusals ?? 0
  context.nodes = context.shadowNodes ?? 0
  context.shadowing = true
  return () => {
    context.shadowing = false
    const truncated = (context.nodeRefusals ?? 0) !== refusals || context.diagnostics.slice(diagnostics).some(issue => TRUNCATION_KINDS.has(issue.kind))
    context.shadowNodes = context.nodes
    context.nodes = nodes
    context.diagnostics.length = diagnostics
    Object.assign(context.coverage, coverage)
    for (const path of context.placements) if (!placements.has(path)) context.placements.delete(path)
    return truncated
  }
}
/**
 * A shadow parse's result, and whether it read everything (`complete`); undefined when none ran: the shadow budget was
 * already spent, or another shadow parse is running (a nested one would charge a budget the outer one then overwrites;
 * an outer Choice holding a nested equation it did not read is never selected anyway, math-alternates).
 */
export type ShadowParse<T> = { value: T; complete: boolean } | undefined
const shadowSpent = (pkg: OfficePackage) => { const context = drawingPartContext(pkg); return !!context.shadowing || (context.shadowNodes ?? 0) >= DOCUMENT_DRAWING_NODE_LIMIT }
/**
 * Runs a parse whose result is kept on the side: it leaves no charge, diagnostic or counter in the document's drawing
 * context. Its nodes are charged to the document's shadow budget (`shadowNodes`, one `DOCUMENT_DRAWING_NODE_LIMIT`
 * for all shadow parses together); once that is spent, or while another shadow parse runs, none runs.
 */
export function shadowParse<T>(pkg: OfficePackage, parse: () => T): ShadowParse<T> {
  if (shadowSpent(pkg)) return undefined
  const finish = shadowPoint(pkg)
  let value: T, truncated = true
  try { value = parse() } finally { truncated = finish() }
  return { value, complete: !truncated }
}
export async function shadowParseAsync<T>(pkg: OfficePackage, parse: () => Promise<T>): Promise<ShadowParse<T>> {
  if (shadowSpent(pkg)) return undefined
  const finish = shadowPoint(pkg)
  let value: T, truncated = true
  try { value = await parse() } finally { truncated = finish() }
  return { value, complete: !truncated }
}
export function reserveDrawingNode(context: DrawingPartContext, partPath: string): boolean {
  if (context.nodes >= DOCUMENT_DRAWING_NODE_LIMIT) {
    context.nodeRefusals = (context.nodeRefusals ?? 0) + 1
    if (!context.diagnostics.some(issue => issue.kind === 'node-budget' && issue.reason === 'document-budget')) contentDiagnostic(context, 'node-budget', partPath, undefined, { reason: 'document-budget', limit: DOCUMENT_DRAWING_NODE_LIMIT })
    return false
  }
  context.nodes++
  return true
}
export function resolvePartTarget(owner: string, target: string): string {
  const bits = target.startsWith('/') ? [] : owner.split('/').slice(0, -1)
  for (const bit of target.split('/')) {
    if (bit === '..') bits.pop()
    else if (bit && bit !== '.') bits.push(bit)
  }
  return bits.join('/')
}
/** Optional owner relationships are read once and fail as a diagnosed branch. */
export function partRelationshipNodes(pkg: OfficePackage, owner: string): Promise<XmlNode[]> {
  const context = drawingPartContext(pkg)
  let pending = context.relationshipNodes.get(owner)
  if (!pending) {
    pending = (async () => {
      const slash = owner.lastIndexOf('/')
      const path = `${slash < 0 ? '' : owner.slice(0, slash) + '/'}_rels/${owner.slice(slash + 1)}.rels`
      try { return getChildren(await pkg.xmlOrdered(path), 'Relationship') }
      catch { contentDiagnostic(context, 'malformed-part', path, undefined, { identity: owner, reason: 'invalid-relationship-xml' }); return [] }
    })()
    context.relationshipNodes.set(owner, pending)
  }
  return pending
}
export function partRelationships(pkg: OfficePackage, owner: string): Promise<Map<string, { path?: string; external: boolean; type?: string }>> {
  const context = drawingPartContext(pkg)
  let pending = context.relationships.get(owner)
  if (!pending) {
    pending = (async () => {
      const out = new Map<string, { path?: string; external: boolean; type?: string }>()
      for (const node of await partRelationshipNodes(pkg, owner)) {
        const a = attrs(node), external = a.TargetMode === 'External'
        if (a.Id && a.Target) out.set(a.Id, { path: external ? undefined : resolvePartTarget(owner, a.Target), external, type: a.Type })
      }
      return out
    })()
    context.relationships.set(owner, pending)
  }
  return pending
}
export async function referencedPart(pkg: OfficePackage, owner: string, id: string): Promise<string | undefined> {
  const rel = (await partRelationships(pkg, owner)).get(id), context = drawingPartContext(pkg)
  if (rel?.external) { contentDiagnostic(context, 'external-reference', owner, id, { identity: id, reason: 'external-relationship' }); return undefined }
  if (!rel?.path || !pkg.has(rel.path)) { contentDiagnostic(context, 'missing-part', owner, id, { identity: id, reason: rel?.path ? 'part-not-found' : 'relationship-not-found' }); return undefined }
  return rel.path
}
/** Iterative DFS retains source order and avoids recursive XML-stack exhaustion. */
export function contentDescendants(node: XmlNode | undefined, tag: string): XmlNode[] {
  const out: XmlNode[] = [], pending = [...orderedChildren(node)].reverse()
  while (pending.length) {
    const [name, child] = pending.pop()!
    if (name === tag) out.push(child)
    const children = orderedChildren(child)
    for (let i = children.length - 1; i >= 0; i--) if (children[i][0] !== '#text') pending.push(children[i])
  }
  return out
}
