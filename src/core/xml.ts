/**
 * Thin, forgiving XML helpers built on fast-xml-parser. OOXML namespaces
 * (w:, a:, p:, c:) are handled by stripping prefixes so lookups are
 * namespace-agnostic.
 */
import { XMLParser, XMLValidator } from 'fast-xml-parser'

export type XmlValue = string | number | boolean | null
export interface XmlAttrs extends Record<string, string> {}
export interface XmlNode {
  '@attrs'?: XmlAttrs
  '#text'?: string
  [k: string]: XmlValue | XmlAttrs | XmlNode | XmlNode[] | undefined
}

// Keys fast-xml-parser reserves.
const ATTRS = '@attrs'
const TEXT = '#text'

function isValidXmlScalar(cp: number): boolean {
  if (cp === 0x9 || cp === 0xA || cp === 0xD) return true
  if (cp >= 0x20 && cp <= 0xD7FF) return true
  if (cp >= 0xE000 && cp <= 0xFFFD) return true
  if (cp >= 0x10000 && cp <= 0x10FFFF) return true
  return false
}

/** Comment, CDATA and processing-instruction openers with their terminators. */
const SKIPPED: readonly (readonly [open: string, close: string])[] = [['<!--', '-->'], ['<![CDATA[', ']]>'], ['<?', '?>']]

/**
 * `xml` without its comments, CDATA sections and processing instructions. An opener with no terminator after it is
 * kept, and scanning goes on from the next character. Each terminator's next position is remembered, so a text of
 * many unterminated openers costs one search per terminator instead of one per opener.
 */
function withoutSkippedSections(xml: string): string {
  const next = SKIPPED.map(() => ({ from: -1, at: -1 }))
  const closeAt = (k: number, from: number): number => {
    const memo = next[k]
    // A search from `memo.from` found the first terminator at or after it; it still answers a later `from` while
    // that terminator is not behind it, and "none" stays "none".
    if (memo.from < 0 || from < memo.from || (memo.at >= 0 && memo.at < from)) {
      memo.from = from
      memo.at = xml.indexOf(SKIPPED[k][1], from)
    }
    return memo.at
  }
  let out = '', kept = 0, i = xml.indexOf('<')
  while (i >= 0) {
    const k = SKIPPED.findIndex(([open]) => xml.startsWith(open, i))
    const end = k < 0 ? -1 : closeAt(k, i + SKIPPED[k][0].length)
    if (end < 0) { i = xml.indexOf('<', i + 1); continue }
    out += xml.slice(kept, i)
    kept = end + SKIPPED[k][1].length
    i = xml.indexOf('<', kept)
  }
  return out + xml.slice(kept)
}

function validateNumericReferences(xml: string): void {
  // Skip ref-looking content inside CDATA, comments, and PI
  const sanitized = withoutSkippedSections(xml)
  const regex = /&#(?:([0-9]+)|[xX]([0-9a-fA-F]+));/g
  let match: RegExpExecArray | null
  while ((match = regex.exec(sanitized)) !== null) {
    const cp = match[1] !== undefined ? parseInt(match[1], 10) : parseInt(match[2], 16)
    if (Number.isNaN(cp) || !isValidXmlScalar(cp)) {
      throw new Error(`Invalid XML numeric character reference: ${match[0]} (U+${cp.toString(16).toUpperCase()})`)
    }
  }
}

// Installed fast-xml-parser runtime accepts an empty named-entity object
// (enabling numeric character reference decoding while keeping HTML aliases off),
// while TypeScript declarations type htmlEntities as boolean; tests pin this behavior.
const parser = new XMLParser({
  ignoreAttributes: false,
  attributeNamePrefix: '',
  attributesGroupName: '@attrs',
  parseAttributeValue: false,
  parseTagValue: false,
  trimValues: false,
  processEntities: true,
  htmlEntities: {} as unknown as boolean,
});

// Same options, but siblings (including text segments) stay in document
// order. ODF mixes bare text with inline elements (<p>hello <span>bold</span>
// world</p>), and the default parser joins those segments into one string,
// destroying run order. ODF content is parsed with this; OOXML keeps the
// default parser (w:t elements already carry order).
// Quirk: in preserveOrder mode fast-xml-parser groups attributes under ':@'
// instead of the configured attributesGroupName.
const orderedParser = new XMLParser({
  ignoreAttributes: false,
  attributeNamePrefix: '',
  attributesGroupName: '@attrs',
  parseAttributeValue: false,
  parseTagValue: false,
  trimValues: false,
  processEntities: true,
  preserveOrder: true,
  htmlEntities: {} as unknown as boolean,
})

/**
 * Per-node side data held on the node itself under a non-enumerable symbol, so it stays out of keys, spreads, JSON and
 * structural equality, and is freed with the node. Not a WeakMap: an entry's value holds the node's children, which are
 * keys of the same tables, and V8 marks such chained WeakMap entries in repeated passes; a full GC of a large parse
 * spent seconds there.
 */
class NodeSlot<T> {
  private readonly key: symbol
  constructor(name: string) { this.key = Symbol(name) }
  get(node: XmlNode): T | undefined { return (node as unknown as Record<symbol, T | undefined>)[this.key] }
  has(node: XmlNode): boolean { return Object.prototype.hasOwnProperty.call(node, this.key) }
  set(node: XmlNode, value: T): void { Object.defineProperty(node, this.key, { value, writable: true, configurable: true, enumerable: false }) }
}

/** The document element before normalization strips its name and namespace declarations. */
interface RootEvidence { name: string; uri?: string; collision: boolean }
const documentElement = new NodeSlot<RootEvidence>('documentElement')
export function xmlRoot(node: XmlNode): Readonly<RootEvidence> | undefined { return documentElement.get(node) }

/** Document-order children per node, populated only by parseXmlOrdered. */
const orderMap = new NodeSlot<Array<[string, XmlNode]>>('order')
/** In-scope namespace bindings, kept out of the normalized/serialized node. */
const namespaceMap = new NodeSlot<ReadonlyMap<string, string>>('namespaces')
/** Namespace URI of the element itself (distinct from namespaces merely in scope). */
const elementNamespaceMap = new NodeSlot<string | undefined>('elementNamespace')
/** Own namespace of normalized child elements, including text-only scalar nodes. */
const childNamespaceMap = new NodeSlot<ReadonlyMap<string, readonly (string | undefined)[]>>('childNamespaces')
/** Namespace URI of each element built by parseXmlOrdered (its own prefix resolved in its own scope). */
const orderedElementNamespaceMap = new NodeSlot<string | undefined>('orderedElementNamespace')
/** Namespace-sensitive child lists, retained only for worksheet roots with sparkline extensions and that extLst subtree. */
const namespaceChildrenMap = new NodeSlot<ReadonlyMap<string, readonly XmlNode[]>>('namespaceChildren')

function withNamespaces(parent: ReadonlyMap<string, string>, raw: unknown): ReadonlyMap<string, string> {
  if (!raw || typeof raw !== 'object') return parent
  let local: Map<string, string> | undefined
  for (const [key, value] of Object.entries(raw as Record<string, unknown>)) {
    if (key !== 'xmlns' && !key.startsWith('xmlns:')) continue
    local ??= new Map(parent)
    local.set(key === 'xmlns' ? '' : key.slice(6), String(value))
  }
  return local ?? parent
}

/** Registers a node built outside fast-xml-parser (the bounded chart tree) with its document order and namespaces. */
export function registerOrdered(node: XmlNode, ordered: Array<[string, XmlNode]>, namespaces: ReadonlyMap<string, string>): XmlNode {
  orderMap.set(node, ordered)
  namespaceMap.set(node, namespaces)
  return node
}

/** Registers namespace metadata for a compact XML node assembled by a streaming reader. */
export function registerNamespaceAware(node: XmlNode, elementUri: string | undefined, namespaces: ReadonlyMap<string, string>, children: ReadonlyMap<string, readonly XmlNode[]>): XmlNode {
  elementNamespaceMap.set(node, elementUri)
  namespaceMap.set(node, namespaces)
  const childNamespaces = new Map<string, readonly (string | undefined)[]>()
  for (const [name, nodes] of children) childNamespaces.set(name, nodes.map(elementNamespaceUri))
  childNamespaceMap.set(node, childNamespaces)
  namespaceChildrenMap.set(node, children)
  return node
}

/** The in-scope namespace bindings of an ordered node. */
export function namespaceScope(node: XmlNode | undefined): ReadonlyMap<string, string> | undefined {
  return node ? namespaceMap.get(node) : undefined
}

/** Resolve a prefix used by MC Requires at this node, honoring local shadowing. */
export function namespaceUri(node: XmlNode | undefined, prefix: string): string | undefined {
  return node ? namespaceMap.get(node)?.get(prefix) : undefined
}

/** Resolve the namespace URI of a normalized element after prefix stripping. */
export function elementNamespaceUri(node: XmlNode | undefined): string | undefined {
  return node ? elementNamespaceMap.get(node) : undefined
}

/** The namespace URI of an element built by parseXmlOrdered; undefined for nodes from any other reader, or unbound. */
export function orderedElementNamespaceUri(node: XmlNode | undefined): string | undefined {
  return node ? orderedElementNamespaceMap.get(node) : undefined
}

function stripPrefix(k: string): string {
  return k.includes(':') ? k.slice(k.indexOf(':') + 1) : k
}

// Ordered readers normally strip prefixes. Keep collision evidence so callers
// requiring an unqualified attribute can reject ambiguous names in either order.
const qualifiedKeys = new WeakMap<XmlAttrs, Map<string, string>>()
export function hasQualifiedAttribute(node: XmlNode, key: string): boolean {
  return qualifiedKeys.get(attrs(node))?.has(key) ?? false
}

/** Namespace of a qualified attribute, resolved at its own element. */
export function orderedAttributeNamespaceUri(node: XmlNode, key: string): string | undefined {
  const prefix = qualifiedKeys.get(attrs(node))?.get(key)
  return prefix ? namespaceUri(node, prefix) : undefined
}

function collectOrderedAttrs(out: Record<string, string>, v: unknown): void {
  if (!v || typeof v !== 'object') return
  for (const [ak, av] of Object.entries(v as Record<string, unknown>)) {
    const stripped = stripPrefix(ak)
    if (stripped === 'xmlns' || ak.startsWith('xmlns')) continue
    if (ak !== stripped) {
      let keys = qualifiedKeys.get(out)
      if (!keys) qualifiedKeys.set(out, keys = new Map())
      keys.set(stripped, ak.slice(0, ak.indexOf(':')))
    }
    out[stripped] = String(av as XmlValue)
  }
}

/**
 * Normalize one preserveOrder value (always an array of single-key entries
 * for elements) into the shared XmlNode shape, recording sibling order.
 */
function buildOrdered(entries: unknown[], inherited: ReadonlyMap<string, string> = new Map()): XmlNode {
  const node: Record<string, unknown> = {}
  const attrs: Record<string, string> = {}
  const ordered: Array<[string, XmlNode]> = []
  const grouped = new Map<string, XmlNode[]>()
  const push = (name: string, child: XmlNode): void => {
    const list = grouped.get(name) ?? []
    list.push(child)
    grouped.set(name, list)
    ordered.push([name, child])
  }
  // In preserveOrder mode each tag and its ':@' attributes arrive paired in
  // one entry ({tag: [...], ':@': {...}}), so ':@' always belongs to the most
  // recently pushed sibling — never to the accumulating parent.
  let last: XmlNode | undefined
  for (const entry of entries) {
    if (!entry || typeof entry !== 'object' || Array.isArray(entry)) continue
    for (const [k, v] of Object.entries(entry as Record<string, unknown>)) {
      if (k === ':@') {
        collectOrderedAttrs((last?.[ATTRS] as Record<string, string> | undefined) ?? attrs, v)
        continue
      }
      if (k.startsWith('?')) continue // ?xml prolog
      const nk = stripPrefix(k)
      if (nk === '#text') {
        const text = String(v ?? '')
        node[TEXT] = ((node[TEXT] as string) ?? '') + text
        // segments stay out of `grouped` so the merged string above survives
        if (text.length > 0) ordered.push(['#text', { [ATTRS]: {}, [TEXT]: text }])
        continue
      }
      if (!Array.isArray(v)) continue
      const scope = withNamespaces(inherited, (entry as Record<string, unknown>)[':@'])
      const child = buildOrdered(v as unknown[], scope)
      orderedElementNamespaceMap.set(child, scope.get(k.includes(':') ? k.slice(0, k.indexOf(':')) : ''))
      push(nk, child)
      last = child
    }
  }
  for (const [name, list] of grouped) node[name] = list.length === 1 ? list[0] : list
  node[ATTRS] = attrs
  const result = node as XmlNode
  orderMap.set(result, ordered)
  namespaceMap.set(result, inherited)
  return result
}

/** Parse XML keeping document order (see orderedParser). Throws on malformed input. */
export function parseXmlOrdered(xml: string): XmlNode {
  if (xml.charCodeAt(0) === 0xfeff) xml = xml.slice(1)
  validateNumericReferences(xml)
  const check = XMLValidator.validate(xml)
  if (check !== true) {
    throw new Error(`XML validation failed: ${JSON.stringify(check)}`)
  }
  const parsed = orderedParser.parse(xml) as Array<Record<string, unknown>>
  if (!Array.isArray(parsed)) throw new Error('Unexpected XML root shape')
  for (const entry of parsed) {
    for (const [k, v] of Object.entries(entry)) {
      if (k.startsWith('?')) continue
      if (!Array.isArray(v)) continue
      const rootNode = buildOrdered(v as unknown[], withNamespaces(new Map(), entry[':@']))
      collectOrderedAttrs(rootNode[ATTRS] as Record<string, string>, entry[':@'])
      return rootNode
    }
  }
  throw new Error('Unexpected XML root shape')
}

/**
 * Document-order [name, child] pairs for a node parsed with parseXmlOrdered
 * (whitespace-only text segments included — callers filter). Falls back to
 * elementChildren order for nodes from the default parser.
 */
export function orderedChildren(node: XmlNode | undefined): Array<[string, XmlNode]> {
  if (!node) return []
  const ordered = orderMap.get(node)
  if (ordered) return ordered
  const out: Array<[string, XmlNode]> = []
  const direct = node[TEXT]
  if (typeof direct === 'string' && direct.length > 0) out.push(['#text', { [ATTRS]: {}, [TEXT]: direct }])
  out.push(...elementChildren(node))
  return out
}

/**
 * Normalize:
 *  - lift the parser's '@attrs' group into our attrs record, stripping
 *    namespace prefixes from attribute names
 *  - strip namespace prefixes from element names ("w:p" -> "p")
 */
type NamespaceTracking = false | 'root' | 'subtree' | 'choices'
function normalize(node: unknown, inherited: ReadonlyMap<string, string>, elementName: string, namespaceAware: NamespaceTracking, root: RootEvidence): XmlNode | XmlNode[] | XmlValue | undefined {
  if (Array.isArray(node)) return node.map(value => normalize(value, inherited, elementName, namespaceAware, root)) as XmlNode[]
  if (node === null || node === undefined) return undefined
  if (typeof node !== 'object') return node as XmlValue
  const src = node as Record<string, unknown>
  const local = withNamespaces(inherited, src['@attrs'])
  const out: Record<string, unknown> = {}
  const attrs: Record<string, string> = {}
  const childNamespaces = namespaceAware === 'subtree' ? new Map<string, Array<string | undefined>>() : undefined
  const namespaceChildren = namespaceAware === 'subtree' ? new Map<string, XmlNode[]>() : undefined
  for (const [k, v] of Object.entries(src)) {
    if (k === '@attrs' && v && typeof v === 'object') {
      for (const [ak, av] of Object.entries(v as Record<string, unknown>)) {
        const stripped = ak.includes(':') ? ak.slice(ak.indexOf(':') + 1) : ak
        if (stripped === 'xmlns' || ak.startsWith('xmlns')) continue
        if (Object.prototype.hasOwnProperty.call(attrs, stripped)) root.collision = true
        attrs[stripped] = String(av as XmlValue)
      }
      continue
    }
    if (k.startsWith('xmlns')) continue
    if (k === TEXT) {
      out[TEXT] = v
      continue
    }
    const nk = k.includes(':') ? k.slice(k.indexOf(':') + 1) : k
    // Worksheet subtrees needing namespace-URI checks keep retention: the
    // sparkline/slicer extLst (existing) and conditionalFormatting, whose
    // x14:id extension children pair base data bars by URI, not prefix.
    const childAware: NamespaceTracking = namespaceAware === 'subtree' || namespaceAware === 'choices' ? namespaceAware : namespaceAware === 'root' && (nk === 'extLst' || nk === 'conditionalFormatting') ? 'subtree' : false
    const child = normalize(v, local, k, childAware, root)
    const colon = k.indexOf(':')
    const childNs = local.get(colon >= 0 ? k.slice(0, colon) : '')
    if (childNamespaces) {
      const nsList = childNamespaces.get(nk) ?? []
      const values = Array.isArray(child) ? child : [child]
      for (let i = 0; i < values.length; i++) nsList.push(childNs)
      childNamespaces.set(nk, nsList)
      const nodes = namespaceChildren!.get(nk) ?? []
      for (const value of values) nodes.push(asNode(value, childNs))
      namespaceChildren!.set(nk, nodes)
    }
    // Same-raw-name repetitions already arrive as a parser array; collisions
    // from different prefixes retain the historical last-wins behavior.
    if (Object.prototype.hasOwnProperty.call(out, nk)) root.collision = true
    out[nk] = child
  }
  out[ATTRS] = attrs
  if (namespaceAware) {
    if (namespaceAware !== 'choices' || elementName.slice(elementName.lastIndexOf(':') + 1) === 'Choice') namespaceMap.set(out as XmlNode, local)
    if (namespaceAware !== 'choices') {
      const colon = elementName.indexOf(':')
      elementNamespaceMap.set(out as XmlNode, local.get(colon >= 0 ? elementName.slice(0, colon) : ''))
    }
  }
  if (childNamespaces) {
    childNamespaceMap.set(out as XmlNode, childNamespaces)
    namespaceChildrenMap.set(out as XmlNode, namespaceChildren!)
  }
  return out as XmlNode
}

/** Parse an XML string into a normalized node tree. Throws on malformed input. */
export function parseXml(xml: string): XmlNode {
  // strip UTF-8 BOM if present (some generators emit it)
  if (xml.charCodeAt(0) === 0xfeff) xml = xml.slice(1)
  validateNumericReferences(xml)
  // fast-xml-parser can leave entity garbage in some edge documents — validate first
  const check = XMLValidator.validate(xml)
  if (check !== true) {
    throw new Error(`XML validation failed: ${JSON.stringify(check)}`)
  }
  const parsed = parser.parse(xml) as Record<string, unknown>
  const normalized = normalizeParsed(parsed, xmlTrackingHints(xml))
  if (normalized === undefined) throw new Error('Unexpected XML root shape')
  return normalized
}

/** What parseXml reads from the raw text, besides the parse itself, to build its tree. */
export interface XmlTrackingHints {
  /** The x14 or excel-2006 namespace URI occurs in the text (sparkline and slicer extensions). */
  sparklineUri: boolean
  /** An MC `Requires=` attribute occurs in the text. */
  requires: boolean
  /** The text has a numeric reference whose decoding the protection step's tree cannot reproduce (see below). */
  ambiguousNumeric: boolean
}

/** A `&#` that does not start a strict reference to an XML Char (`&#123;` / `&#x7B;` / `&#X7B;`). */
function hasLaxNumericReference(text: string): boolean {
  const strict = /&#(?:([0-9]+)|[xX]([0-9a-fA-F]+));/y
  for (let i = text.indexOf('&#'); i !== -1; i = text.indexOf('&#', i + 2)) {
    strict.lastIndex = i
    const match = strict.exec(text)
    if (match === null) return true
    const cp = match[1] !== undefined ? parseInt(match[1], 10) : parseInt(match[2], 16)
    if (!isValidXmlScalar(cp)) return true
  }
  return false
}

/**
 * The tests parseXml applies to the raw text. `ambiguousNumeric` is set when the protection step's tree (whose parser
 * leaves numeric references raw) is not enough to rebuild parseXml's decoding: `&amp;#` (after decoding, `&#65;` and
 * `&amp;#65;` look alike), or any `&#` that is not a strict reference to an XML Char. The decoder both parsers share
 * removes null, surrogate and C0 references and parses lax ones (`&#65z;`) with `parseInt`, and the validator does not
 * check `&` in attribute values, so such references can join or swallow neighbours differently in the two trees.
 */
export function xmlTrackingHints(text: string): XmlTrackingHints {
  return {
    sparklineUri: text.includes('http://schemas.microsoft.com/office/spreadsheetml/2009/9/main') || text.includes('http://schemas.microsoft.com/office/excel/2006/main'),
    requires: /\bRequires\s*=/.test(text),
    ambiguousNumeric: text.includes('&amp;#') || hasLaxNumericReference(text),
  }
}

// Namespace metadata is needed only for the worksheet root and its sparkline
// extension subtree. Ordinary documents keep the historical compact tree.
function namespaceTrackingFor(rootKey: string, hints: XmlTrackingHints): NamespaceTracking {
  return hints.sparklineUri
    ? (rootKey === 'worksheet' || rootKey.endsWith(':worksheet') ? 'root' : 'subtree')
    : hints.requires ? 'choices' : false
}

/** parseXml after its parse: root selection and normalize. Undefined where parseXml throws `Unexpected XML root shape`. */
function normalizeParsed(parsed: Record<string, unknown>, hints: XmlTrackingHints): XmlNode | undefined {
  // The parser adds a "?xml" key for the prolog and a "#text" key for
  // trailing whitespace — neither is the root element.
  const rootKey = Object.keys(parsed).find((k) => k !== '?xml' && k !== '#text')
  if (rootKey === undefined) return undefined
  const colon = rootKey.indexOf(':')
  const prefix = colon < 0 ? '' : rootKey.slice(0, colon)
  const raw = parsed[rootKey] as Record<string, unknown>
  const declarations = raw?.['@attrs'] as Record<string, string> | undefined
  const uri = declarations?.[prefix ? 'xmlns:' + prefix : 'xmlns']
  const root = { name: rootKey.slice(colon + 1), uri, collision: false }
  const normalized = normalize(raw, new Map(), rootKey, namespaceTrackingFor(rootKey, hints), root)
  if (normalized === undefined || Array.isArray(normalized) || typeof normalized !== 'object') return undefined
  documentElement.set(normalized as XmlNode, root)
  return normalized as XmlNode
}

/**
 * The protection step's ordered tree (server/src/policy/tree.ts `Node`): `#document` at the top, ordered children,
 * separate `#text` / `#cdata` / `#comment` / `?xml` nodes, raw prefixed names. Its parser decodes named entities but
 * leaves allowed numeric references raw (`htmlEntities: false`).
 */
export interface OrderedXmlNode { name: string; attrs: Record<string, string>; children: OrderedXmlNode[]; text?: string }

/**
 * The numeric-reference half of fast-xml-parser 5.11.1's decoder (`@nodable/entities` EntityDecoder.decode with
 * `htmlEntities: {}`), applied to a value the strip's decoder (`htmlEntities: false`) already passed over. Same single
 * left-to-right pass, same 32-character window to the `;`, same `parseInt` and range test; named tokens were decoded by
 * the strip (or are unknown to both), so they are stepped over. Undefined (decline) where the strip's value cannot have
 * come from the same raw text as parseXml's: a lax digit run or a reference the decoder removes rather than decodes.
 */
function decodeNumericReferences(str: string): string | undefined {
  if (str.indexOf('&') === -1) return str
  const len = str.length
  let out = ''
  let last = 0
  let i = 0
  while (i < len) {
    if (str.charCodeAt(i) !== 38 /* & */) { i++; continue }
    let j = i + 1
    while (j < len && str.charCodeAt(j) !== 59 /* ; */ && (j - i) <= 32) j++
    if (j >= len || str.charCodeAt(j) !== 59 || j === i + 1 || str.charCodeAt(i + 1) !== 35 /* # */) { i++; continue }
    const second = str.charCodeAt(i + 2)
    const hex = second === 120 /* x */ || second === 88 /* X */
    const digits = str.slice(hex ? i + 3 : i + 2, j)
    const cp = hex ? parseInt(digits, 16) : parseInt(digits, 10)
    // Out of range: both decoders leave the reference as it is.
    if (Number.isNaN(cp) || cp < 0 || cp > 0x10ffff) { i++; continue }
    if (!(hex ? /^[0-9a-fA-F]+$/ : /^[0-9]+$/).test(digits) || !isValidXmlScalar(cp)) return undefined
    out += str.slice(last, i) + String.fromCodePoint(cp)
    last = j + 1
    i = last
  }
  return last === 0 ? str : out + str.slice(last)
}

function decodedAttrs(attrs: Record<string, string>): Record<string, string> | undefined {
  const out: Record<string, string> = {}
  for (const key of Object.keys(attrs)) {
    const value = decodeNumericReferences(attrs[key])
    if (value === undefined) return undefined
    out[key] = value
  }
  return out
}

/**
 * fast-xml-parser's non-ordered builder (node2json.js `compress`, options as `parser` above) over one element's
 * children: element keys in order of first occurrence, a repeated name turning into an array at that position, all
 * text segments joined into `#text` after the element keys (an empty join is omitted).
 */
function shapeChildren(children: readonly OrderedXmlNode[]): { value: Record<string, unknown>; elements: boolean; text: string | undefined } | undefined {
  const value: Record<string, unknown> = {}
  let text: string | undefined
  let elements = false
  for (const child of children) {
    const name = child.name
    if (name === '#text') {
      const segment = decodeNumericReferences(child.text ?? '')
      if (segment === undefined) return undefined
      text = text === undefined ? segment : text + segment
      continue
    }
    // CDATA and comments change where parseXml's parser flushes text; PIs inside an element become odd child keys.
    if (name === '#cdata' || name === '#comment' || name.startsWith('?')) return undefined
    const element = shapeElement(child)
    if (element === undefined) return undefined
    elements = true
    if (value[name] !== undefined && Object.prototype.hasOwnProperty.call(value, name)) {
      const existing = value[name]
      if (Array.isArray(existing)) existing.push(element)
      else value[name] = [existing, element]
    } else {
      value[name] = element
    }
  }
  if (text !== undefined && text.length > 0) value[TEXT] = text
  return { value, elements, text }
}

/** One element as `compress` leaves it: with attributes, an object ending in `@attrs`; else text-only as its string, empty as `''`. */
function shapeElement(node: OrderedXmlNode): unknown {
  const shaped = shapeChildren(node.children)
  if (shaped === undefined) return undefined
  let hasAttrs = false
  for (const _ in node.attrs) { hasAttrs = true; break }
  if (hasAttrs) {
    const attrs = decodedAttrs(node.attrs)
    if (attrs === undefined) return undefined
    shaped.value[ATTRS] = attrs
    return shaped.value
  }
  if (!shaped.elements) return shaped.text !== undefined && shaped.text.length > 0 ? shaped.text : ''
  return shaped.value
}

/**
 * The object parseXml's `parser.parse(text)` returns, rebuilt from the strip's tree, or undefined (decline). Root-level
 * text follows that parser's flushing, not the strip's: text before a PI is kept, text before the root element or at
 * the end is dropped, and comments (which the strip flushes at) do not interrupt it. A leading BOM is dropped, as
 * parseXml strips it before parsing while readTree parses it. Any PI but the prolog declines.
 */
function parserShapeFromOrdered(root: OrderedXmlNode): Record<string, unknown> | undefined {
  if (root.name !== '#document') return undefined
  const value: Record<string, unknown> = {}
  let text: string | undefined
  let pending = ''
  let first = true
  for (const child of root.children) {
    const name = child.name
    if (name === '#text') {
      let segment = child.text ?? ''
      if (first && segment.charCodeAt(0) === 0xfeff) segment = segment.slice(1)
      if (segment.includes('&')) return undefined
      pending += segment
    } else if (name === '#comment') {
      // parseXml's parser has no comment node and keeps accumulating text across it.
    } else if (name === '?xml') {
      if (pending.length > 0) text = text === undefined ? pending : text + pending
      pending = ''
      if (child.attrs.version !== undefined && child.attrs.version !== '1.0') return undefined
      const element = shapeElement(child)
      if (element === undefined || Object.prototype.hasOwnProperty.call(value, name)) return undefined
      value[name] = element
    } else if (name.startsWith('#') || name.startsWith('?')) {
      return undefined
    } else {
      pending = ''
      const element = shapeElement(child)
      if (element === undefined || Object.prototype.hasOwnProperty.call(value, name)) return undefined
      value[name] = element
    }
    first = false
  }
  if (text !== undefined && text.length > 0) value[TEXT] = text
  return value
}

/**
 * The tree parseXml returns for the text `root` was read from, with the same namespace-map entries, or undefined
 * (decline: the caller parses the text). `hints` must be `xmlTrackingHints` of that same text.
 */
export function xmlNodeFromOrdered(root: OrderedXmlNode, hints: XmlTrackingHints): XmlNode | undefined {
  if (hints.ambiguousNumeric) return undefined
  const shape = parserShapeFromOrdered(root)
  return shape === undefined ? undefined : normalizeParsed(shape, hints)
}

/** Test only: parserShapeFromOrdered. */
export const __parserShapeFromOrdered = parserShapeFromOrdered

/** Test only: what parseXml's parser returns for `xml` (after parseXml's BOM strip; no validation). */
export function __parseRaw(xml: string): Record<string, unknown> {
  if (xml.charCodeAt(0) === 0xfeff) xml = xml.slice(1)
  return parser.parse(xml) as Record<string, unknown>
}

/** Test only: a node's namespace side data, read-only. */
export function __namespaceMaps(node: XmlNode): {
  scope: ReadonlyMap<string, string> | undefined
  hasElementUri: boolean
  elementUri: string | undefined
  childNamespaces: ReadonlyMap<string, readonly (string | undefined)[]> | undefined
  namespaceChildren: ReadonlyMap<string, readonly XmlNode[]> | undefined
} {
  return {
    scope: namespaceMap.get(node),
    hasElementUri: elementNamespaceMap.has(node),
    elementUri: elementNamespaceMap.get(node),
    childNamespaces: childNamespaceMap.get(node),
    namespaceChildren: namespaceChildrenMap.get(node),
  }
}

/** Access a child (or children) by name, tolerating single-vs-array shapes. */
export function getChild(node: XmlNode | undefined, name: string): XmlNode | undefined {
  if (!node) return undefined
  const v = node[name]
  if (Array.isArray(v)) return v[0] as XmlNode | undefined
  return v as XmlNode | undefined
}

/** Wrap a primitive parser value (text-only element) as a node. */
function asNode(v: unknown, namespace?: string): XmlNode {
  if (v && typeof v === 'object') return v as XmlNode
  const node = { [ATTRS]: {}, [TEXT]: v === null || v === undefined ? '' : String(v) } as XmlNode
  elementNamespaceMap.set(node, namespace)
  return node
}

/** Iterate without copying a potentially hostile repeated-child list. */
export function* iterateChildren(node: XmlNode | undefined, name: string): IterableIterator<XmlNode> {
  if (!node) return
  const registered = namespaceChildrenMap.get(node)?.get(name)
  if (registered) { yield* registered; return }
  const value = node[name]
  const namespaces = childNamespaceMap.get(node)?.get(name) ?? []
  if (Array.isArray(value)) {
    for (let i = 0; i < value.length; i++) yield asNode(value[i], namespaces[i])
  } else if (value !== undefined && value !== null) yield asNode(value, namespaces[0])
}

export function getChildren(node: XmlNode | undefined, name: string): XmlNode[] {
  if (!node) return []
  const namespaceChildren = namespaceChildrenMap.get(node)?.get(name)
  if (namespaceChildren) return [...namespaceChildren]
  const v = node[name]
  const namespaces = childNamespaceMap.get(node)?.get(name) ?? []
  if (Array.isArray(v)) return v.map((item, index) => asNode(item, namespaces[index]))
  if (v === undefined || v === null) return []
  return [asNode(v, namespaces[0])]
}

/** Element children (excluding @attrs/#text) of a node. */
export function elementChildren(node: XmlNode | undefined): Array<[string, XmlNode]> {
  if (!node) return []
  const namespaceChildren = namespaceChildrenMap.get(node)
  if (namespaceChildren) return [...namespaceChildren].flatMap(([name, children]) => children.map(child => [name, child] as [string, XmlNode]))
  const out: Array<[string, XmlNode]> = []
  for (const [k, v] of Object.entries(node)) {
    if (k === ATTRS || k === TEXT) continue
    const namespaces = childNamespaceMap.get(node)?.get(k) ?? []
    if (Array.isArray(v)) {
      for (const [index, item] of v.entries()) out.push([k, asNode(item, namespaces[index])])
    } else if (v !== undefined && v !== null) {
      out.push([k, asNode(v, namespaces[0])])
    }
  }
  return out
}

export function attrs(node: XmlNode | undefined): XmlAttrs {
  return (node?.[ATTRS] as XmlAttrs) ?? {}
}

export function textOf(node: unknown): string {
  if (node === null || node === undefined) return ''
  if (typeof node !== 'object') return String(node)
  const n = node as XmlNode
  const direct = n[TEXT]
  if (typeof direct === 'string' && direct.length > 0) return direct
  let out = ''
  for (const [, child] of elementChildren(n)) {
    out += textOf(child)
  }
  if (typeof direct === 'string' && direct.length > 0) out = direct + out
  return out
}
