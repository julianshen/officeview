/**
 * A small, iterative XML reader for OMML fragments and Office parts. It keeps no DTD: any DOCTYPE refuses, so no
 * entity is ever expanded. Only the five predefined entities and character references decode. Size, depth and
 * element count are capped, and the scanner uses an explicit stack, so hostile input refuses in bounded time.
 */
import { DEFAULT_PREFIXES } from './names.js'
import type { OmmlNodeLike } from './node.js'

export type XmlRefusal = {
  refused: true
  reason: 'xml-malformed' | 'xml-doctype' | 'xml-entity' | 'xml-prefix' | 'xml-too-large' | 'xml-depth' | 'xml-elements'
  detail: string
}

export const XML_LIMITS = { textLength: 4_194_304, depth: 256, elements: 100_000 } as const

const XML_NS = 'http://www.w3.org/XML/1998/namespace'
const XMLNS_NS = 'http://www.w3.org/2000/xmlns/'
const PREDEFINED = new Map([['lt', '<'], ['gt', '>'], ['amp', '&'], ['apos', "'"], ['quot', '"']])
// Code units outside XML 1.0's Char production: C0 controls other than tab, LF and CR; U+FFFE and U+FFFF; unpaired
// surrogates.
const NOT_CHAR = /[\u0000-\u0008\u000B\u000C\u000E-\u001F\uFFFE\uFFFF]|[\uD800-\uDBFF](?![\uDC00-\uDFFF])|(?<![\uD800-\uDBFF])[\uDC00-\uDFFF]/

function isXmlChar(cp: number): boolean {
  return cp === 0x9 || cp === 0xa || cp === 0xd || (cp >= 0x20 && cp <= 0xd7ff) || (cp >= 0xe000 && cp <= 0xfffd) || (cp >= 0x10000 && cp <= 0x10ffff)
}

type Attribute = { namespace: string | null; localName: string; value: string }

class TextNode implements OmmlNodeLike {
  constructor(readonly nodeType: 3 | 4, readonly nodeValue: string) {}
}

class ElementNode implements OmmlNodeLike {
  readonly nodeType = 1
  readonly childNodes: OmmlNodeLike[] = []
  constructor(readonly namespaceURI: string | null, readonly localName: string, private readonly attributes: Attribute[]) {}
  getAttributeNS(namespace: string | null, localName: string): string | null {
    for (const attribute of this.attributes) {
      if (attribute.localName === localName && attribute.namespace === (namespace || null)) return attribute.value
    }
    return null
  }
}

class Refused {
  constructor(readonly reason: XmlRefusal['reason'], readonly detail: string) {}
}

function fail(reason: XmlRefusal['reason'], detail: string): never {
  throw new Refused(reason, detail)
}

function isSpace(code: number): boolean {
  return code === 0x20 || code === 0x09 || code === 0x0a || code === 0x0d
}

/** Decodes entity and character references in `raw`. */
function decode(raw: string): string {
  if (raw.indexOf('&') < 0) return raw
  let out = ''
  let i = 0
  while (i < raw.length) {
    const amp = raw.indexOf('&', i)
    if (amp < 0) { out += raw.slice(i); break }
    out += raw.slice(i, amp)
    const semi = raw.indexOf(';', amp)
    if (semi < 0 || semi - amp > 12) fail('xml-entity', `unterminated reference at ${amp}`)
    const name = raw.slice(amp + 1, semi)
    if (name.startsWith('#')) {
      const hex = name[1] === 'x'
      const digits = hex ? name.slice(2) : name.slice(1)
      if (!(hex ? /^[0-9a-fA-F]{1,8}$/ : /^[0-9]{1,10}$/).test(digits)) fail('xml-entity', `bad character reference &${name};`)
      const cp = parseInt(digits, hex ? 16 : 10)
      if (!isXmlChar(cp)) fail('xml-entity', `character reference out of range &${name};`)
      out += String.fromCodePoint(cp)
    } else {
      const value = PREDEFINED.get(name)
      if (value === undefined) fail('xml-entity', `unknown entity &${name};`)
      out += value
    }
    i = semi + 1
  }
  return out
}

function splitName(qname: string): [string | null, string] {
  const colon = qname.indexOf(':')
  return colon < 0 ? [null, qname] : [qname.slice(0, colon), qname.slice(colon + 1)]
}

function read(text: string): ElementNode {
  if (text.length > XML_LIMITS.textLength) fail('xml-too-large', `${text.length} code units`)
  const bad = NOT_CHAR.exec(text)
  if (bad) fail('xml-malformed', `character U+${bad[0].charCodeAt(0).toString(16).toUpperCase().padStart(4, '0')} at ${bad.index} is not allowed in XML`)
  const stack: ElementNode[] = []
  // The qualified names of open elements, parallel to `stack`: an end tag must repeat its start tag's name exactly.
  const openNames: string[] = []
  const scopes: Array<Map<string, string> | null> = []
  let root: ElementNode | undefined
  let elementCount = 0
  let i = 0
  const n = text.length

  const lookup = (prefix: string | null): string | null => {
    const key = prefix ?? ''
    for (let s = scopes.length - 1; s >= 0; s--) {
      const value = scopes[s]?.get(key)
      if (value !== undefined) return value === '' ? null : value
    }
    if (prefix === null) return null
    if (prefix === 'xml') return XML_NS
    if (prefix === 'm' || prefix === 'w' || prefix === 'a') return DEFAULT_PREFIXES[prefix]
    return fail('xml-prefix', `undeclared prefix ${prefix}`)
  }

  const skipTo = (marker: string, from: number, what: string): number => {
    const end = text.indexOf(marker, from)
    if (end < 0) fail('xml-malformed', `unterminated ${what}`)
    return end + marker.length
  }

  while (i < n) {
    const lt = text.indexOf('<', i)
    const textEnd = lt < 0 ? n : lt
    if (textEnd > i) {
      const raw = text.slice(i, textEnd)
      const parent = stack[stack.length - 1]
      if (parent) parent.childNodes.push(new TextNode(3, decode(raw)))
      else if (!/^[ \t\r\n]*$/.test(raw)) fail('xml-malformed', 'text outside the root element')
    }
    if (lt < 0) break
    i = lt
    if (text.startsWith('<!--', i)) { i = skipTo('-->', i + 4, 'comment'); continue }
    if (text.startsWith('<?', i)) { i = skipTo('?>', i + 2, 'processing instruction'); continue }
    if (text.startsWith('<![CDATA[', i)) {
      const end = text.indexOf(']]>', i + 9)
      if (end < 0) fail('xml-malformed', 'unterminated CDATA')
      const parent = stack[stack.length - 1]
      if (!parent) fail('xml-malformed', 'CDATA outside the root element')
      parent.childNodes.push(new TextNode(4, text.slice(i + 9, end)))
      i = end + 3
      continue
    }
    if (text.startsWith('<!DOCTYPE', i) || text.startsWith('<!doctype', i)) fail('xml-doctype', 'DOCTYPE is not allowed')
    if (text.startsWith('<!', i)) fail('xml-malformed', `unexpected markup at ${i}`)

    if (text[i + 1] === '/') {
      const close = text.indexOf('>', i + 2)
      if (close < 0) fail('xml-malformed', 'unterminated end tag')
      const qname = text.slice(i + 2, close).replace(/[ \t\r\n]+$/, '')
      const open = stack.pop()
      const openName = openNames.pop()
      if (!open || openName !== qname) fail('xml-malformed', `end tag </${qname}> does not match <${openName ?? ''}>`)
      scopes.pop()
      i = close + 1
      continue
    }

    // Start tag: name, attributes, then `>` or `/>`.
    let j = i + 1
    const nameStart = j
    while (j < n && !isSpace(text.charCodeAt(j)) && text[j] !== '>' && text[j] !== '/') j++
    const qname = text.slice(nameStart, j)
    if (!qname || /[<=&"']/.test(qname)) fail('xml-malformed', `bad element name at ${i}`)
    const raw: Array<[string, string]> = []
    const seen = new Set<string>()
    let selfClosing = false
    for (;;) {
      while (j < n && isSpace(text.charCodeAt(j))) j++
      if (j >= n) fail('xml-malformed', `unterminated start tag <${qname}>`)
      if (text[j] === '>') { j++; break }
      if (text[j] === '/') {
        if (text[j + 1] !== '>') fail('xml-malformed', `bad start tag <${qname}>`)
        selfClosing = true
        j += 2
        break
      }
      const attrStart = j
      while (j < n && !isSpace(text.charCodeAt(j)) && text[j] !== '=' && text[j] !== '>' && text[j] !== '/') j++
      const attrName = text.slice(attrStart, j)
      while (j < n && isSpace(text.charCodeAt(j))) j++
      if (!attrName || text[j] !== '=') fail('xml-malformed', `bad attribute in <${qname}>`)
      j++
      while (j < n && isSpace(text.charCodeAt(j))) j++
      const quote = text[j]
      if (quote !== '"' && quote !== "'") fail('xml-malformed', `unquoted attribute ${attrName}`)
      const valueEnd = text.indexOf(quote, j + 1)
      if (valueEnd < 0) fail('xml-malformed', `unterminated attribute ${attrName}`)
      const value = text.slice(j + 1, valueEnd)
      if (value.indexOf('<') >= 0) fail('xml-malformed', `'<' in attribute ${attrName}`)
      if (seen.has(attrName)) fail('xml-malformed', `duplicate attribute ${attrName}`)
      seen.add(attrName)
      raw.push([attrName, decode(value)])
      j = valueEnd + 1
    }

    if (!stack.length && root) fail('xml-malformed', 'more than one root element')
    if (stack.length + 1 > XML_LIMITS.depth) fail('xml-depth', `nesting deeper than ${XML_LIMITS.depth}`)
    if (++elementCount > XML_LIMITS.elements) fail('xml-elements', `more than ${XML_LIMITS.elements} elements`)

    let scope: Map<string, string> | null = null
    for (const [name, value] of raw) {
      if (name === 'xmlns') (scope ??= new Map()).set('', value)
      else if (name.startsWith('xmlns:')) (scope ??= new Map()).set(name.slice(6), value)
    }
    scopes.push(scope)
    const attributes: Attribute[] = raw.map(([name, value]) => {
      if (name === 'xmlns') return { namespace: XMLNS_NS, localName: 'xmlns', value }
      const [prefix, localName] = splitName(name)
      if (prefix === 'xmlns') return { namespace: XMLNS_NS, localName, value }
      return { namespace: prefix === null ? null : lookup(prefix), localName, value }
    })
    const [prefix, localName] = splitName(qname)
    const element = new ElementNode(lookup(prefix), localName, attributes)
    const parent = stack[stack.length - 1]
    if (parent) parent.childNodes.push(element)
    else root = element
    if (selfClosing) scopes.pop()
    else { stack.push(element); openNames.push(qname) }
    i = j
  }
  if (stack.length) fail('xml-malformed', `unclosed element <${openNames[openNames.length - 1]}>`)
  if (!root) fail('xml-malformed', 'no root element')
  return root
}

/** Reads `text` and returns its document element, or a refusal. Never throws. */
export function readXml(text: string): OmmlNodeLike | XmlRefusal {
  try {
    return read(text)
  } catch (error) {
    if (error instanceof Refused) return { refused: true, reason: error.reason, detail: error.detail }
    throw error
  }
}
