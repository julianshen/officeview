import { describe, expect, it } from 'vitest'
import { A_NS, DEFAULT_PREFIXES, M_NS, W_NS } from '../src/xml/names'
import type { OmmlNodeLike } from '../src/xml/node'
import { readXml, type XmlRefusal } from '../src/xml/read'

function ok(text: string): OmmlNodeLike {
  const result = readXml(text)
  if ('refused' in result) throw new Error(`refused: ${result.reason} ${result.detail}`)
  return result
}

function refusal(text: string): XmlRefusal['reason'] {
  const result = readXml(text)
  if (!('refused' in result)) throw new Error('expected a refusal')
  return result.reason
}

function kids(node: OmmlNodeLike): OmmlNodeLike[] {
  return Array.from(node.childNodes ?? [])
}

function elements(node: OmmlNodeLike): OmmlNodeLike[] {
  return kids(node).filter(child => child.nodeType === 1)
}

describe('readXml basics', () => {
  it('reads elements, attributes in either quote style and self-closing tags', () => {
    const root = ok(`<a x="1" y='two'><b/><c z="3"></c></a>`)
    expect(root.nodeType).toBe(1)
    expect(root.localName).toBe('a')
    expect(root.getAttributeNS!(null, 'x')).toBe('1')
    expect(root.getAttributeNS!(null, 'y')).toBe('two')
    expect(root.getAttributeNS!(null, 'missing')).toBeNull()
    expect(elements(root).map(e => e.localName)).toEqual(['b', 'c'])
    expect(elements(root)[1].getAttributeNS!(null, 'z')).toBe('3')
  })

  it('keeps text and CDATA, skips comments, processing instructions and the XML declaration', () => {
    const root = ok(`<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<!-- c --><a>x<!-- note --><?pi data?><![CDATA[<y&>]]>z</a><!-- after -->`)
    const children = kids(root)
    expect(children.map(c => c.nodeType)).toEqual([3, 4, 3])
    expect(children.map(c => c.nodeValue)).toEqual(['x', '<y&>', 'z'])
  })

  it('keeps whitespace-only text', () => {
    const root = ok(`<a> <b/>\n</a>`)
    expect(kids(root).map(c => c.nodeType)).toEqual([3, 1, 3])
    expect(kids(root)[0].nodeValue).toBe(' ')
  })

  it('allows whitespace inside tags and around attribute equals signs', () => {
    const root = ok(`<a  x = "1"\n\ty="2" ><b /></a >`)
    expect(root.getAttributeNS!(null, 'x')).toBe('1')
    expect(root.getAttributeNS!(null, 'y')).toBe('2')
    expect(elements(root).length).toBe(1)
  })
})

describe('readXml namespaces', () => {
  it('scopes xmlns and xmlns:p, nearest declaration wins', () => {
    const root = ok(`<p:a xmlns:p="urn:one" xmlns="urn:default"><p:b xmlns:p="urn:two"><c/></p:b><p:d/></p:a>`)
    expect(root.namespaceURI).toBe('urn:one')
    const [b, d] = elements(root)
    expect(b.namespaceURI).toBe('urn:two')
    expect(elements(b)[0].namespaceURI).toBe('urn:default')
    expect(elements(b)[0].localName).toBe('c')
    expect(d.namespaceURI).toBe('urn:one')
  })

  it('gives an unprefixed element no namespace when there is no default', () => {
    expect(ok(`<a/>`).namespaceURI).toBeNull()
  })

  it('gives prefixed attributes their prefix URI and unprefixed attributes null', () => {
    const root = ok(`<m:a xmlns:m="${M_NS[0]}" m:val="x" val="y"/>`)
    expect(root.getAttributeNS!(M_NS[0], 'val')).toBe('x')
    expect(root.getAttributeNS!(null, 'val')).toBe('y')
  })

  it('binds undeclared m, w and a prefixes to the transitional URIs', () => {
    const root = ok(`<m:oMath><w:r a:x="1"><a:rPr/></w:r></m:oMath>`)
    expect(root.namespaceURI).toBe(DEFAULT_PREFIXES.m)
    const [r] = elements(root)
    expect(r.namespaceURI).toBe(DEFAULT_PREFIXES.w)
    expect(r.getAttributeNS!(DEFAULT_PREFIXES.a, 'x')).toBe('1')
    expect(elements(r)[0].namespaceURI).toBe(DEFAULT_PREFIXES.a)
    expect(DEFAULT_PREFIXES).toEqual({ m: M_NS[0], w: W_NS[0], a: A_NS[0] })
  })

  it('lets a declared m prefix override the default', () => {
    expect(ok(`<m:oMath xmlns:m="${M_NS[1]}"/>`).namespaceURI).toBe(M_NS[1])
  })

  it('refuses any other undeclared prefix', () => {
    expect(refusal(`<q:a/>`)).toBe('xml-prefix')
    expect(refusal(`<a q:x="1"/>`)).toBe('xml-prefix')
  })

  it('exports the transitional and strict URIs', () => {
    expect(M_NS).toEqual(['http://schemas.openxmlformats.org/officeDocument/2006/math', 'http://purl.oclc.org/ooxml/officeDocument/math'])
    expect(W_NS).toEqual(['http://schemas.openxmlformats.org/wordprocessingml/2006/main', 'http://purl.oclc.org/ooxml/wordprocessingml/main'])
    expect(A_NS).toEqual(['http://schemas.openxmlformats.org/drawingml/2006/main', 'http://purl.oclc.org/ooxml/drawingml/main'])
  })
})

describe('readXml entities', () => {
  it('decodes the five predefined entities in text and attributes', () => {
    const root = ok(`<a v="&lt;&amp;&quot;">&lt;&gt;&amp;&apos;&quot;</a>`)
    expect(kids(root)[0].nodeValue).toBe(`<>&'"`)
    expect(root.getAttributeNS!(null, 'v')).toBe('<&"')
  })

  it('decodes decimal and hex character references, including astral ones', () => {
    const root = ok(`<a>&#65;&#x42;&#x1D465;</a>`)
    const text = kids(root)[0].nodeValue!
    expect(text).toBe('AB\u{1D465}')
    expect([...text].length).toBe(3)
  })

  it('refuses unknown named entities', () => {
    expect(refusal(`<a>&nbsp;</a>`)).toBe('xml-entity')
  })

  it('refuses references to a surrogate, to 0, or past U+10FFFF', () => {
    expect(refusal(`<a>&#xD800;</a>`)).toBe('xml-entity')
    expect(refusal(`<a>&#0;</a>`)).toBe('xml-entity')
    expect(refusal(`<a>&#x110000;</a>`)).toBe('xml-entity')
  })

  it('refuses an unterminated reference', () => {
    expect(refusal(`<a>&amp</a>`)).toBe('xml-entity')
  })

  it('refuses any DOCTYPE', () => {
    expect(refusal(`<!DOCTYPE a [<!ENTITY x "y">]><a>&x;</a>`)).toBe('xml-doctype')
    expect(refusal(`<!DOCTYPE a><a/>`)).toBe('xml-doctype')
  })
})

describe('readXml malformed input', () => {
  it('refuses mismatched tags', () => {
    expect(refusal(`<a><b></a></b>`)).toBe('xml-malformed')
  })

  it('refuses unclosed tags', () => {
    expect(refusal(`<a><b>`)).toBe('xml-malformed')
  })

  it('refuses text after the root', () => {
    expect(refusal(`<a/>x`)).toBe('xml-malformed')
  })

  it('refuses a second root', () => {
    expect(refusal(`<a/><b/>`)).toBe('xml-malformed')
  })

  it('refuses an empty document', () => {
    expect(refusal(``)).toBe('xml-malformed')
  })

  it('refuses a duplicate attribute', () => {
    expect(refusal(`<a x="1" x="2"/>`)).toBe('xml-malformed')
  })

  it('refuses an unquoted attribute value', () => {
    expect(refusal(`<a x=1/>`)).toBe('xml-malformed')
  })

  it('refuses an unterminated comment or CDATA', () => {
    expect(refusal(`<a><!-- x</a>`)).toBe('xml-malformed')
    expect(refusal(`<a><![CDATA[x</a>`)).toBe('xml-malformed')
  })
})

describe('readXml limits', () => {
  it('accepts text of 4,194,304 code units and refuses one more', () => {
    const shell = '<a></a>'
    const fill = (n: number) => `<a>${'x'.repeat(n - shell.length)}</a>`
    expect('refused' in readXml(fill(4_194_304))).toBe(false)
    expect(refusal(fill(4_194_305))).toBe('xml-too-large')
  })

  it('accepts nesting depth 256 and refuses 257', () => {
    const nest = (n: number) => '<a>'.repeat(n) + '</a>'.repeat(n)
    expect('refused' in readXml(nest(256))).toBe(false)
    expect(refusal(nest(257))).toBe('xml-depth')
  })

  it('accepts 100,000 elements and refuses 100,001', () => {
    const flat = (n: number) => `<a>${'<b/>'.repeat(n - 1)}</a>`
    expect('refused' in readXml(flat(100_000))).toBe(false)
    expect(refusal(flat(100_001))).toBe('xml-elements')
  })

  it('10,000 nested elements refuse quickly without recursion', () => {
    const text = '<a>'.repeat(10_000) + '</a>'.repeat(10_000)
    const start = performance.now()
    expect(refusal(text)).toBe('xml-depth')
    expect(performance.now() - start).toBeLessThan(200)
  })
})

describe('readXml final-review fixes', () => {
  it('refuses inherited object keys as entity names', () => {
    expect(refusal('<r>&toString;</r>')).toBe('xml-entity')
    expect(refusal('<r>&constructor;</r>')).toBe('xml-entity')
    expect(refusal('<r>&__proto__;</r>')).toBe('xml-entity')
  })

  it('refuses character references outside the XML 1.0 Char production', () => {
    for (const ref of ['&#1;', '&#x8;', '&#xB;', '&#x1F;', '&#xFFFE;', '&#xFFFF;']) expect(refusal(`<r>${ref}</r>`)).toBe('xml-entity')
    expect(kids(ok('<r>&#9;&#xA;&#xD;&#x20;&#xFFFD;&#x10000;</r>'))[0].nodeValue).toBe('\t\n\r �\u{10000}')
  })

  it('refuses literal characters outside the XML 1.0 Char production, in text and attributes', () => {
    expect(refusal('<r>a\u0001b</r>')).toBe('xml-malformed')
    expect(refusal('<r v="\u0008"/>')).toBe('xml-malformed')
    expect(refusal('<r>￿</r>')).toBe('xml-malformed')
    expect(refusal('<r>\uD800</r>')).toBe('xml-malformed')
    expect(refusal('<r>\uDC00x</r>')).toBe('xml-malformed')
    expect(kids(ok('<r>\u{1D465}\t</r>'))[0].nodeValue).toBe('\u{1D465}\t')
  })

  it('checks duplicate attributes in linear time: 50,000 distinct attributes on one tag read quickly', () => {
    const attrs = Array.from({ length: 50_000 }, (_, k) => `a${k}="1"`).join(' ')
    const start = performance.now()
    ok(`<r ${attrs}/>`)
    expect(performance.now() - start).toBeLessThan(500)
    expect(refusal('<r a="1" b="2" a="3"/>')).toBe('xml-malformed')
  })
})
