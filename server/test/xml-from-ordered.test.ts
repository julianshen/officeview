/**
 * Large-open-speed Part D (D1): `xmlNodeFromOrdered` turns the protection step's ordered tree (`readTree`) into the
 * tree `parseXml` builds from the same text, or declines. It is judged here against `parseXml` itself: key order at
 * every object, array lengths, primitive identity, and the entries xml.ts keeps in its four namespace maps.
 */
import { describe, expect, test } from 'bun:test'
import JSZip from 'jszip'
import { readTree } from '../src/policy/tree'
import { __namespaceMaps, __parseRaw, __parserShapeFromOrdered, parseXml, xmlNodeFromOrdered, xmlTrackingHints, type XmlNode } from '../../src/core/xml'
import { parseOracleInputs } from '../../scripts/large-open-speed/capture-parse-oracle'
import { oneMillionSort } from './sheet-fixtures'

type Pairs = WeakMap<object, object>

function sameMap(a: ReadonlyMap<string, unknown> | undefined, b: ReadonlyMap<string, unknown> | undefined, path: string, seen: Pairs, value: (x: unknown, y: unknown, p: string) => string | undefined): string | undefined {
  if (a === undefined || b === undefined) return a === b ? undefined : `${path}: map presence ${a !== undefined} vs ${b !== undefined}`
  if (seen.get(a) === b) return undefined
  const ak = [...a.keys()], bk = [...b.keys()]
  if (ak.join('\u0000') !== bk.join('\u0000')) return `${path}: map keys [${ak}] vs [${bk}]`
  for (const k of ak) {
    const d = value(a.get(k), b.get(k), `${path}<${k}>`)
    if (d) return d
  }
  seen.set(a, b)
  return undefined
}

function sameNamespaces(a: XmlNode, b: XmlNode, path: string, seen: Pairs): string | undefined {
  const ma = __namespaceMaps(a), mb = __namespaceMaps(b)
  const scope = sameMap(ma.scope, mb.scope, `${path} scope`, seen, (x, y, p) => (x === y ? undefined : `${p}: ${String(x)} vs ${String(y)}`))
  if (scope) return scope
  if (ma.hasElementUri !== mb.hasElementUri || ma.elementUri !== mb.elementUri) return `${path}: element URI ${ma.hasElementUri}/${ma.elementUri} vs ${mb.hasElementUri}/${mb.elementUri}`
  const childNs = sameMap(ma.childNamespaces, mb.childNamespaces, `${path} childNamespaces`, seen, (x, y, p) => {
    const xa = x as readonly (string | undefined)[], ya = y as readonly (string | undefined)[]
    return xa.length === ya.length && xa.every((v, i) => v === ya[i]) ? undefined : `${p}: [${xa}] vs [${ya}]`
  })
  if (childNs) return childNs
  return sameMap(ma.namespaceChildren, mb.namespaceChildren, `${path} namespaceChildren`, seen, (x, y, p) => {
    const xa = x as readonly XmlNode[], ya = y as readonly XmlNode[]
    if (xa.length !== ya.length) return `${p}: length ${xa.length} vs ${ya.length}`
    for (let i = 0; i < xa.length; i++) {
      const d = sameOrderedAt(xa[i], ya[i], `${p}[${i}]`, seen)
      if (d) return d
    }
    return undefined
  })
}

function sameOrderedAt(a: unknown, b: unknown, path: string, seen: Pairs): string | undefined {
  if (a === null || b === null || typeof a !== 'object' || typeof b !== 'object') {
    return a === b ? undefined : `${path}: ${typeof a} ${JSON.stringify(a)} vs ${typeof b} ${JSON.stringify(b)}`
  }
  if (seen.get(a) === b) return undefined
  if (Array.isArray(a) !== Array.isArray(b)) return `${path}: array vs non-array`
  if (Array.isArray(a)) {
    const bb = b as unknown[]
    if (a.length !== bb.length) return `${path}: length ${a.length} vs ${bb.length}`
    for (let i = 0; i < a.length; i++) {
      const d = sameOrderedAt(a[i], bb[i], `${path}[${i}]`, seen)
      if (d) return d
    }
    seen.set(a, b)
    return undefined
  }
  const ka = Object.keys(a), kb = Object.keys(b)
  if (ka.length !== kb.length || ka.some((k, i) => k !== kb[i])) return `${path}: keys [${ka}] vs [${kb}]`
  for (const k of ka) {
    const d = sameOrderedAt((a as Record<string, unknown>)[k], (b as Record<string, unknown>)[k], `${path}.${k}`, seen)
    if (d) return d
  }
  const ns = sameNamespaces(a as XmlNode, b as XmlNode, path, seen)
  if (ns) return ns
  seen.set(a, b)
  return undefined
}

/** The first difference between `a` and `b` (key order, lengths, primitive identity, namespace-map entries), or undefined. */
function sameOrdered(a: unknown, b: unknown, path = '$'): string | undefined {
  return sameOrderedAt(a, b, path, new WeakMap())
}

const convert = (s: string): XmlNode | undefined => xmlNodeFromOrdered(readTree(s), xmlTrackingHints(s))

/** The converted tree equals parseXml's; `expect(...).toBeDefined()` guards against a silent decline. */
function expectMatch(s: string): XmlNode {
  const got = convert(s)
  expect(got).toBeDefined()
  expect(sameOrdered(got, parseXml(s))).toBeUndefined()
  const shape = __parserShapeFromOrdered(readTree(s))
  expect(shape).toBeDefined()
  expect(sameOrdered(shape, __parseRaw(s))).toBeUndefined()
  return got!
}

/** Some node in the tree carries namespace-map data, so the comparison above was not undefined-equals-undefined. */
function tracked(node: unknown): boolean {
  if (!node || typeof node !== 'object') return false
  if (Array.isArray(node)) return node.some(tracked)
  const m = __namespaceMaps(node as XmlNode)
  if (m.scope !== undefined || m.hasElementUri || m.childNamespaces !== undefined) return true
  return Object.values(node).some(tracked)
}

const SHEET_NS = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'
const X14 = 'http://schemas.microsoft.com/office/spreadsheetml/2009/9/main'
const XM = 'http://schemas.microsoft.com/office/excel/2006/main'
const PROLOG = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'

describe('sameOrdered', () => {
  test('sees key order, number versus string, array length and namespace-map entries', () => {
    expect(sameOrdered({ a: 1, b: 2 }, { a: 1, b: 2 })).toBeUndefined()
    expect(sameOrdered({ a: 1, b: 2 }, { b: 2, a: 1 })).toBeDefined()
    expect(sameOrdered({ a: '1' }, { a: 1 })).toBeDefined()
    expect(sameOrdered({ a: [1, 2] }, { a: [1] })).toBeDefined()
    // A comment holding `Requires=` switches parseXml to choice tracking without changing the tree's keys or values.
    expect(sameOrdered(parseXml('<r><!-- Requires= --><Choice a="1"/></r>'), parseXml('<r><Choice a="1"/></r>'))).toBeDefined()
  })
})

describe('xmlNodeFromOrdered hand-built cases', () => {
  test('numeric references in text and attributes decode as parseXml does', () => {
    const s = `<r a="x&#10;y" b="&#x42;" c="&#38;#65;" d="&#0000000000000000000000000000000065;"><t>a&#10;b&#x42;c&#38;#65;</t><u>&#10;</u></r>`
    const got = expectMatch(s)
    expect((got.t as unknown)).toBe('a\nbBc&#65;')
    expect((got['@attrs'] as Record<string, string>).c).toBe('&#65;')
  })

  test('ambiguous &amp;# declines', () => {
    expect(xmlTrackingHints('<r>a &amp;#65; b</r>').ambiguousNumeric).toBe(true)
    expect(convert('<r>a &amp;#65; b</r>')).toBeUndefined()
    expect(convert('<r a="&amp;#65;"/>')).toBeUndefined()
  })

  test('numeric references the strip cannot reproduce decline', () => {
    // A null reference both parsers remove joins `&` and `#65;` in both outputs; decoding the strip's value would make `A`.
    for (const s of ['<r a="&&#0z;#65;"/>', '<r a="&#65&amp;;"/>', '<r a="x<!--&&#0;#65;-->"/>', '<r a="&#65z;"/>', '<r a="&# 65;"/>', '<r>&#;</r>']) {
      expect(xmlTrackingHints(s).ambiguousNumeric).toBe(true)
      expect(convert(s)).toBeUndefined()
    }
  })

  test('text split by an element keeps its segments apart while decoding', () => {
    expectMatch('<r>&amp;<c/>#65;</r>')
  })

  test('pretty-printed worksheet matches key for key', () => {
    const s = `${PROLOG}\n<worksheet xmlns="${SHEET_NS}" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">\n  <dimension ref="A1:B2"/>\n  <sheetViews>\n    <sheetView workbookViewId="0"/>\n  </sheetViews>\n  <sheetData>\n    <row r="1" spans="1:2">\n      <c r="A1" t="s"><v>0</v></c>\n      <c r="B1"><v>2</v></c>\n    </row>\n    <row r="2">\n      <c r="A2"><f>SUM(B1:B1)</f><v>2</v></c>\n    </row>\n  </sheetData>\n  <pageMargins left="0.7" right="0.7"/>\n</worksheet>\n`
    expectMatch(s)
  })

  test('mixed text concatenates', () => {
    const got = expectMatch('<r> x<c/>y<c/>z<d/></r>')
    expect(got['#text']).toBe(' xyz')
  })

  test('a text-only element with attributes', () => {
    expectMatch('<r><t xml:space="preserve"> a b </t><t>plain</t></r>')
  })

  test('an empty element and an attribute-only element', () => {
    expectMatch('<r><e></e><f/><g a="1"/><h a="1"></h></r>')
  })

  test('repeated siblings separated by another element', () => {
    const got = expectMatch('<r><a i="1"/><b/><a i="2"/><b>t</b><a/></r>')
    expect(Object.keys(got)).toEqual(['a', 'b', '@attrs'])
  })

  test('prefix collision', () => {
    expectMatch('<r xmlns:x="urn:x" xmlns:y="urn:y"><x:a v="1"/><y:a v="2"/><x:a v="3"/></r>')
  })

  test('xmlns on root and child', () => {
    expectMatch(`<worksheet xmlns="${SHEET_NS}" xmlns:mc="urn:mc"><child xmlns="urn:other" xmlns:q="urn:q"><q:leaf/></child></worksheet>`)
  })

  test('a BOM', () => {
    expectMatch(`﻿${PROLOG}<r a="1"><b/></r>`)
    expectMatch('﻿<r a="1"><b/></r>')
  })

  test('a prolog plus trailing whitespace', () => {
    expectMatch(`${PROLOG}\r\n<r>\r\n<b/>\r\n</r>\r\n\n  `)
  })

  test('root-level comments are dropped as parseXml drops them', () => {
    expectMatch(`${PROLOG}\n<!--c-->\n<r><b/></r>\n<!--e-->\n`)
  })

  test('the sparkline x14 extLst worksheet tracks the root', () => {
    const s = `${PROLOG}<worksheet xmlns="${SHEET_NS}" xmlns:x14ac="urn:ac"><sheetData><row r="1"><c r="A1"><v>1</v></c></row></sheetData>` +
      `<conditionalFormatting sqref="A1"><cfRule type="dataBar" priority="1"><dataBar><cfvo type="min"/><cfvo type="max"/><color rgb="FF638EC6"/></dataBar>` +
      `<extLst><ext uri="{B025F937-C7B1-47D3-B67F-A62EFF666E3E}" xmlns:x14="${X14}"><x14:id>{1}</x14:id></ext></extLst></cfRule></conditionalFormatting>` +
      `<extLst><ext uri="{05C60535-1F16-4fd2-B633-F4F36F0B64E0}" xmlns:x14="${X14}"><x14:sparklineGroups xmlns:xm="${XM}"><x14:sparklineGroup><x14:sparklines>` +
      `<x14:sparkline><xm:f>S!D1:D4</xm:f><xm:sqref>B2</xm:sqref></x14:sparkline><x14:sparkline><xm:f>S!D1:D4</xm:f><xm:sqref>C2</xm:sqref></x14:sparkline>` +
      `</x14:sparklines></x14:sparklineGroup></x14:sparklineGroups></ext></extLst></worksheet>`
    expect(xmlTrackingHints(s).sparklineUri).toBe(true)
    expect(tracked(expectMatch(s))).toBe(true)
  })

  test('a non-worksheet part with the x14 URI tracks the subtree', () => {
    const s = `${PROLOG}<styleSheet xmlns="${SHEET_NS}" xmlns:x14="${X14}"><fonts count="1"><font><sz val="11"/></font></fonts><x14:slicerStyles defaultSlicerStyle="SlicerStyleLight1"/><extLst><ext uri="{EB79DEF2}" xmlns:x14="${X14}"><x14:slicerStyles defaultSlicerStyle="S"/></ext></extLst></styleSheet>`
    expect(tracked(expectMatch(s))).toBe(true)
  })

  test('mc:AlternateContent with Requires tracks the choices', () => {
    const s = `${PROLOG}<worksheet xmlns="${SHEET_NS}" xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" xmlns:x14="urn:x14-other"><mc:AlternateContent><mc:Choice Requires="x14"><x14:thing a="1"/></mc:Choice><mc:Fallback><plain/></mc:Fallback></mc:AlternateContent></worksheet>`
    expect(xmlTrackingHints(s).requires).toBe(true)
    expect(tracked(expectMatch(s))).toBe(true)
  })

  test('CDATA and comments inside the root decline', () => {
    expect(convert('<r><t><![CDATA[a&#65;<b>]]></t></r>')).toBeUndefined()
    expect(convert('<r>a<!--c-->b</r>')).toBeUndefined()
  })

  test('processing instructions other than the prolog decline', () => {
    expect(convert('<?foo?><r/>')).toBeUndefined()
    expect(convert('<?foo a="1"?><r/>')).toBeUndefined()
    expect(convert('<r><?pi x="1"?></r>')).toBeUndefined()
  })
})

const decoder = new TextDecoder('utf-8', { fatal: true })

describe('xmlNodeFromOrdered corpus differential', () => {
  test('every XML part of every parse-oracle input', async () => {
    let parts = 0, declined = 0, skipped = 0
    const declines: string[] = []
    for (const input of await parseOracleInputs()) {
      if (input.id === 'fixture:oneMillionSort') continue
      let zip: JSZip
      try { zip = await JSZip.loadAsync(await input.bytes()) } catch { continue }
      for (const name of Object.keys(zip.files).sort()) {
        const file = zip.files[name]
        if (file.dir || !/\.(xml|rels)$/i.test(name)) continue
        let s: string
        try { s = decoder.decode(await file.async('uint8array')) } catch { skipped++; continue }
        let ordered
        try { ordered = readTree(s) } catch { skipped++; continue }
        parts++
        const where = `${input.id} ${name}`
        let expected: XmlNode | undefined
        try { expected = parseXml(s) } catch { expected = undefined }
        const got = xmlNodeFromOrdered(ordered, xmlTrackingHints(s))
        if (got === undefined) {
          declined++
          declines.push(where)
          continue
        }
        expect(expected, `${where}: converted although parseXml throws`).toBeDefined()
        const diff = sameOrdered(got, expected)
        expect(diff, where).toBeUndefined()
        const shape = __parserShapeFromOrdered(ordered)
        expect(shape, where).toBeDefined()
        expect(sameOrdered(shape, __parseRaw(s)), `${where} raw shape`).toBeUndefined()
      }
    }
    const rate = parts === 0 ? 0 : declined / parts
    console.log(`xml-from-ordered corpus: ${parts} parts, ${declined} declined (${(rate * 100).toFixed(2)}%), ${skipped} not loadable`)
    for (const d of declines) console.log(`  declined: ${d}`)
    expect(parts).toBeGreaterThan(100)
    expect(rate).toBeLessThan(0.05)
  }, 300_000)
})

describe('xmlNodeFromOrdered at scale', () => {
  test('the million-row sheet does not decline', async () => {
    const zip = await JSZip.loadAsync(await oneMillionSort())
    const s = decoder.decode(await zip.file('xl/worksheets/sheet1.xml')!.async('uint8array'))
    const got = convert(s)
    expect(got).toBeDefined()
    expect(sameOrdered(got, parseXml(s))).toBeUndefined()
  }, 180_000)
})
