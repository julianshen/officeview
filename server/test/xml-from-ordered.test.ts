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
import { sameOrdered } from './xml-ordered-compare'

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

// The differential above skips an archive or part it cannot read and only prints a count. This walk of the same corpus
// fails on any such loss, so a corpus input or fixture builder that stops working cannot quietly shrink the comparison.
describe('xmlNodeFromOrdered corpus coverage', () => {
  /** Inputs left out of the walk, each with its reason. Every other input must load and every XML part must read. */
  const EXCLUDED_INPUTS: Record<string, string> = {
    'fixture:oneMillionSort': 'a million rows; the "at scale" test compares its worksheet',
  }
  /** `<input id> <part name>` of an XML part that may fail to decode or to read as a tree. Empty today. */
  const UNREADABLE_PARTS: readonly string[] = []
  /** Archives that may fail to load or builders that may throw, by input id. Empty today. */
  const UNLOADABLE_INPUTS: readonly string[] = []
  /** The parts the first differential compared when this walk was added; more fixtures only raise it. */
  const PART_FLOOR = 437

  test('every input loads, every XML part decodes and reads as a tree, and none is skipped', async () => {
    const problems: string[] = []
    let parts = 0
    for (const input of await parseOracleInputs()) {
      if (input.id in EXCLUDED_INPUTS) continue
      let zip: JSZip
      try {
        zip = await JSZip.loadAsync(await input.bytes())
      } catch (error) {
        if (!UNLOADABLE_INPUTS.includes(input.id)) problems.push(`${input.id}: does not load (${error instanceof Error ? error.message : String(error)})`)
        continue
      }
      for (const name of Object.keys(zip.files).sort()) {
        const file = zip.files[name]
        if (file.dir || !/\.(xml|rels)$/i.test(name)) continue
        const where = `${input.id} ${name}`
        try {
          readTree(decoder.decode(await file.async('uint8array')))
          parts++
        } catch (error) {
          if (!UNREADABLE_PARTS.includes(where)) problems.push(`${where}: ${error instanceof Error ? error.message : String(error)}`)
        }
      }
    }
    expect(problems).toEqual([])
    expect(parts).toBeGreaterThanOrEqual(PART_FLOOR)
  }, 300_000)
})
