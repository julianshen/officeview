// @vitest-environment node
/**
 * Three scans over untrusted document text used regexes that backtrack: `rootLocalName` exponentially on a drawing
 * part's prolog, and the XML numeric-reference check and the RTF list-marker trim quadratically. A crafted .xlsx of
 * 12 KB froze the viewer for minutes. Each test feeds an input sized so the old regex takes seconds to hours, and
 * bounds the time far below that; the same tests pin the result on ordinary input.
 */
import { readFileSync } from 'node:fs'
import JSZip from 'jszip'
import { describe, expect, test } from 'vitest'
import { loadOfficeFile } from '../src/components/OfficeFile'
import { rootLocalName } from '../src/xlsx/anchorRecords'
import { parseXml } from '../src/core/xml'
import { parseRtf } from '../src/rtf/parse'

const timed = <T>(run: () => T): { value: T; ms: number } => {
  const start = performance.now()
  const value = run()
  return { value, ms: performance.now() - start }
}
const thrown = (run: () => unknown): unknown => { try { run() } catch (error) { return error } return undefined }
/** The numeric-reference error parseXml throws for `xml`, or undefined. Other parse errors are not this check's. */
const refError = (xml: string): string | undefined => {
  const message = String(thrown(() => parseXml(xml)))
  return message.includes('numeric character reference') ? message : undefined
}

describe('rootLocalName', () => {
  test.each([
    ['plain root', '<wsDr/>', 'wsDr'],
    ['prefixed root after the declaration', '<?xml version="1.0"?>\n<xdr:wsDr xmlns:xdr="x"/>', 'wsDr'],
    ['byte order mark', '﻿<?xml version="1.0"?><xdr:wsDr/>', 'wsDr'],
    ['comments and processing instructions', '<?xml version="1.0"?><!-- a > b --><?pi x?>\r\n\t<c:chartSpace/>', 'chartSpace'],
    ['doctype without an internal subset', '<?xml version="1.0"?><!DOCTYPE wsDr SYSTEM "x.dtd"><wsDr/>', 'wsDr'],
    ['doctype with an internal subset ends at the first >', '<!DOCTYPE r [<!ELEMENT r ANY>]><wsDr/>', undefined],
    ['each prolog construct ends at its first terminator', '<?a?>]<?b?><wsDr/>', undefined],
    ['unterminated processing instruction', '<?xml version="1.0"', undefined],
    ['unterminated comment', '<!-- <wsDr/>', undefined],
    ['text before the root', 'x<wsDr/>', undefined],
    ['empty', '', undefined],
  ])('%s', (_name, xml, expected) => {
    expect(rootLocalName(xml)).toBe(expected)
  })

  test('a prolog of many processing instructions before an internal-subset doctype returns at once', () => {
    // 30 of these took over 300 s through loadOfficeFile; each one more doubled it.
    const xml = '<?xml version="1.0"?>' + '<?a?>'.repeat(5_000) + '<!DOCTYPE r [<!ELEMENT r ANY>]><xdr:wsDr xmlns:xdr="x"/>'
    const { value, ms } = timed(() => rootLocalName(xml))
    expect(value).toBeUndefined()
    expect(ms).toBeLessThan(1_000)
  })

  test('many unterminated openers return at once', () => {
    for (const opener of ['<?', '<!--']) {
      const { value, ms } = timed(() => rootLocalName(opener.repeat(200_000)))
      expect(value).toBeUndefined()
      expect(ms).toBeLessThan(1_000)
    }
  })
})

test('a workbook whose drawing part has a crafted prolog opens at once', async () => {
  // The same crafted drawing part with 30 instructions kept loadOfficeFile busy for over 300 s.
  const zip = await JSZip.loadAsync(readFileSync('tests/fixtures/chartex/funnel-label-options/funnel-label-options.xlsx'))
  const part = 'xl/drawings/drawing1.xml'
  const xml = await zip.file(part)!.async('string')
  const afterDeclaration = xml.indexOf('?>') + 2
  zip.file(part, xml.slice(0, afterDeclaration) + '<?a?>'.repeat(5_000) + '<!DOCTYPE r [<!ELEMENT r ANY>]>' + xml.slice(afterDeclaration))
  const bytes = await zip.generateAsync({ type: 'uint8array' })
  const start = performance.now()
  const doc = await loadOfficeFile(bytes)
  expect(performance.now() - start).toBeLessThan(5_000)
  expect(doc).toHaveProperty('sheets')
})

describe('XML numeric references outside comments, CDATA and processing instructions', () => {
  test('references inside comments, CDATA and processing instructions are not checked', () => {
    expect(refError('<r><!-- &#0; --><![CDATA[&#0;]]><?pi &#0;?>&#65;</r>')).toBeUndefined()
  })

  test('a reference outside them is checked, also after an unterminated opener', () => {
    expect(refError('<r>&#0;</r>')).toContain('Invalid XML numeric character reference: &#0;')
    // An opener with no terminator removes nothing, so the reference after it is still read.
    expect(refError('<r><!-- &#0;</r>')).toContain('Invalid XML numeric character reference: &#0;')
    expect(refError('<r><?pi &#0;</r>')).toContain('Invalid XML numeric character reference: &#0;')
    expect(refError('<r><![CDATA[ &#0;</r>')).toContain('Invalid XML numeric character reference: &#0;')
  })

  test('a comment that holds another opener is removed whole', () => {
    expect(refError('<r><!-- <?pi &#0; <![CDATA[ --> &#65;</r>')).toBeUndefined()
    expect(refError('<r><?pi <!-- ?> &#0; --></r>')).toContain('&#0;')
  })

  test.each([['<!--'], ['<?'], ['<![CDATA[']])('many unterminated %s openers are scanned at once', (opener) => {
    // 40,000 unterminated comments took about 1.1 s and grew with the square of the count.
    const xml = '<r>' + opener.repeat(200_000) + '&#0;</r>'
    const { value, ms } = timed(() => refError(xml))
    expect(value).toContain('Invalid XML numeric character reference: &#0;')
    expect(ms).toBeLessThan(2_000)
  })
})

describe('RTF list markers', () => {
  const marker = (text: string): string | undefined => {
    const [para] = parseRtf(`{\\rtf1\\ansi{\\listtext ${text}}\\pntext item\\par}`).sections[0].paragraphs
    return para?.listMarker
  }

  test('a marker loses its surrounding spaces', () => {
    expect(marker('1.\\tab')).toBe('1.')
    expect(marker('  \t a)  ')).toBe('a)')
  })

  test('a long run of spaces inside a marker is read at once', () => {
    // 40,000 spaces took about 0.6 s in the trailing-space trim and grew with the square of the count.
    const { value, ms } = timed(() => marker('1.' + ' '.repeat(200_000) + 'x'))
    expect(value).toBe('1.' + ' '.repeat(200_000) + 'x')
    expect(ms).toBeLessThan(2_000)
  })
})
