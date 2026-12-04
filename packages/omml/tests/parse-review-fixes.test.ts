/** Final-review fixes for the parser and settings: structure validation, value domains, node-input safety, budgets. */
import { describe, expect, it } from 'vitest'
import { parse, parseMathSettings } from '../src/index'
import { M_NS } from '../src/xml/names'
import type { OmmlNodeLike } from '../src/xml/node'
import { readXml } from '../src/xml/read'

const NS = 'xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math"'
const r = (t: string) => `<m:r><m:t>${t}</m:t></m:r>`
const M = M_NS[0]

function reason(input: string | OmmlNodeLike): string {
  const out = parse(input)
  return 'refused' in out ? out.reason : 'ok'
}
const math = (body: string) => reason(`<m:oMath ${NS}>${body}</m:oMath>`)

describe('parse: element content is validated', () => {
  it('an element inside m:t refuses', () => {
    expect(math(`<m:r><m:t>a<m:typo/>b</m:t></m:r>`)).toBe('unknown-element')
    expect(math(`<m:r><m:t>a<m:r/>b</m:t></m:r>`)).toBe('unknown-element')
  })

  it('a math property not defined for its container refuses', () => {
    expect(math(`<m:f><m:fPr><m:pos m:val="top"/></m:fPr><m:num>${r('x')}</m:num><m:den>${r('y')}</m:den></m:f>`)).toBe('unknown-element')
    expect(math(`<m:sSup><m:sSupPr><m:chr m:val="x"/></m:sSupPr><m:e>${r('x')}</m:e><m:sup>${r('2')}</m:sup></m:sSup>`)).toBe('unknown-element')
    expect(math(`<m:r><m:rPr><m:type m:val="bar"/></m:rPr><m:t>x</m:t></m:r>`)).toBe('unknown-element')
  })

  it('the properties each container does define still parse', () => {
    expect(math(`<m:f><m:fPr><m:type m:val="lin"/><m:ctrlPr/></m:fPr><m:num>${r('x')}</m:num><m:den>${r('y')}</m:den></m:f>`)).toBe('ok')
    expect(math(`<m:sSubSup><m:sSubSupPr><m:alnScr/></m:sSubSupPr><m:e>${r('x')}</m:e><m:sub>${r('i')}</m:sub><m:sup>${r('2')}</m:sup></m:sSubSup>`)).toBe('ok')
  })
})

describe('parse: property value domains', () => {
  const d = (pr: string) => math(`<m:d><m:dPr>${pr}</m:dPr><m:e>${r('a')}</m:e><m:e>${r('b')}</m:e></m:d>`)

  it('a character property holds at most one character (ST_Char)', () => {
    expect(d(`<m:sepChr m:val="abc"/>`)).toBe('invalid-property')
    expect(d(`<m:sepChr m:val="ab"/>`)).toBe('invalid-property')
    expect(d(`<m:sepChr m:val="𝑥"/>`)).toBe('ok')
    expect(d(`<m:sepChr/>`)).toBe('ok')
  })

  it('m:count is 1..255 (ST_Integer255)', () => {
    const m = (count: string) => math(`<m:m><m:mPr><m:mcs><m:mc><m:mcPr><m:count m:val="${count}"/></m:mcPr></m:mc></m:mcs></m:mPr><m:mr><m:e/></m:mr></m:m>`)
    expect(m('255')).toBe('ok')
    expect(m('1')).toBe('ok')
    expect(m('256')).toBe('invalid-property')
    expect(m('0')).toBe('invalid-property')
  })

  it('spacing rules are 0..4 and spacings are unsigned', () => {
    const eq = (pr: string) => math(`<m:eqArr><m:eqArrPr>${pr}</m:eqArrPr><m:e/></m:eqArr>`)
    expect(eq(`<m:rSpRule m:val="4"/>`)).toBe('ok')
    expect(eq(`<m:rSpRule m:val="5"/>`)).toBe('invalid-property')
    expect(eq(`<m:rSp m:val="-1"/>`)).toBe('invalid-property')
  })

  it('m:brk alnAt is 1..255 (ST_Integer255)', () => {
    expect(math(`<m:r><m:rPr><m:brk m:alnAt="255"/></m:rPr><m:t>x</m:t></m:r>`)).toBe('ok')
    expect(math(`<m:r><m:rPr><m:brk m:alnAt="0"/></m:rPr><m:t>x</m:t></m:r>`)).toBe('invalid-property')
    expect(math(`<m:r><m:rPr><m:brk m:alnAt="256"/></m:rPr><m:t>x</m:t></m:r>`)).toBe('invalid-property')
  })
})

describe('parse: node input never throws', () => {
  it('a sparse or non-node childNodes entry refuses with invalid-node', () => {
    expect(reason({ nodeType: 1, namespaceURI: M, localName: 'oMath', childNodes: { length: 1 } as unknown as OmmlNodeLike[] })).toBe('invalid-node')
    expect(reason({ nodeType: 1, namespaceURI: M, localName: 'oMath', childNodes: [null as unknown as OmmlNodeLike] })).toBe('invalid-node')
    expect(reason({ nodeType: 1, namespaceURI: M, localName: 'oMath', childNodes: { length: -1 } as unknown as OmmlNodeLike[] })).toBe('invalid-node')
  })

  it('an adapter accessor that throws refuses with invalid-node', () => {
    const throwing = { nodeType: 1, namespaceURI: M, localName: 'oMath', get childNodes(): OmmlNodeLike[] { throw new Error('adapter broke') } }
    expect(() => parse(throwing)).not.toThrow()
    expect(reason(throwing)).toBe('invalid-node')
  })
})

describe('parse: node input has an input-visit budget', () => {
  it('an oMathPara with 100,001 empty oMath children refuses with xml-elements', () => {
    const empty = (): OmmlNodeLike => ({ nodeType: 1, namespaceURI: M, localName: 'oMath', childNodes: [] })
    expect(reason({ nodeType: 1, namespaceURI: M, localName: 'oMathPara', childNodes: Array.from({ length: 100_000 }, empty) })).toBe('ok')
    expect(reason({ nodeType: 1, namespaceURI: M, localName: 'oMathPara', childNodes: Array.from({ length: 100_001 }, empty) })).toBe('xml-elements')
  })

  it('a huge childNodes length refuses before anything is copied', () => {
    const start = performance.now()
    expect(reason({ nodeType: 1, namespaceURI: M, localName: 'oMath', childNodes: { length: 1e9 } as unknown as OmmlNodeLike[] })).toBe('xml-elements')
    expect(performance.now() - start).toBeLessThan(100)
  })
})

describe('parseMathSettings: margins present without val', () => {
  const settings = (body: string) => {
    const node = readXml(`<m:mathPr ${NS}>${body}</m:mathPr>`)
    if ('refused' in node) throw new Error('refused')
    return parseMathSettings(node)
  }

  it('lMargin and rMargin present without val are 1440 twips (§22.1.2.59, §22.1.2.90); absent they are 0', () => {
    expect(settings('<m:lMargin/><m:rMargin/>')).toMatchObject({ lMargin: 1440, rMargin: 1440 })
    expect(settings('')).toMatchObject({ lMargin: 0, rMargin: 0 })
    expect(settings('<m:lMargin m:val="720"/>')).toMatchObject({ lMargin: 720, rMargin: 0 })
  })
})

describe('parse: ST_Char has a maximum length of 1, so an empty value is allowed (§22.1.3.3)', () => {
  it('a one-sided delimiter as Word writes it (cases brace, evaluated-at bar) parses with an empty character', () => {
    const tree = parse(`<m:oMath ${NS}><m:d><m:dPr><m:begChr m:val="{"/><m:endChr m:val=""/></m:dPr><m:e>${r('x')}</m:e></m:d></m:oMath>`)
    if ('refused' in tree) throw new Error(`refused: ${tree.reason} ${tree.detail}`)
    expect(tree.equations[0][0]).toMatchObject({ kind: 'd', begChr: '{', endChr: '' })
    expect(math(`<m:d><m:dPr><m:begChr m:val=""/><m:endChr m:val="|"/></m:dPr><m:e>${r('f')}</m:e></m:d>`)).toBe('ok')
  })
})

describe('parseMathSettings: node input never throws', () => {
  const defaults = parseMathSettings(undefined)

  it('non-node entries are skipped; the valid ones still apply', () => {
    const lMargin: OmmlNodeLike = { nodeType: 1, namespaceURI: M, localName: 'lMargin', childNodes: [], getAttributeNS: (_ns, name) => (name === 'val' ? '360' : null) }
    expect(parseMathSettings({ nodeType: 1, childNodes: [null as unknown as OmmlNodeLike, lMargin] })).toMatchObject({ lMargin: 360 })
    expect(parseMathSettings({ nodeType: 1, childNodes: { length: 2 } as unknown as OmmlNodeLike[] })).toEqual(defaults)
  })

  it('a child list longer than any document could hold, or a throwing adapter, gives the defaults', () => {
    const start = performance.now()
    expect(parseMathSettings({ nodeType: 1, childNodes: { length: 1e9 } as unknown as OmmlNodeLike[] })).toEqual(defaults)
    expect(performance.now() - start).toBeLessThan(1_000)
    const throwing = { nodeType: 1, get childNodes(): OmmlNodeLike[] { throw new Error('adapter broke') } }
    expect(parseMathSettings(throwing)).toEqual(defaults)
  })
})
