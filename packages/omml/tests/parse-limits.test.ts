import { describe, expect, it } from 'vitest'
import { OMML_LIMITS, parse } from '../src/index'
import { M_NS } from '../src/xml/names'
import type { OmmlNodeLike } from '../src/xml/node'

function result(xml: string | OmmlNodeLike): string {
  const out = parse(xml)
  return 'refused' in out ? out.reason : 'ok'
}

const math = (body: string) => `<m:oMath>${body}</m:oMath>`
const r = (text: string) => `<m:r><m:t>${text}</m:t></m:r>`
const boxes = (n: number) => '<m:box><m:e>'.repeat(n) + r('x') + '</m:e></m:box>'.repeat(n)
const matrix = (rows: number, cols: number) => `<m:m>${`<m:mr>${'<m:e/>'.repeat(cols)}</m:mr>`.repeat(rows)}</m:m>`

describe('OMML_LIMITS', () => {
  it('has the documented values', () => {
    expect(OMML_LIMITS).toEqual({ mathDepth: 64, nodes: 20_000, textLength: 100_000, matrixRows: 100, matrixColumns: 100, matrixCells: 2_500, eqArrRows: 1_000 })
  })

  it('mathDepth: 64 nested structures parse, 65 refuse', () => {
    expect(result(math(boxes(64)))).toBe('ok')
    expect(result(math(boxes(65)))).toBe('math-depth')
  })

  it('mathDepth counts structures inside matrix cells and delimiter items', () => {
    expect(result(math(`<m:m><m:mr><m:e>${boxes(63)}</m:e></m:mr></m:m>`))).toBe('ok')
    expect(result(math(`<m:m><m:mr><m:e>${boxes(64)}</m:e></m:mr></m:m>`))).toBe('math-depth')
    expect(result(math(`<m:d><m:e>${boxes(64)}</m:e></m:d>`))).toBe('math-depth')
  })

  it('nodes: 20,000 parse, 20,001 refuse', () => {
    expect(result(math(r('x').repeat(20_000)))).toBe('ok')
    expect(result(math(r('x').repeat(20_001)))).toBe('too-many-nodes')
  })

  it('textLength: 100,000 code units parse, 100,001 refuse', () => {
    expect(result(math(r('x'.repeat(50_000)) + r('y'.repeat(50_000))))).toBe('ok')
    expect(result(math(r('x'.repeat(50_000)) + r('y'.repeat(50_001))))).toBe('text-too-long')
  })

  it('matrixRows: 100 rows parse, 101 refuse', () => {
    expect(result(math(matrix(100, 1)))).toBe('ok')
    expect(result(math(matrix(101, 1)))).toBe('matrix-too-large')
  })

  it('matrixColumns: 100 columns parse, 101 refuse', () => {
    expect(result(math(matrix(1, 100)))).toBe('ok')
    expect(result(math(matrix(1, 101)))).toBe('matrix-too-large')
  })

  it('matrixCells: 2,500 cells parse, 2,501 refuse', () => {
    expect(result(math(matrix(50, 50)))).toBe('ok')
    const ragged = `<m:m>${`<m:mr>${'<m:e/>'.repeat(50)}</m:mr>`.repeat(50)}<m:mr><m:e/></m:mr></m:m>`
    expect(result(math(ragged))).toBe('matrix-too-large')
  })

  it('eqArrRows: 1,000 rows parse, 1,001 refuse', () => {
    expect(result(math(`<m:eqArr>${'<m:e/>'.repeat(1_000)}</m:eqArr>`))).toBe('ok')
    expect(result(math(`<m:eqArr>${'<m:e/>'.repeat(1_001)}</m:eqArr>`))).toBe('eqarr-too-large')
  })

  it('a string past the XML limits gives the XML reason', () => {
    expect(result(math(r('x'.repeat(4_194_305))))).toBe('xml-too-large')
  })

  it('a node input deeper than 256 elements gives xml-depth before recursing', () => {
    // Hand-built nodes, so the XML reader's own limit is not involved: 300 nested w:ins, each transparent.
    const ins = (child: OmmlNodeLike): OmmlNodeLike => ({ nodeType: 1, namespaceURI: 'http://schemas.openxmlformats.org/wordprocessingml/2006/main', localName: 'ins', childNodes: [child] })
    let inner: OmmlNodeLike = { nodeType: 1, namespaceURI: M_NS[0], localName: 'r', childNodes: [] }
    for (let i = 0; i < 300; i++) inner = ins(inner)
    expect(result({ nodeType: 1, namespaceURI: M_NS[0], localName: 'oMath', childNodes: [inner] })).toBe('xml-depth')
    let deep: OmmlNodeLike = { nodeType: 1, namespaceURI: M_NS[0], localName: 'r', childNodes: [] }
    for (let i = 0; i < 100_000; i++) deep = ins(deep)
    expect(() => parse({ nodeType: 1, namespaceURI: M_NS[0], localName: 'oMath', childNodes: [deep] })).not.toThrow()
  })
})
