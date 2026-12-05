/** Every equation in the Word-for-the-web fixture lays out (equation 6 relies on stage 2 ruling 1: limLow). */
import { readFileSync } from 'node:fs'
import { describe, expect, it } from 'vitest'
import { layout, parse } from '../src/index'
import { M_NS } from '../src/xml/names'
import type { OmmlNodeLike } from '../src/xml/node'
import { readXml } from '../src/xml/read'
import { stix } from './helpers/layout'

const xml = readFileSync(new URL('./fixtures/word-equations.document.xml', import.meta.url), 'utf8')

function equations(root: OmmlNodeLike): OmmlNodeLike[] {
  const out: OmmlNodeLike[] = []
  const stack: OmmlNodeLike[] = [root]
  while (stack.length > 0) {
    const node = stack.pop()!
    if (node.nodeType === 1 && M_NS.includes(node.namespaceURI ?? '') && (node.localName === 'oMath' || node.localName === 'oMathPara')) {
      out.push(node)
      continue
    }
    const children = node.childNodes ?? []
    for (let i = children.length - 1; i >= 0; i--) stack.push(children[i])
  }
  return out
}

describe('Word fixture layout', () => {
  it('every equation in the Word fixture lays out', () => {
    const root = readXml(xml)
    if ('refused' in root) throw new Error('document.xml refused')
    const results = equations(root).map(node => {
      const tree = parse(node)
      if ('refused' in tree) return `parse refused: ${tree.reason}`
      const out = layout(tree, { font: stix(), fontSize: 16 })
      if ('refused' in out) return `layout refused: ${out.reason} ${out.detail}`
      return { kind: tree.kind, display: out.display, width: out.lines[0].width }
    })
    expect(results).toHaveLength(8)
    for (const r of results) {
      expect(typeof r).toBe('object')
      if (typeof r === 'object') {
        expect(r.width).toBeGreaterThan(0)
        expect(r.display).toBe(r.kind === 'oMathPara')
      }
    }
    expect(results.filter(r => typeof r === 'object' && r.kind === 'oMathPara')).toHaveLength(1)
  })
})
