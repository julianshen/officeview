/**
 * Office's own markup: word/document.xml of a document authored in Word for the web (see fixtures/word-equations.md).
 * Every equation in it must parse without a refusal, and its linear text is pinned to what Word actually saved.
 */
import { readFileSync } from 'node:fs'
import { describe, expect, it } from 'vitest'
import { parse, toLinearText } from '../src/index'
import { M_NS } from '../src/xml/names'
import type { OmmlNodeLike } from '../src/xml/node'
import { readXml } from '../src/xml/read'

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

describe('Word-authored fixture', () => {
  const root = readXml(xml)

  it('the whole document.xml reads', () => {
    expect('refused' in root).toBe(false)
  })

  it('every equation parses, and its linear text is what Word saved', () => {
    if ('refused' in root) throw new Error('document.xml refused')
    const texts = equations(root).map(node => {
      const tree = parse(node)
      if ('refused' in tree) return `refused: ${tree.reason} ${tree.detail}`
      return `${node.localName} ${toLinearText(tree)}`
    })
    expect(texts).toEqual([
      'oMath E=mc^2',
      // Word for the web keeps the typed parentheses as an m:d inside the numerator.
      'oMath ((a+b))/c',
      // Likewise for the numerator and the radicand: each is an m:d.
      'oMath x=((-b±√((b^2-4ac))))/(2a)',
      'oMath ∑_(i=1)^n i',
      'oMath ∫_0^1 f(x)dx',
      // The limit is an m:limLow inside m:func's m:fName; a_n is the function argument.
      'oMath lim┬(n→∞) (a_n)',
      // Word saved sin as an m:func with an empty m:e, then a separate run " θ" (U+2008 punctuation space);
      // stage 0's func rule adds an ASCII space before the empty argument.
      'oMathPara sin  θ',
      'oMath √(3&x)',
    ])
  })
})
