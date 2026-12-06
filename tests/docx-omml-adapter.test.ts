// @vitest-environment node
import { readFileSync } from 'node:fs'
import { describe, expect, it } from 'vitest'
import { parse } from '@officeview/omml'
import { orderedChildren, parseXmlOrdered, type XmlNode } from '../src/core/xml'
import { parseEquation } from '../src/docx/omml'

const M = 'http://schemas.openxmlformats.org/officeDocument/2006/math'
const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'
const source = readFileSync(new URL('../packages/omml/tests/fixtures/word-equations.document.xml', import.meta.url), 'utf8')

type Found = { node: XmlNode; name: 'oMath' | 'oMathPara' }
/** Every math element in document order, nested ones included. */
function mathElements(node: XmlNode, out: Found[] = []): Found[] {
  for (const [name, child] of orderedChildren(node)) {
    if (name === 'oMath' || name === 'oMathPara') out.push({ node: child, name })
    if (name !== '#text') mathElements(child, out)
  }
  return out
}

/** The source text of every `m:oMath` / `m:oMathPara` element, in document order (the same order as mathElements). */
function mathSources(xml: string): string[] {
  const out: string[] = []
  const tag = /<(\/?)m:(oMathPara|oMath)([\s>/])/g
  const stack: Array<{ name: string; start: number }> = []
  const starts: Array<{ start: number; end: number }> = []
  for (let match = tag.exec(xml); match; match = tag.exec(xml)) {
    if (match[1] === '') {
      const close = xml.indexOf('>', match.index)
      if (xml[close - 1] === '/') { starts.push({ start: match.index, end: close + 1 }); continue }
      stack.push({ name: match[2], start: match.index })
      starts.push({ start: match.index, end: -1 })
    } else {
      const open = stack.pop()!
      starts.find(entry => entry.start === open.start)!.end = xml.indexOf('>', match.index) + 1
    }
  }
  for (const { start, end } of starts) out.push(xml.slice(start, end))
  return out
}

const declare = (element: string) => element.replace(/^<m:(\w+)/, `<m:$1 xmlns:m="${M}" xmlns:w="${W}"`)

describe('parseEquation', () => {
  const root = parseXmlOrdered(source)
  const found = mathElements(root)
  const sources = mathSources(source)

  it('finds the fixture equations in both readings of the file', () => {
    expect(found.length).toBeGreaterThanOrEqual(9)
    expect(sources.length).toBe(found.length)
    expect(found.some(entry => entry.name === 'oMathPara')).toBe(true)
  })

  it('reads every Word equation as the package reads the same element from text', () => {
    found.forEach(({ node, name }, index) => {
      const expected = parse(declare(sources[index]))
      expect('refused' in expected, `fixture equation ${index} parses`).toBe(false)
      expect(parseEquation(node, name), `equation ${index}`).toEqual(expected)
    })
  })

  it('returns the same object for the same node', () => {
    const { node, name } = found[0]
    expect(parseEquation(node, name)).toBe(parseEquation(node, name))
  })

  it('refuses an element that is not math, without throwing', () => {
    const paragraph = parseXmlOrdered(`<w:p xmlns:w="${W}"><w:r><w:t>hi</w:t></w:r></w:p>`)
    const run = orderedChildren(paragraph)[0][1]
    expect(parseEquation(run, 'oMath')).toMatchObject({ refused: true, reason: 'not-math' })
  })

  it('treats an oMath from a reader that records no namespace as Office Math', () => {
    expect(parseEquation({ '@attrs': {} }, 'oMath')).toMatchObject({ kind: 'oMath' })
    expect(parseEquation({ '@attrs': {}, r: { t: 'x' } }, 'oMath')).toMatchObject({ refused: true, reason: 'foreign-element' })
  })
})

describe('dependency', () => {
  it('officeview builds with the workspace package (a dev dependency: the library bundles it)', () => {
    const pkg = JSON.parse(readFileSync(new URL('../package.json', import.meta.url), 'utf8')) as { devDependencies: Record<string, string> }
    expect(pkg.devDependencies['@officeview/omml']).toBe('workspace:*')
  })
})
