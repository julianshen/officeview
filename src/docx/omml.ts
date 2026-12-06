/**
 * Office Math equations read by `@officeview/omml`: officeview's XML nodes, adapted in place (no re-serialising) to the
 * package's DOM-like input, and one parse per node however many times a paragraph is laid out.
 */
import { parse, type MathTree, type OmmlNodeLike, type ParseRefusal } from '@officeview/omml'
import { attrs, elementNamespaceUri, orderedChildren, orderedElementNamespaceUri, type XmlNode } from '../core/xml'

const OFFICE_MATH_NS = 'http://schemas.openxmlformats.org/officeDocument/2006/math'

function elementNamespace(node: XmlNode, name: string): string | null {
  const recorded = orderedElementNamespaceUri(node) ?? elementNamespaceUri(node)
  if (recorded !== undefined) return recorded
  return name === 'oMath' || name === 'oMathPara' ? OFFICE_MATH_NS : null
}

/** An element of officeview's readers (ordered or namespace-aware) as the package's `OmmlNodeLike`. */
export function ommlNode(node: XmlNode, name: string): OmmlNodeLike {
  const nodeAttrs = attrs(node)
  const childNodes: OmmlNodeLike[] = []
  for (const [childName, child] of orderedChildren(node)) {
    if (childName === '#text') {
      const text = child['#text']
      if (typeof text === 'string') childNodes.push({ nodeType: 3, nodeValue: text })
    } else childNodes.push(ommlNode(child, childName))
  }
  return {
    nodeType: 1,
    namespaceURI: elementNamespace(node, name),
    localName: name,
    childNodes,
    getAttributeNS: (_namespace, local) => nodeAttrs[local] ?? null,
  }
}

const equations = new WeakMap<XmlNode, MathTree | ParseRefusal>()

/** The equation at `node` as a math tree, or the package's refusal. Parsed once per node; never throws. */
export function parseEquation(node: XmlNode, name: 'oMath' | 'oMathPara'): MathTree | ParseRefusal {
  const known = equations.get(node)
  if (known) return known
  let result: MathTree | ParseRefusal
  try {
    result = parse(ommlNode(node, name))
  } catch (error) {
    result = { refused: true, reason: 'invalid-node', detail: `reading the equation threw: ${error instanceof Error ? error.message : String(error)}` }
  }
  equations.set(node, result)
  return result
}
