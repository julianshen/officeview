/**
 * An ordered, namespace-aware comparison of parseXml-shaped trees: key order at every object, array lengths, primitive
 * identity, and the entries xml.ts keeps in its four namespace maps. Shared by the converter and seeding tests.
 */
import { __namespaceMaps, type XmlNode } from '../../src/core/xml'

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
export function sameOrdered(a: unknown, b: unknown, path = '$'): string | undefined {
  return sameOrderedAt(a, b, path, new WeakMap())
}
