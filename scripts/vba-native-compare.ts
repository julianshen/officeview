const normalize = (value: number) => (value === 0 ? 0 : value)

export function compare(
  cases: readonly { id: string; expected: number }[],
  native: ReadonlyMap<string, number>,
  viewer: ReadonlyMap<string, number>,
): { id: string; expected: number; native: number; viewer: number; status: 'match' | 'mismatch' | 'viewer-regression' }[] {
  const ids = new Set<string>()
  for (const { id, expected } of cases) {
    if (ids.has(id)) throw new Error(`duplicate case id: ${id}`)
    ids.add(id)
    if (!Number.isFinite(expected)) throw new Error(`nonfinite expected for ${id}: ${expected}`)
  }
  for (const [side, values] of [['native', native], ['viewer', viewer]] as const) {
    const extra = [...values.keys()].filter(id => !ids.has(id)).sort()
    if (extra.length) throw new Error(`extra ${side} ids: ${extra.join(', ')}`)
    const missing = [...ids].filter(id => !values.has(id)).sort()
    if (missing.length) throw new Error(`missing ${side} ids: ${missing.join(', ')}`)
    for (const [id, value] of values)
      if (!Number.isFinite(value)) throw new Error(`nonfinite ${side} value for ${id}: ${value}`)
  }
  return cases.map(({ id, expected }) => {
    const wanted = normalize(expected), office = normalize(native.get(id)!), seen = normalize(viewer.get(id)!)
    const status = seen !== wanted ? 'viewer-regression' : office !== wanted ? 'mismatch' : 'match'
    return { id, expected: wanted, native: office, viewer: seen, status }
  })
}
