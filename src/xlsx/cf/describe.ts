/** What a conditional format does to a cell, as facts (lazy module). `cfText` in the viewer's `sheetWords.ts` words
 * them. Derivation reads only the composed winning property paths and unresolved marks — never rule XML, formulas, or
 * raw DXF values. */

export type CfPart = 'number' | 'fill' | 'font' | 'border'
/** `bar` and `scale` are whole percentages of the range; an icon is number `at` of `of`. */
export type CfFacts =
  | { readonly kind: 'unavailable' }
  | { readonly kind: 'formats'; readonly parts: readonly CfPart[] }
  | { readonly kind: 'visual'; readonly bar?: number; readonly scale?: number; readonly icon?: { readonly at: number; readonly of: number } }

export interface CfDescriptor {
  readonly key: string
  readonly facts: CfFacts
}

/** Each kind of property and its name in a key, in the order they are read. */
const PARTS: readonly (readonly [prefix: string, part: CfPart, name: string])[] = [
  ['border.', 'border', 'border'], ['fill.', 'fill', 'fill'], ['font.', 'font', 'font'], ['numFmt.', 'number', 'numfmt'],
]
const UNAVAILABLE: CfDescriptor = { key: 'cf-unavailable', facts: { kind: 'unavailable' } }

const percentOf = (fraction: number | undefined): number | undefined =>
  fraction !== undefined && Number.isFinite(fraction) ? Math.max(0, Math.min(100, Math.round(fraction * 100))) : undefined

/** Descriptor for a ready winning state; undefined when nothing applies. */
export function describeCfWin(
  properties: Readonly<Record<string, string | number | boolean | null>>,
  unresolvedWrites: readonly string[] | ReadonlySet<string> | undefined,
  unresolvedReason: string | undefined,
  scale?: Readonly<{ fraction?: number; ruleId?: number; argb?: number }> | number,
  bar?: Readonly<{ fraction?: number }>,
  icon?: Readonly<{ bucket: number; buckets: number }>,
): CfDescriptor | undefined {
  if (unresolvedReason !== undefined) return UNAVAILABLE
  if (unresolvedWrites !== undefined) {
    const count = typeof (unresolvedWrites as ReadonlySet<string>).size === 'number'
      ? (unresolvedWrites as ReadonlySet<string>).size
      : (unresolvedWrites as readonly string[]).length
    if (count > 0) return UNAVAILABLE
  }
  // Ruling S4-N (OD-10): a painted icon announces its bucket position, 「圖示 b/k」 / "Icon b of k", from the bucket
  // semantics alone (never the glyph, its class, `reverse` or the set name). A bucket outside its count adds nothing.
  const iconFacts = icon !== undefined && Number.isInteger(icon.bucket) && Number.isInteger(icon.buckets) && icon.buckets > 0 && icon.bucket >= 0 && icon.bucket < icon.buckets
    ? { at: icon.bucket + 1, of: icon.buckets } : undefined
  // Ruling S3-P: a painted bar announces a fixed label and the value's integer position in the range (the value text
  // itself stays in the accessible name). It precedes a scale and the DXF aspects: one bounded label per cell. With a
  // painted icon too, the icon's label follows the bar's (S4-N).
  // A bar with no value position (lo = hi, owner ruling Q1, 2026-11-23) announces nothing: no "N% of range".
  const barShare = percentOf(bar?.fraction)
  if (barShare !== undefined) return iconFacts ? { key: 'cf:dataBar+iconSet', facts: { kind: 'visual', bar: barShare, icon: iconFacts } } : { key: 'cf:dataBar', facts: { kind: 'visual', bar: barShare } }
  if (iconFacts) return { key: 'cf:iconSet', facts: { kind: 'visual', icon: iconFacts } }
  const scaleShare = percentOf(typeof scale === 'number' ? scale : scale?.fraction)
  if (scaleShare !== undefined) return { key: 'cf:colorScale', facts: { kind: 'visual', scale: scaleShare } }
  const paths = Object.keys(properties)
  if (paths.some(path => !PARTS.some(([prefix]) => path.startsWith(prefix)))) return UNAVAILABLE
  const found = PARTS.filter(([prefix]) => paths.some(path => path.startsWith(prefix)))
  return found.length ? { key: `cf:${found.map(([, , name]) => name).join('+')}`, facts: { kind: 'formats', parts: found.map(([, part]) => part) } } : undefined
}

/** Descriptor when CF cannot resolve: base formatting with an unavailable state. */
export const describeCfUnavailable = (): CfDescriptor => UNAVAILABLE
