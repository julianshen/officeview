/** Every layout case: its draw list and metrics are pinned (pure arithmetic on font integers, so machine-independent). */
import { describe, expect, it } from 'vitest'
import { layout, parse } from '../src/index'
import { LAYOUT_CASES } from './fixtures/layout-cases'
import { stix } from './helpers/layout'
import { toMathML } from './helpers/mathml'

const round = (n: number) => Math.round(n * 1000) / 1000 + 0

describe('layout cases', () => {
  it.each(LAYOUT_CASES.map(c => [c.name, c] as const))('%s lays out and matches its draw-list snapshot', (_name, c) => {
    const tree = parse(c.omml)
    if ('refused' in tree) throw new Error(`parse refused: ${tree.reason}`)
    const out = layout(tree, { font: stix(), fontSize: 1000, display: c.display })
    if ('refused' in out) throw new Error(`layout refused: ${out.reason} ${out.detail}`)
    const line = out.lines[0]
    expect({
      width: round(line.width), ascent: round(line.ascent), descent: round(line.descent),
      items: line.items.map(i => (i.kind === 'glyph' ? ['g', i.glyphId, round(i.x), round(i.y), round(i.scale)] : ['r', round(i.x), round(i.y), round(i.w), round(i.h)])),
    }).toMatchSnapshot()
  })

  it('every case also has MathML', () => {
    for (const c of LAYOUT_CASES) {
      const tree = parse(c.omml)
      if ('refused' in tree) throw new Error(`parse refused: ${c.name}`)
      expect(toMathML(tree, c.display ?? false)).toMatch(/^<math/)
    }
  })
})
