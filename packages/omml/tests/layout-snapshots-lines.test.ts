/**
 * Stage 3 additions to the draw-list snapshots: cases laid out at a width (every line, with its x) and the `line`
 * draw item kept distinct from rules. The stage 2 snapshot runner, which stays as it is, records only line 0.
 */
import { describe, expect, it } from 'vitest'
import { layout, parse } from '../src/index'
import { LAYOUT_CASES } from './fixtures/layout-cases'
import { stix } from './helpers/layout'

const round = (n: number) => Math.round(n * 1000) / 1000 + 0
const SIZE = 1000

describe('layout cases at a width, and line items', () => {
  const cases = LAYOUT_CASES.filter(c => c.widthEm !== undefined || c.omml.includes('strikeBLTR'))
  it.each(cases.map(c => [c.name, c] as const))('%s: every line matches its snapshot', (_name, c) => {
    const tree = parse(c.omml)
    if ('refused' in tree) throw new Error(`parse refused: ${tree.reason}`)
    const out = layout(tree, { font: stix(), fontSize: SIZE, display: c.display, width: c.widthEm === undefined ? undefined : c.widthEm * SIZE })
    if ('refused' in out) throw new Error(`layout refused: ${out.reason} ${out.detail}`)
    expect(out.lines.map(line => ({
      equation: line.equation, x: line.x === undefined ? null : round(line.x),
      width: round(line.width), ascent: round(line.ascent), descent: round(line.descent),
      breaks: line.breaks?.map(round) ?? null,
      items: line.items.map(i => (i.kind === 'glyph' ? ['g', i.glyphId, round(i.x), round(i.y), round(i.scale)]
        : i.kind === 'line' ? ['l', round(i.x), round(i.y), round(i.w), round(i.h), round(i.thickness)]
          : ['r', round(i.x), round(i.y), round(i.w), round(i.h)])),
    }))).toMatchSnapshot()
  })

  it('the break-display case really breaks', () => {
    const c = LAYOUT_CASES.find(x => x.name === 'break-display')!
    const tree = parse(c.omml)
    if ('refused' in tree) throw new Error('parse')
    const out = layout(tree, { font: stix(), fontSize: SIZE, display: true, width: c.widthEm! * SIZE })
    if ('refused' in out) throw new Error('layout')
    expect(out.lines.length).toBeGreaterThan(1)
  })
})
