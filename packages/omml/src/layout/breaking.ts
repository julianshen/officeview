/**
 * Display line breaking (plan ruling 14; OMML leaves automatic breaking unspecified). Only atoms of the equation row
 * itself are candidates, so nothing breaks inside a structure, an n-ary or function argument, or a box. Relations
 * always break before; binary operators (and operator-emulating boxes) follow `brkBin`; a manual `m:brk` forces a
 * break before its atom. Lines are filled greedily and every step moves forward, so a narrow width overflows
 * instead of looping.
 */
import type { MathSettings } from '../settings'
import { resolveBins } from './classes'
import type { Atom } from './layout'

export type Opportunity = {
  /** The operator's (or broken-before atom's) index in the row. */
  index: number
  /** `before`: the next line starts at `index`; `after`: the line ends with it; `repeat`: both. */
  kind: 'before' | 'after' | 'repeat'
  /** The operator is a minus (U+2212), which `brkBinSub` governs under `repeat`. */
  minus: boolean
  /** A manual break (`m:brk`), taken whenever it is reached. */
  forced: boolean
  alnAt?: number
}

export function breakOpportunities(atoms: Atom[], settings: MathSettings, minusGlyph: number): Opportunity[] {
  const classes = resolveBins(atoms.map(a => a.box.edges ?? { left: a.box.cls, right: a.box.cls }))
  const out: Opportunity[] = []
  atoms.forEach((a, i) => {
    if (!a.top || i === 0) return
    const minus = a.box.glyph?.id === minusGlyph
    if (a.brk) out.push({ index: i, kind: 'before', minus, forced: true, alnAt: a.brk.alnAt })
    else if (classes[i].left === 'rel') out.push({ index: i, kind: 'before', minus, forced: false })
    else if (classes[i].left === 'bin' && (settings.brkBin === 'before' || i + 1 < atoms.length)) out.push({ index: i, kind: settings.brkBin, minus, forced: false })
  })
  return out
}

/** Where a line broken at `o` ends (exclusive) and where the next one starts. */
const lineEnd = (o: Opportunity) => (o.kind === 'before' ? o.index : o.index + 1)
const nextStart = (o: Opportunity) => (o.kind === 'before' ? o.index : o.index + 1)

export type LineSpec = { from: number; to: number; lead?: Opportunity; brokenBy?: Opportunity }

/**
 * Greedy fill. `start(i)` and `end(i)` are atom i's edges on the unbroken row; `leadWidth(o)` is the width of the
 * operator repeated at a line's start; `avail(line)` is the width available to line number `line`.
 */
export function fillLines(count: number, opportunities: Opportunity[], start: (i: number) => number, end: (i: number) => number,
  leadWidth: (o: Opportunity) => number, avail: (line: number) => number): LineSpec[] {
  const lines: LineSpec[] = []
  let from = 0
  let lead: Opportunity | undefined
  while (from < count) {
    const extra = lead ? leadWidth(lead) : 0
    const width = (to: number) => end(to - 1) - start(from) + extra
    let candidates = opportunities.filter(o => lineEnd(o) > from && nextStart(o) >= lineEnd(o) && nextStart(o) < count)
    const forced = candidates.find(o => o.forced)
    if (forced) candidates = candidates.filter(o => lineEnd(o) <= lineEnd(forced))
    if (candidates.length === 0 || (!forced && width(count) <= avail(lines.length))) {
      lines.push({ from, to: count, lead })
      break
    }
    const fits = candidates.filter(o => width(lineEnd(o)) <= avail(lines.length))
    const choice = fits.length > 0 ? fits[fits.length - 1] : candidates[0]
    lines.push({ from, to: lineEnd(choice), lead, brokenBy: choice })
    from = nextStart(choice)
    lead = choice.kind === 'repeat' ? choice : undefined
  }
  return lines
}
