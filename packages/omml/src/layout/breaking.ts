/**
 * Display line breaking (plan ruling 14; OMML leaves automatic breaking unspecified). Only atoms of the equation row
 * itself are candidates, so nothing breaks inside a structure, an n-ary or function argument, or a box. Relations
 * always break before; binary operators (and operator-emulating boxes) follow `brkBin`; a manual `m:brk` forces a
 * break before its atom. Lines are filled greedily and every step moves forward, so a narrow width overflows
 * instead of looping.
 */
import type { MathSettings } from '../settings.js'
import { resolveBins } from './classes.js'
import type { Atom } from './layout.js'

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
    // Only a plain minus: a minus carrying a combining mark (a cluster with kids) is another operator.
    const minus = a.box.glyph?.id === minusGlyph && a.box.kids.length === 0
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
 * Greedy fill, in one forward pass over the opportunities (each is examined a bounded number of times, and every
 * examination is charged to `spend`). `start(i)` and `end(i)` are atom i's edges on the unbroken row; `leadWidth(o)`
 * is the width an operator repeated at a line's start adds; `endAdjust(o)` is the width change when a line ending at
 * `o` writes a different operator (brkBinSub); `avail(line)` is the width available to line number `line`.
 *
 * A manual break wins over an automatic one that would break at the same boundary, so the operator is not repeated
 * or rewritten there and the manual break keeps its alnAt.
 */
export function fillLines(count: number, opportunities: Opportunity[], start: (i: number) => number, end: (i: number) => number,
  leadWidth: (o: Opportunity) => number, avail: (line: number, lines: readonly LineSpec[]) => number, spend: (units: number) => void,
  endAdjust: (o: Opportunity) => number = () => 0): LineSpec[] {
  spend(2 * opportunities.length)
  const forcedEnds = new Set(opportunities.filter(o => o.forced).map(lineEnd))
  const opps = opportunities.filter(o => o.forced || !forcedEnds.has(lineEnd(o)))
  const n = opps.length
  // nextForced[j]: the first forced opportunity at or after j, or -1.
  const nextForced = new Array<number>(n + 1).fill(-1)
  for (let j = n - 1; j >= 0; j--) nextForced[j] = opps[j].forced ? j : nextForced[j + 1]
  const lines: LineSpec[] = []
  let from = 0
  let lead: Opportunity | undefined
  let p = 0
  while (from < count) {
    while (p < n && (lineEnd(opps[p]) <= from || nextStart(opps[p]) >= count)) { p++; spend(1) }
    const extra = lead ? leadWidth(lead) : 0
    const room = avail(lines.length, lines)
    const width = (o?: Opportunity) => (o ? end(lineEnd(o) - 1) + endAdjust(o) : end(count - 1)) - start(from) + extra
    const forced = p < n ? nextForced[p] : -1
    if (p >= n || (forced < 0 && width() <= room)) {
      lines.push({ from, to: count, lead })
      break
    }
    const limit = forced >= 0 ? lineEnd(opps[forced]) : Infinity
    let choice: Opportunity | undefined
    for (let j = p; j < n && lineEnd(opps[j]) <= limit; j++) {
      spend(1)
      if (width(opps[j]) > room) break
      choice = opps[j]
    }
    choice ??= opps[p]
    lines.push({ from, to: lineEnd(choice), lead, brokenBy: choice })
    from = nextStart(choice)
    lead = choice.kind === 'repeat' ? choice : undefined
  }
  return lines
}
