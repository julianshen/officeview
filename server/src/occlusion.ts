/**
 * §7.7 Stage-1-mandatory semantic occlusion EVIDENCE, recorded during the
 * paint pass that serves the unit (fail-closed). Nothing culls or ships it in
 * Stage 1; Stage 3's semantic services consume it.
 *
 * - Every `fillText`/`strokeText` run records device-space ink bounds (the
 *   transformed `measureText` actual bounding box, as an axis-aligned hull).
 * - Text drawn as paths (Word equations, `ctx[PAINT_MATH]`, one call per
 *   drawn line wrapping its paths) records line 0's drawn box, transformed,
 *   as its run's ink. It is servable only when every line of the equation
 *   was drawn on this surface and each line's box passes fillText's checks
 *   with no later cover other than the equation's own paths; no decoration
 *   exemption.
 * - An opaque-coverage record keeps every op that painted with effective
 *   alpha ≥ 0.95 under `source-over` (device box + sequence number) — the
 *   §7.7 grid at device precision. Bounds are conservative supersets (path points, stroke
 *   width, shadows), and a paint of unknown opacity (gradient, pattern,
 *   image) counts as opaque — so the grid can over-claim coverage, never
 *   under-claim it.
 * - A run is servable iff its ink lies on the surface, inside the current
 *   clip (tracked exactly only while every clip is an axis-aligned rect), is
 *   not fully transparent, and no ink cell was covered — or touched by a
 *   non-`source-over` op or a filter — after the run was drawn.
 * - Text decorations (S3a Task 3c): the painter brackets a decorated piece of
 *   text and its own lines in one scope (`ctx[PAINT_DECORATION]`: 'text' and
 *   'line' alternating, then false). A `cover` mark drawn in a scope's 'line'
 *   phases may be exempted only for runs drawn in that same scope's 'text'
 *   phases, and for a given run only if it is one of the run's OWN lines (drawn
 *   in the 'line' phase that directly follows the run's 'text' phase) or a
 *   CONTINUATION of one: another mark of the scope (a) whose interval across
 *   the run's baseline matches an own line's within 0.01 device px at both
 *   edges (exact collinearity; the slack is for float error only) and (b)
 *   which lies BESIDE every own line it matches, not on it — along the
 *   baseline the two lines' extents, each without the cap allowance the
 *   observer adds to a stroke's ends, overlap by at most 0.01 device px (so
 *   two abutting strokes' boxes overlap by no more than their cap paddings).
 *   That is the same line carried on under a neighbouring segment; a
 *   collinear mark overlapping an own line further is ordinary cover. A mark
 *   whose box was cut by a clip or the surface, or grown by a shadow, a
 *   stroke with square or round caps, and a stroke whose transform at stroke
 *   time is sheared or rotated by other than a multiple of 90° (b and c, or
 *   a and d, not within 1e-6 of zero relative to the matrix scale), has no
 *   cap allowance to discount (its whole box counts as painted). Provenance and
 *   ownership — geometry alone never exempts a mark; any other mark of the
 *   scope, a decoration over any other run, and a run with no own lines get
 *   ordinary cover; malformed sequences record ordinary marks. Further, only
 *   for a run whose baseline is axis-aligned,
 *   only when the mark is a line along that baseline (its side along it
 *   ≥ 2 × its side across it), and only when its thickness across the
 *   baseline is at most max(1.5 × scale px, 12 % of R) — an underline,
 *   strike or overline that leaves the word legible. R is the smaller of the
 *   ink's extent across the baseline and the run's font size in device px
 *   (the px size of `ctx.font` × the transform's scale across the baseline,
 *   read when the run is drawn), so ink inflated by stacked combining marks
 *   does not widen the limits. Decorations are ignored while their merged
 *   extent across the baseline, clipped to the ink, stays ≤ 25 % of R; past
 *   that the run is `covered`. Erase and filter marks, and every other cover,
 *   withhold as before. Text whose baseline is not axis-aligned in device
 *   space, or whose font size cannot be read, gets no exemption (withheld).
 */
import type { PaintObserver } from './render'
import { PAINT_DECORATION, PAINT_MATH, type PaintMathLine } from '../../src/core/text-recording'

export type OcclusionReason = 'covered' | 'clipped' | 'off-surface' | 'composite' | 'filter' | 'nonrect-clip' | 'transparent'
export interface OcclusionEvidence {
  runs: number
  servable: number
  withheld: number
  reasons: Partial<Record<OcclusionReason, number>>
  /** The servable runs' text, in paint order (server-side only; never sent in Stage 1). */
  servableText: string[]
  /** Withheld runs and why (server-side only — for audits and tests). */
  withheldRuns: Array<{ text: string; reason: OcclusionReason }>
}
/** One recorded text run with its verdict (server-side only — the visible-text join's input). */
export interface RunDetail {
  /** Paint order (the observer's sequence number for this run). */
  seq: number
  text: string
  /** Ink hull in device px (the scale bucket applied). */
  ink: { x: number; y: number; width: number; height: number }
  servable: boolean
  reason?: OcclusionReason
}

type Rect = [x0: number, y0: number, x1: number, y1: number]
type Clip = Rect | 'nonrect' | undefined
/** `scope`: the decoration scope that drew this run, and `piece` its 'text'
 * phase within it (the lines of the following 'line' phase are its own). `across`: the device axis perpendicular to its baseline (1 = y for
 * horizontal text, 0 = x for vertical); absent when the baseline is not
 * axis-aligned. `fontPx`: its font size in device px across the baseline;
 * absent when `ctx.font` yields no px size. */
interface Run { seq: number; ink: Rect; text: string; reason?: OcclusionReason; scope?: number; piece?: number; across?: 0 | 1; fontPx?: number; math?: MathRun }
/** A run of text drawn as paths (PAINT_MATH): `key` names its equation (its own paint, never cover for it), `lines` how
 * many lines it has, and `parts` each line drawn on this surface (line 0 is the run's own box). */
interface MathPart { seq: number; ink: Rect; reason?: OcclusionReason }
interface MathRun { key: object; lines: number; parts: Map<number, MathPart>; /** The lines not drawn here were proven visible on the surfaces that hold them (`confirmMath`). */ confirmed?: boolean }
/** A run whose equation continues on another surface: every line drawn here is visible, `have` are their indices. */
export interface MathPending { key: object; lines: number; have: number[] }
/** The lines of an equation whose first line is on another surface: their indices, and why they are not all visible. */
export interface MathContinuation { lines: number[]; reason?: OcclusionReason }

/** Canvas composite modes whose effect is not bounded by the source shape. */
const UNBOUNDED_COMPOSITES = new Set(['copy', 'source-in', 'source-out', 'destination-in', 'destination-atop'])
const EMPTY: Rect = [Infinity, Infinity, -Infinity, -Infinity]
const grow = (r: Rect, x: number, y: number): Rect => [Math.min(r[0], x), Math.min(r[1], y), Math.max(r[2], x), Math.max(r[3], y)]
const pad = (r: Rect, d: number): Rect => [r[0] - d, r[1] - d, r[2] + d, r[3] + d]
const inside = (a: Rect, b: Rect) => a[0] >= b[0] - 0.5 && a[1] >= b[1] - 0.5 && a[2] <= b[2] + 0.5 && a[3] <= b[3] + 0.5
const intersect = (a: Rect, b: Rect): Rect => [Math.max(a[0], b[0]), Math.max(a[1], b[1]), Math.min(a[2], b[2]), Math.min(a[3], b[3])]

/** Alpha of a canvas colour string; undefined for gradients/patterns/unparsed. */
function colorAlpha(style: unknown): number | undefined {
  if (typeof style !== 'string') return undefined
  const s = style.trim().toLowerCase()
  if (s === 'transparent') return 0
  if (/^#[0-9a-f]{6}$/.test(s) || /^#[0-9a-f]{3}$/.test(s)) return 1
  if (/^#[0-9a-f]{8}$/.test(s)) return parseInt(s.slice(7, 9), 16) / 255
  const m = /^rgba?\(([^)]*)\)$/.exec(s) ?? /^hsla?\(([^)]*)\)$/.exec(s)
  if (m) {
    const parts = m[1]!.split(/[\s,/]+/).filter(Boolean)
    if (parts.length < 4) return 1
    const a = parts[3]!
    return a.endsWith('%') ? parseFloat(a) / 100 : parseFloat(a)
  }
  return /^[a-z]+$/.test(s) ? 1 : undefined
}

/** Task 3c decoration rule: thin-mark floor (× scale), thin-mark ratio and union cap (× ink extent). */
const DECORATION_FLOOR_PX = 1.5, DECORATION_RATIO = 0.12, DECORATION_UNION = 0.25
/** A decoration's side along the run's baseline is at least this × its thickness across it. */
const DECORATION_ELONGATION = 2
/** A continuation's edges across the baseline match an own line's within this many device px (float slack: exact collinearity). */
const DECORATION_COLLINEAR_PX = 0.01
/** A continuation's extent along the baseline (cap allowance excluded) overlaps the own line's by at most this many device px (float slack: beside it, not on it). */
const DECORATION_BESIDE_PX = 0.01
/** The px size of a canvas font string (the getter serialises every size as px); undefined when it has none. */
function fontSizePx(font: unknown): number | undefined {
  const m = typeof font === 'string' ? /(?:^|\s)(\d+(?:\.\d+)?|\.\d+)px(?=[\s/]|$)/.exec(font) : null
  const px = m ? Number(m[1]) : NaN
  return px > 0 && Number.isFinite(px) ? px : undefined
}
/** Total length of the union of intervals (sorts `bands` in place). */
function unionLength(bands: Array<[number, number]>): number {
  bands.sort((p, q) => p[0] - q[0])
  let total = 0, s = bands[0]![0], e = bands[0]![1]
  for (const [b0, b1] of bands) {
    if (b0 > e) { total += e - s; s = b0; e = b1 } else e = Math.max(e, b1)
  }
  return total + (e - s)
}

type Grid = 'cover' | 'erase' | 'filter'
/** Thrown from a hooked op once an observer's record budget is spent. */
export class ObserverBudgetExceeded extends Error { constructor() { super('occlusion observer record budget exceeded'); this.name = 'ObserverBudgetExceeded' } }
/**
 * `maxBytes` (optional): a running cap on the observer's records — marks,
 * runs, path elements, clip stack — estimated as they are added (64 B per
 * mark/path element, 96 B + 2 B/char per run, 16 B per saved clip; never
 * decremented). When the next record would pass it, the op throws
 * ObserverBudgetExceeded before recording and `exceeded()` stays true. Unset
 * (every render path) means unlimited.
 * `scale`: the render scale the painter's ctx carries (device px per page
 * px); it scales the decoration floor. Unset means 1.
 */
export function occlusionObserver(width: number, height: number, maxBytes = Number.POSITIVE_INFINITY, scale = 1): PaintObserver & { wrap(ctx: CanvasRenderingContext2D): CanvasRenderingContext2D; evidence(): OcclusionEvidence; runDetails(): RunDetail[]; exceeded(): boolean; mathPending(): MathPending[]; mathContinuations(): Map<object, MathContinuation>; confirmMath(key: object): void; markBoxes(): Array<{ seq: number; grid: 'cover' | 'erase' | 'filter'; box: [number, number, number, number] }> } {
  let spent = 0, over = false
  const charge = (n: number) => {
    if (over || spent + n > maxBytes) { over = true; throw new ObserverBudgetExceeded() }
    spent += n
  }
  /** The coverage "grid" at full precision: every painting op's device box, in
   * sequence order (a 4 px cell grid withheld every spreadsheet cell next to a
   * gridline; a 1 px grid costs ~40 MB per page). */
  /** `scope`/`piece`: set on a cover mark drawn in a decoration scope's 'line'
   * phase — the scope, and the 'text' phase that 'line' phase follows.
   * `cap`/`capAxis`: the cap allowance inside `box` at each end of a single
   * straight axis-aligned butt-capped stroke drawn under an unsheared, right-angle transform, and the device axis it lies along (0 = x);
   * absent for every other mark and for a box that is no longer the stroke's
   * own (cut by a clip or the surface, grown by a shadow). */
  type Mark = { seq: number; box: Rect; grid: Grid; scope?: number; piece?: number; cap?: number; capAxis?: 0 | 1; own?: object }
  const marks: Mark[] = []
  // PAINT_DECORATION scopes: 'text' opens one; it then alternates 'text'
  // (owned runs) and 'line' (owned decoration marks) any number of times
  // until false. 'line' with no open scope, or any other value, is malformed:
  // the open scope (if any) is void — its marks are ordinary — and nothing is
  // owned until false (fail closed).
  let phase: 'idle' | 'text' | 'line' | 'broken' = 'idle', scopeId = 0, pieceId = 0
  const voidScopes = new Set<number>()
  const announce = (v: unknown) => {
    if (v === false) phase = 'idle'
    else if (v === 'text' && phase === 'idle') { phase = 'text'; scopeId++; pieceId++ }
    else if ((v === 'text' || v === 'line') && (phase === 'text' || phase === 'line')) { if (v === 'text') pieceId++; phase = v }
    else { if (phase === 'text' || phase === 'line') voidScopes.add(scopeId); phase = 'broken' }
  }
  const surface: Rect = [0, 0, width, height]
  const runs: Run[] = []
  /** The equation whose glyphs are being drawn (inside a PAINT_MATH `draw`), and each equation's run by key. */
  let drawingMath: object | undefined
  const mathRuns = new Map<object, Run>()
  /** Lines of equations whose line 0 was not drawn on this surface, by equation key. */
  const continuations = new Map<object, Map<number, MathPart>>()
  let seq = 0
  let clip: Clip
  const clipStack: Clip[] = []
  // Current path, in device space: per-subpath bounds (fill) and per-segment
  // bounds (stroke), so a grid of thin lines never claims the cells between them.
  // Join points get the miter allowance; plain segments only half the line width.
  let subpaths: Rect[] = [], segments: Rect[] = [], joins: Array<[number, number]> = [], segInSub = 0
  let cur: [number, number] | undefined, start: [number, number] | undefined
  let pathRects = 0, pathOther = false, pathRect: Rect | undefined

  const same = (a: Rect, b: Rect) => a[0] === b[0] && a[1] === b[1] && a[2] === b[2] && a[3] === b[3]
  const mark = (grid: Grid, r: Rect, cap?: { px: number; axis: 0 | 1 }) => {
    const b = intersect(r, surface)
    if (!(b[2] > b[0] && b[3] > b[1])) return
    charge(64)
    const m: Mark = grid === 'cover' && phase === 'line' ? { seq, box: b, grid, scope: scopeId, piece: pieceId } : { seq, box: b, grid }
    if (cap && m.scope !== undefined && same(b, r)) { m.cap = cap.px; m.capAxis = cap.axis }
    if (drawingMath) m.own = drawingMath
    marks.push(m)
  }
  const overlaps = (a: Rect, b: Rect) => a[0] < b[2] && b[0] < a[2] && a[1] < b[3] && b[1] < a[3]

  function hull(ctx: CanvasRenderingContext2D, x0: number, y0: number, x1: number, y1: number): Rect {
    const t = ctx.getTransform()
    let r = EMPTY
    for (const [x, y] of [[x0, y0], [x1, y0], [x0, y1], [x1, y1]] as const) r = grow(r, t.a * x + t.c * y + t.e, t.b * x + t.d * y + t.f)
    return r
  }
  /** The device axis perpendicular to the text baseline under the current transform, if axis-aligned
   * (a scale/translate, or a rotation by a multiple of 90°: b, c — or a, d — within 1e-6 of zero relative to the others). */
  const baselineAcross = (ctx: CanvasRenderingContext2D): 0 | 1 | undefined => {
    const t = ctx.getTransform()
    const ad = Math.max(Math.abs(t.a), Math.abs(t.d)), bc = Math.max(Math.abs(t.b), Math.abs(t.c))
    if (ad > 0 && bc <= 1e-6 * ad) return 1
    if (bc > 0 && ad <= 1e-6 * bc) return 0
    return undefined
  }
  const axisAligned = (ctx: CanvasRenderingContext2D) => { const t = ctx.getTransform(); return Math.abs(t.b) < 1e-9 && Math.abs(t.c) < 1e-9 }
  /** Extend the current subpath through device points (one segment's hull). */
  const segment = (pts: Array<[number, number]>) => {
    charge(192)
    let r = cur ? grow(EMPTY, cur[0], cur[1]) : EMPTY
    for (const p of pts) r = grow(r, p[0], p[1])
    if (!subpaths.length || !cur) { subpaths.push(r); start = pts[0]; segInSub = 0 }
    else subpaths[subpaths.length - 1] = grow(grow(subpaths[subpaths.length - 1]!, r[0], r[1]), r[2], r[3])
    if (segInSub++ > 0 && cur) joins.push(cur)
    segments.push(r)
    cur = pts[pts.length - 1]
    pathOther = true
  }
  const pts = (ctx: CanvasRenderingContext2D, a: unknown[], n: number) => Array.from({ length: n }, (_, i) => devicePoint(ctx, a[i * 2] as number, a[i * 2 + 1] as number))
  const box = (ctx: CanvasRenderingContext2D, x0: number, y0: number, x1: number, y1: number) => [devicePoint(ctx, x0, y0), devicePoint(ctx, x1, y0), devicePoint(ctx, x1, y1), devicePoint(ctx, x0, y1)]
  const devicePoint = (ctx: CanvasRenderingContext2D, x: number, y: number): [number, number] => { const t = ctx.getTransform(); return [t.a * x + t.c * y + t.e, t.b * x + t.d * y + t.f] }
  /** The transform's largest stretch of any direction (its operator norm, the larger singular value): a
   * user-space vector of length r maps to a device vector no longer than maxScale × r. For a scale or a
   * rotation this is the larger axis scale; under shear it exceeds both column norms. */
  const maxScale = (ctx: CanvasRenderingContext2D) => {
    const t = ctx.getTransform(), s = t.a * t.a + t.b * t.b + t.c * t.c + t.d * t.d, det = t.a * t.d - t.b * t.c
    return Math.sqrt((s + Math.sqrt(Math.max(0, s * s - 4 * det * det))) / 2)
  }

  /** One draw op with conservative device bounds `b`; `paint` = its fill/stroke style. */
  function draw(ctx: CanvasRenderingContext2D, b: Rect, paint: unknown, opts: { erase?: boolean; cap?: { px: number; axis: 0 | 1 } } = {}) {
    seq++
    const stroke = b
    const shadowAlpha = colorAlpha(ctx.shadowColor) ?? 1
    if (shadowAlpha > 0 && (ctx.shadowBlur > 0 || ctx.shadowOffsetX || ctx.shadowOffsetY)) {
      const d = ctx.shadowBlur * 2 + Math.max(Math.abs(ctx.shadowOffsetX), Math.abs(ctx.shadowOffsetY))
      b = pad(b, d)
    }
    // These modes clear the destination OUTSIDE the source too, within the clip.
    if (UNBOUNDED_COMPOSITES.has(ctx.globalCompositeOperation)) b = clip && clip !== 'nonrect' ? clip : surface
    else if (clip && clip !== 'nonrect') b = intersect(b, clip)
    if (ctx.filter && ctx.filter !== 'none') { mark('filter', b); return }
    if (opts.erase || ctx.globalCompositeOperation !== 'source-over') { mark('erase', b); return }
    const alpha = ctx.globalAlpha * (colorAlpha(paint) ?? 1)
    // The cap allowance holds only while the box is still the stroke's own.
    if (alpha >= 0.95) mark('cover', b, opts.cap && same(b, stroke) ? opts.cap : undefined)
  }

  // Every point of a stroke lies within √2 × half the line width of its path in
  // user space (butt/round caps and round/bevel joins within half the width, a
  // square cap's corner at √2 × that), so within strokeHalf of it in device
  // space under any transform (maxScale is the operator norm). A miter join can
  // spike out to miterLimit × half the width at the join point.
  const strokeHalf = (ctx: CanvasRenderingContext2D) => (ctx.lineWidth * maxScale(ctx)) / 2 * Math.SQRT2
  const joinPad = (ctx: CanvasRenderingContext2D) => strokeHalf(ctx) * (ctx.lineJoin === 'miter' ? Math.max(1, ctx.miterLimit) : 1)
  /** The current path's stroke boxes; each contains the stroke's paint. One
   * straight segment that is axis-aligned in device space (no joins), stroked
   * under an axis-aligned scale/translate or a rotation by a multiple of 90°,
   * is exact across the line: half the line width × the pen's scale on the
   * device axis across the segment, each side (the pen is an axis-aligned
   * ellipse there, its extent on device x is hypot(a, c) and on y hypot(b, d)
   * per unit); along it the cap allowance stays, and is discountable (`cap`)
   * when the caps are butt. Under any other transform (shear, other
   * rotations) the pen leans, so the segment keeps the conservative
   * strokeHalf box on every side and has no cap allowance. Every other path
   * keeps the per-segment strokeHalf boxes plus join allowances. */
  function strokeBoxes(ctx: CanvasRenderingContext2D): { boxes: Rect[]; cap?: { px: number; axis: 0 | 1 } } {
    const along = strokeHalf(ctx)
    if (segments.length === 1 && joins.length === 0 && baselineAcross(ctx) !== undefined) {
      const r = segments[0]!, t = ctx.getTransform(), half = ctx.lineWidth / 2
      // Square and round caps paint into the end padding: only a butt end leaves it empty.
      const butt = ctx.lineCap === 'butt'
      if (Math.abs(r[3] - r[1]) < 1e-9) { const across = half * Math.hypot(t.b, t.d); return { boxes: [[r[0] - along, r[1] - across, r[2] + along, r[3] + across]], ...(butt ? { cap: { px: along, axis: 0 as const } } : {}) } }
      if (Math.abs(r[2] - r[0]) < 1e-9) { const across = half * Math.hypot(t.a, t.c); return { boxes: [[r[0] - across, r[1] - along, r[2] + across, r[3] + along]], ...(butt ? { cap: { px: along, axis: 1 as const } } : {}) } }
    }
    return { boxes: [...segments.map((r) => pad(r, along)), ...joins.map(([x, y]) => pad([x, y, x, y], joinPad(ctx)))] }
  }
  /** One op painting several boxes (a multi-segment stroke): one sequence number. `cap`: the one box's cap allowance (strokeBoxes). */
  function draws(ctx: CanvasRenderingContext2D, boxes: Rect[], paint: unknown, cap?: { px: number; axis: 0 | 1 }) {
    if (!boxes.length) return
    draw(ctx, boxes[0]!, paint, boxes.length === 1 && cap ? { cap } : {})
    for (let i = 1; i < boxes.length; i++) { seq--; draw(ctx, boxes[i]!, paint) }
  }

  function text(ctx: CanvasRenderingContext2D, s: unknown, x: number, y: number, stroke: boolean) {
    const str = String(s)
    const m = ctx.measureText(str)
    let ink = hull(ctx, x - m.actualBoundingBoxLeft, y - m.actualBoundingBoxAscent, x + m.actualBoundingBoxRight, y + m.actualBoundingBoxDescent)
    if (stroke) ink = pad(ink, (ctx.lineWidth * maxScale(ctx)) / 2)
    const style = stroke ? ctx.strokeStyle : ctx.fillStyle
    const alpha = ctx.globalAlpha * (colorAlpha(style) ?? 1)
    const run: Run = phase === 'text' ? { seq: seq + 1, ink, text: str, scope: scopeId, piece: pieceId } : { seq: seq + 1, ink, text: str }
    const across = baselineAcross(ctx)
    if (across !== undefined) {
      run.across = across
      // The glyphs' up direction is the text-space y axis: device length hypot(c, d) per px.
      const t = ctx.getTransform(), px = fontSizePx(ctx.font), device = px === undefined ? NaN : px * Math.hypot(t.c, t.d)
      if (device > 0 && Number.isFinite(device)) run.fontPx = device
    }
    if (str.trim() === '' || !(ink[2] > ink[0])) { draw(ctx, ink, style); return }
    if (alpha <= 0.05) run.reason = 'transparent'
    else if (!inside(ink, surface)) run.reason = 'off-surface'
    else if (clip === 'nonrect') run.reason = 'nonrect-clip'
    else if (clip && !inside(ink, clip)) run.reason = 'clipped'
    charge(96 + 2 * str.length)
    runs.push(run)
    draw(ctx, ink, style)
  }

  /** `ctx[PAINT_MATH]`: one line of text the painter draws as paths (an equation). Its glyphs are painted inside
   * `draw`; their marks belong to the equation (`own`) and never cover it. Then the line's box (user space, through
   * the current transform) is checked against surface, clip and paint alpha like fillText's ink, at the next
   * sequence number, so every later op is judged against it. Line 0 records the run (its ink is line 0's box);
   * every other line of the same equation joins it as a part. The run is servable only when all `lines` parts
   * were drawn here and each is visible (`mathVerdict`), or when the caller confirmed the parts drawn on other
   * surfaces visible there (`mathPending`, `confirmMath`). Continuation lines without their line 0 record no text:
   * only their visibility, for the surface that holds line 0 (`mathContinuations`).
   * No decoration exemption (no baseline axis or font size is recorded). */
  function mathLine(ctx: CanvasRenderingContext2D, line: PaintMathLine, draw: () => void) {
    const key = line.equation ?? {}
    const outer = drawingMath
    drawingMath = key
    try { draw() } finally { drawingMath = outer }
    seq++
    const ink = hull(ctx, line.x, line.y, line.x + line.width, line.y + line.height)
    let reason: OcclusionReason | undefined
    if (ctx.globalAlpha * (colorAlpha(line.paint) ?? 1) <= 0.05) reason = 'transparent'
    else if (!(ink[2] > ink[0] && ink[3] > ink[1]) || !inside(ink, surface)) reason = 'off-surface'
    else if (clip === 'nonrect') reason = 'nonrect-clip'
    else if (clip && !inside(ink, clip)) reason = 'clipped'
    const part = reason ? { seq, ink, reason } : { seq, ink }
    if (line.line === 0) {
      const str = String(line.text)
      if (str.trim() === '' || !(ink[2] > ink[0] && ink[3] > ink[1])) return
      charge(96 + 2 * str.length)
      const run: Run = { seq, ink, text: str, math: { key, lines: line.lines, parts: new Map([[0, part]]) } }
      runs.push(run)
      mathRuns.set(key, run)
      return
    }
    const run = mathRuns.get(key)
    if (!run) {
      // A line of an equation that starts on another surface: no text is recorded here, only whether it is visible,
      // for the surface that holds line 0 (`mathContinuations`).
      if (!line.equation) return
      let held = continuations.get(key)
      if (!held) continuations.set(key, held = new Map())
      const known = held.get(line.line)
      // A line announced twice keeps the paint that is not visible: either one hidden withholds the equation.
      if (known) { if (!known.reason && part.reason) held.set(line.line, part); return }
      charge(64)
      held.set(line.line, part)
      return
    }
    if (run.math!.parts.has(line.line)) return
    charge(64)
    run.math!.parts.set(line.line, part)
  }

  /** Why one drawn line of equation `key` is not visible: its own reason, or a later op other than the equation's glyphs over it. */
  function partReason(key: object, part: MathPart): OcclusionReason | undefined {
    if (part.reason) return part.reason
    const later = new Set<Grid>()
    for (const mk of marks) if (mk.seq > part.seq && mk.own !== key && overlaps(mk.box, part.ink)) later.add(mk.grid)
    return later.has('filter') ? 'filter' : later.has('erase') ? 'composite' : later.has('cover') ? 'covered' : undefined
  }

  /** A path-drawn run's verdict: withheld unless every line of its equation was drawn here (or the lines drawn
   * elsewhere were confirmed visible there), and each line's box is visible (its own reason) and covered by no later
   * op other than the equation's own glyphs. */
  function mathVerdict(m: MathRun): OcclusionReason | undefined {
    if (m.parts.size !== m.lines && !m.confirmed) return 'off-surface'
    for (const part of m.parts.values()) {
      const why = partReason(m.key, part)
      if (why) return why
    }
    return undefined
  }

  /** A run's withholding reason, or undefined when it is servable (the one verdict for evidence() and runDetails()). */
  function verdict(r: Run): OcclusionReason | undefined {
    if (r.math) return mathVerdict(r.math)
    if (r.reason) return r.reason
    const later = new Set<Grid>()
    // A decoration is judged on one axis: perpendicular to the run's baseline (a).
    // No orientation or no font size: no exemption. The reference extent is
    // the smaller of the ink's extent on that axis and the font size.
    const a = r.fontPx === undefined ? undefined : r.across, b = a === 1 ? 0 : 1
    const extent = a === undefined ? 0 : Math.min(r.ink[a + 2]! - r.ink[a]!, r.fontPx!)
    const thin = Math.max(DECORATION_FLOOR_PX * scale, DECORATION_RATIO * extent)
    const bands: Array<[number, number]> = []
    // The run's own lines: the marks of the 'line' phase after its 'text' phase.
    const scoped = a !== undefined && r.scope !== undefined && !voidScopes.has(r.scope)
    const own = scoped ? marks.filter((m) => m.scope === r.scope && m.piece === r.piece) : []
    // A foreign mark is a continuation when it is collinear with an own line and beside every own line it is collinear with.
    const collinear = (o: Mark, m: Mark) => Math.abs(o.box[a!]! - m.box[a!]!) <= DECORATION_COLLINEAR_PX && Math.abs(o.box[a! + 2]! - m.box[a! + 2]!) <= DECORATION_COLLINEAR_PX
    /** A mark's extent along the run's baseline, without its stroke-cap allowance. */
    const core = (m: Mark): [number, number] => { const c = m.capAxis === b ? m.cap! : 0; return [m.box[b]! + c, m.box[b + 2]! - c] }
    const beside = (o: Mark, m: Mark) => { const p = core(o), q = core(m); return Math.min(p[1], q[1]) - Math.max(p[0], q[0]) <= DECORATION_BESIDE_PX }
    const eligible = (m: Mark) => {
      if (m.piece === r.piece) return true
      const lines = own.filter((o) => collinear(o, m))
      return lines.length > 0 && lines.every((o) => beside(o, m))
    }
    for (const m of marks) {
      if (!(m.seq > r.seq && overlaps(m.box, r.ink))) continue
      const decoration = scoped && own.length > 0 && m.scope === r.scope && eligible(m)
      const t = decoration ? m.box[a + 2]! - m.box[a]! : 0, along = decoration ? m.box[b + 2]! - m.box[b]! : 0
      if (decoration && along >= DECORATION_ELONGATION * t && t <= thin) bands.push([Math.max(m.box[a]!, r.ink[a]!), Math.min(m.box[a + 2]!, r.ink[a + 2]!)])
      else later.add(m.grid)
    }
    if (bands.length && unionLength(bands) > DECORATION_UNION * extent) later.add('cover')
    return later.has('filter') ? 'filter' : later.has('erase') ? 'composite' : later.has('cover') ? 'covered' : undefined
  }

  function imageRect(args: unknown[]): [number, number, number, number] {
    const img = args[0] as { width?: number; height?: number }
    if (args.length >= 9) return [args[5], args[6], args[7], args[8]] as number[] as [number, number, number, number]
    if (args.length >= 5) return [args[1], args[2], args[3], args[4]] as number[] as [number, number, number, number]
    return [args[1] as number, args[2] as number, img.width ?? 0, img.height ?? 0]
  }

  const hooks: Record<string, (ctx: CanvasRenderingContext2D, a: unknown[]) => void> = {
    save: () => { charge(16); clipStack.push(clip) },
    restore: () => { if (clipStack.length) clip = clipStack.pop() },
    beginPath: () => { subpaths = []; segments = []; joins = []; segInSub = 0; cur = start = undefined; pathRects = 0; pathOther = false; pathRect = undefined },
    moveTo: (c, a) => { charge(64); cur = start = devicePoint(c, a[0] as number, a[1] as number); subpaths.push(grow(EMPTY, cur[0], cur[1])); segInSub = 0 },
    lineTo: (c, a) => segment(pts(c, a, 1)),
    quadraticCurveTo: (c, a) => segment(pts(c, a, 2)),
    bezierCurveTo: (c, a) => segment(pts(c, a, 3)),
    arcTo: (c, a) => segment(pts(c, a, 2)),
    arc: (c, a) => { const [x, y, r] = a as number[]; segment(box(c, x! - r!, y! - r!, x! + r!, y! + r!)) },
    ellipse: (c, a) => { const [x, y, rx, ry] = a as number[]; const r = Math.max(rx!, ry!); segment(box(c, x! - r, y! - r, x! + r, y! + r)) },
    closePath: () => { if (cur && start) { charge(192); segments.push(grow(grow(EMPTY, cur[0], cur[1]), start[0], start[1])); joins.push(cur, start); cur = start } },
    rect: (c, a) => {
      const [x, y, w, h] = a as number[]
      const [p0, p1, p2, p3] = box(c, x!, y!, x! + w!, y! + h!)
      const wasOther = pathOther
      cur = undefined; segment([p0!]); segment([p1!]); segment([p2!]); segment([p3!]); segment([p0!])
      pathOther = wasOther; pathRects++
      if (axisAligned(c)) pathRect = hull(c, x!, y!, x! + w!, y! + h!); else pathOther = true
    },
    roundRect: (c, a) => { const [x, y, w, h] = a as number[]; cur = undefined; segment(box(c, x!, y!, x! + w!, y! + h!)) },
    clip: (_c, a) => {
      const single = a.length === 0 || typeof a[0] === 'string'
      if (single && !pathOther && pathRects === 1 && pathRect && clip !== 'nonrect') clip = clip ? intersect(clip, pathRect) : pathRect
      else clip = 'nonrect'
    },
    // A Path2D argument has unknown geometry: the whole surface.
    fill: (c, a) => draws(c, a.length && typeof a[0] === 'object' ? [surface] : subpaths, c.fillStyle),
    stroke: (c, a) => { if (a.length && typeof a[0] === 'object') return draws(c, [surface], c.strokeStyle); const s = strokeBoxes(c); draws(c, s.boxes, c.strokeStyle, s.cap) },
    fillRect: (c, a) => { const [x, y, w, h] = a as number[]; draw(c, hull(c, x!, y!, x! + w!, y! + h!), c.fillStyle) },
    strokeRect: (c, a) => {
      const [x, y, w, h] = a as number[]
      const [p0, p1, p2, p3] = box(c, x!, y!, x! + w!, y! + h!)
      const edges = [[p0, p1], [p1, p2], [p2, p3], [p3, p0]].map(([u, v]) => pad(grow(grow(EMPTY, u![0], u![1]), v![0], v![1]), strokeHalf(c)))
      for (const q of [p0, p1, p2, p3]) edges.push(pad([q![0], q![1], q![0], q![1]], joinPad(c)))
      draws(c, edges, c.strokeStyle)
    },
    clearRect: (c, a) => { const [x, y, w, h] = a as number[]; draw(c, hull(c, x!, y!, x! + w!, y! + h!), undefined, { erase: true }) },
    fillText: (c, a) => text(c, a[0], a[1] as number, a[2] as number, false),
    strokeText: (c, a) => text(c, a[0], a[1] as number, a[2] as number, true),
    drawImage: (c, a) => { const [x, y, w, h] = imageRect(a); draw(c, hull(c, x, y, x + w, y + h), undefined) },
    // putImageData ignores transform, clip and compositing: it replaces pixels.
    putImageData: (_c, a) => { seq++; const img = a[0] as { width: number; height: number }; const x = a[1] as number, y = a[2] as number; mark('erase', [x, y, x + img.width, y + img.height]) },
  }

  return {
    exceeded: () => over,
    /** The recorded coverage marks' device boxes, in order (server-side only — tests check them against the raster). */
    markBoxes: () => marks.map((m) => ({ seq: m.seq, grid: m.grid, box: [m.box[0], m.box[1], m.box[2], m.box[3]] as [number, number, number, number] })),
    beforeUnit() {},
    afterUnit() {},
    wrap(ctx) {
      return new Proxy(ctx, {
        get(target, key) {
          if (key === PAINT_DECORATION) return announce
          if (key === PAINT_MATH) return (line: PaintMathLine, draw: () => void) => mathLine(target, line, draw)
          const v = Reflect.get(target, key, target)
          if (typeof v !== 'function') return v
          const hook = typeof key === 'string' ? hooks[key] : undefined
          return (...args: unknown[]) => {
            // Bounds use the state BEFORE the op runs (transform, styles, clip).
            if (hook) hook(target, args)
            return Reflect.apply(v, target, args)
          }
        },
        set(target, key, value) { return Reflect.set(target, key, value, target) },
      })
    },
    evidence() {
      const reasons: OcclusionEvidence['reasons'] = {}
      const servableText: string[] = [], withheldRuns: OcclusionEvidence['withheldRuns'] = []
      for (const r of runs) {
        const reason = verdict(r)
        if (reason) { reasons[reason] = (reasons[reason] ?? 0) + 1; withheldRuns.push({ text: r.text, reason }) }
        else servableText.push(r.text)
      }
      return { runs: runs.length, servable: servableText.length, withheld: runs.length - servableText.length, reasons, servableText, withheldRuns }
    },
    /** Equations that start here and continue on another surface, with every line drawn here visible. */
    mathPending(): MathPending[] {
      const out: MathPending[] = []
      for (const r of runs) {
        const m = r.math
        if (!m || m.confirmed || m.parts.size >= m.lines) continue
        if ([...m.parts.values()].some((part) => partReason(m.key, part))) continue
        out.push({ key: m.key, lines: m.lines, have: [...m.parts.keys()].sort((a, b) => a - b) })
      }
      return out
    },
    /** The lines drawn here of equations that start on another surface, and the first reason one is not visible. */
    mathContinuations(): Map<object, MathContinuation> {
      const out = new Map<object, MathContinuation>()
      for (const [key, held] of continuations) {
        let reason: OcclusionReason | undefined
        for (const part of held.values()) { reason = partReason(key, part); if (reason) break }
        out.set(key, { lines: [...held.keys()].sort((a, b) => a - b), ...(reason ? { reason } : {}) })
      }
      return out
    },
    /** The caller proved the equation's other lines visible on the surfaces that hold them: its run here is judged on its own lines. */
    confirmMath(key: object): void {
      const run = mathRuns.get(key)
      if (run?.math) run.math.confirmed = true
    },
    runDetails() {
      return runs.map((r) => {
        const reason = verdict(r)
        const ink = { x: r.ink[0], y: r.ink[1], width: r.ink[2] - r.ink[0], height: r.ink[3] - r.ink[1] }
        return reason ? { seq: r.seq, text: r.text, ink, servable: false, reason } : { seq: r.seq, text: r.text, ink, servable: true }
      })
    },
  }
}
