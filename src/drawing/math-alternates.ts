/** The equation alternates of drawing shapes (`mathAlternate`, kept beside the saved picture by the parsers). */
import { emuToPx } from '../core/geometry'
import type { MathContextLike } from '../core/math-types'
import type { MathAlternate, SceneGroupTransform } from './scene'
import type { DrawingTextBody } from './text'
import { bindTextBodyMath, mathRefusal, textBodyHasInterior } from './text-layout'

/** The members of a PowerPoint or Excel shape this walk reads; group shapes carry their children. */
export interface MathAlternateHolder {
  mathAlternate?: unknown
  children?: Iterable<MathAlternateHolder>
}

/** Whether any shape, or any shape inside a group, keeps an equation Choice beside its saved picture. */
export function hasMathAlternates(shapes: Iterable<MathAlternateHolder>): boolean {
  for (const shape of shapes) {
    if (shape.mathAlternate !== undefined) return true
    if (shape.children && hasMathAlternates(shape.children)) return true
  }
  return false
}

/** A shape of an equation Choice: its placement, its text and, for a group, its frame and children. */
interface ChoiceShape {
  textBody?: DrawingTextBody; xEmu?: number; yEmu?: number; widthEmu?: number; heightEmu?: number; rotationDeg?: number; transformValid?: boolean
  group?: SceneGroupTransform; children?: readonly ChoiceShape[]
  /** A picture, or a picture fill: the image walks index only the shapes drawn without the Choice, so this one has no image. */
  image?: unknown
}

const holdsEquation = (body: DrawingTextBody) => body.paragraphs.some(paragraph => paragraph.runs.some(run => run.math))
const treeHoldsEquation = (shape: ChoiceShape): boolean => (!!shape.textBody && holdsEquation(shape.textBody)) || (shape.children ?? []).some(treeHoldsEquation)
const treeHoldsImage = (shape: ChoiceShape): boolean => shape.image !== undefined || (shape.children ?? []).some(treeHoldsImage)

/** Whether the scene painter returns before painting `shape` and its children (the checks of scene-paint `paintNode`). */
function scenePainterSkips(shape: ChoiceShape): boolean {
  const x = emuToPx(shape.xEmu as number), y = emuToPx(shape.yEmu as number), w = emuToPx(shape.widthEmu as number), h = emuToPx(shape.heightEmu as number)
  if (shape.transformValid === false || ![x, y, w, h, shape.rotationDeg ?? 0].every(Number.isFinite) || w < 0 || h < 0) return true
  const group = shape.group
  if (!group) return false
  if (![group.ext.width, group.ext.height, group.chExt.width, group.chExt.height].every(Number.isFinite)
    || group.ext.width < 0 || group.ext.height < 0 || group.chExt.width <= 0 || group.chExt.height <= 0) return true
  return ![group.ext.width / group.chExt.width, group.ext.height / group.chExt.height, emuToPx(group.chOff.x), emuToPx(group.chOff.y)].every(Number.isFinite)
}

/**
 * Which representation a shape with an equation alternate paints: the Choice's shapes, or the saved picture. The
 * picture has a `reason` when the equations could have been drawn but one of them can't (no reason: no math context).
 */
export type MathAlternateResolution<S> = { use: 'choice'; shapes: S[] } | { use: 'fallback'; reason?: string }

const resolutions = new WeakMap<MathContextLike, WeakMap<object, MathAlternateResolution<unknown>>>()

/** Why a Choice shape, or any shape in it, can't draw its equations with `math`; undefined when all can. */
function choiceRefusal(shape: ChoiceShape, math: MathContextLike): string | undefined {
  // The shape's own width bounds its text lines (a group child's width is in its group's child space, unscaled).
  const width = shape.widthEmu !== undefined && Number.isFinite(shape.widthEmu) ? emuToPx(shape.widthEmu) : undefined
  // The scene painter skips a shape (or group) it can't place, and the text painter a body its insets leave no room in
  // (scene-paint paintNode, text-paint paintTextBody): an equation in it would vanish with the fallback already replaced.
  if (scenePainterSkips(shape) && treeHoldsEquation(shape)) return 'an equation\'s shape or group has no valid placement'
  if (shape.textBody && holdsEquation(shape.textBody) && !textBodyHasInterior(shape.textBody, width!, emuToPx(shape.heightEmu!))) return 'an equation\'s text box insets leave no room for its text'
  const own = shape.textBody ? mathRefusal(shape.textBody, math, width) : undefined
  if (own !== undefined) return own
  for (const child of shape.children ?? []) {
    const refusal = choiceRefusal(child, math)
    if (refusal !== undefined) return refusal
  }
  return undefined
}

/** How many equations the parsed Choice shapes read (math runs), inside groups too. */
function parsedEquations(shapes: readonly ChoiceShape[]): number {
  let n = 0
  for (const shape of shapes) {
    for (const paragraph of shape.textBody?.paragraphs ?? []) for (const run of paragraph.runs) if (run.math) n++
    n += parsedEquations(shape.children ?? [])
  }
  return n
}

/**
 * The representation of `shape` with the math context `math`: its equation Choice only when every equation of every
 * text body in it can be drawn, else the whole shape keeps its picture. Remembered per context and shape, so the
 * answer `getPaintables` diagnoses up front is the one painting uses.
 */
export function resolveMathAlternate<S>(shape: S & { mathAlternate?: MathAlternate<S> }, math: MathContextLike | undefined): MathAlternateResolution<S> {
  const alternate = shape.mathAlternate
  if (!alternate || !math) return { use: 'fallback' }
  let byShape = resolutions.get(math)
  if (!byShape) resolutions.set(math, byShape = new WeakMap())
  const known = byShape.get(shape)
  if (known) return known as MathAlternateResolution<S>
  let resolved: MathAlternateResolution<S> = { use: 'choice', shapes: alternate.choice }
  // Every equation the Choice holds must have been read: one in a wrapper the text parser does not read would vanish.
  const read = parsedEquations(alternate.choice as ChoiceShape[])
  if (alternate.incomplete) resolved = { use: 'fallback', reason: 'the equation Choice could not be read in full (drawing budget or nesting limit)' }
  else if (read === 0 || read !== alternate.equations) resolved = { use: 'fallback', reason: `the Choice holds ${alternate.equations} equation(s) and ${read} could be read` }
  // Pictures are indexed and decoded from the shapes drawn without the Choice only: one in the Choice would lose its image.
  else if ((alternate.choice as ChoiceShape[]).some(treeHoldsImage)) resolved = { use: 'fallback', reason: 'the equation Choice holds a picture, which is not loaded' }
  else for (const choice of alternate.choice) {
    const reason = choiceRefusal(choice as ChoiceShape, math)
    if (reason !== undefined) { resolved = { use: 'fallback', reason }; break }
  }
  byShape.set(shape, resolved)
  return resolved
}

/** The shapes a paint walks: top-level shapes and, inside groups, their children. */
interface AlternateTree { mathAlternate?: MathAlternate<AlternateTree>; children?: readonly AlternateTree[] }

/**
 * Resolves every equation alternate among `shapes` (inside groups too) with `math`, and whether one of them keeps
 * its picture with a reason: a unit to report in `mathDiagnostics`. Painting then reuses these resolutions.
 */
export function mathAlternatesRefused(shapes: readonly AlternateTree[], math: MathContextLike | undefined): boolean {
  let refused = false
  for (const shape of shapes) {
    const resolved = shape.mathAlternate ? resolveMathAlternate(shape, math) : undefined
    if (resolved?.use === 'fallback' && resolved.reason !== undefined) refused = true
    if (shape.children && mathAlternatesRefused(shape.children, math)) refused = true
  }
  return refused
}

/** Binds every text body of a Choice shape (inside groups too) to the math context that draws its equations. */
function bindChoice(shape: ChoiceShape, math: MathContextLike): void {
  if (shape.textBody) bindTextBodyMath(shape.textBody, math)
  for (const child of shape.children ?? []) bindChoice(child, math)
}

/**
 * `shapes` with each equation's saved picture replaced by the shapes of its equation Choice (inside groups too), for
 * a renderer that must see real shapes before it paints: the slideshow plans layers, bounds and animation targets from
 * the shape list. A Choice that can't be drawn keeps its picture, as in `resolveMathAlternate`. The Choice text is
 * bound to `math`, so it is drawn wherever it is laid out. Returns `shapes` itself when nothing changes; never
 * changes the shapes it was given.
 */
export function drawnEquationShapes<S extends { mathAlternate?: MathAlternate<S>; children?: S[] }>(shapes: S[], math: MathContextLike | undefined): S[] {
  if (!math) return shapes
  let out: S[] | undefined
  for (let index = 0; index < shapes.length; index++) {
    const shape = shapes[index]
    const resolved = shape.mathAlternate ? resolveMathAlternate(shape, math) : undefined
    if (resolved?.use === 'choice') {
      out ??= shapes.slice(0, index)
      for (const choice of resolved.shapes) { bindChoice(choice as ChoiceShape, math); out.push(choice) }
      index += shape.mathAlternate!.fallbackCount - 1
      continue
    }
    const children = shape.children ? drawnEquationShapes(shape.children, math) : undefined
    if (children && children !== shape.children) {
      out ??= shapes.slice(0, index)
      out.push({ ...shape, children })
    } else out?.push(shape)
  }
  return out ?? shapes
}
