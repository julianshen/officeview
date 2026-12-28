import type { FormatAllocation } from '../formula/format'
import type { XlsxCellStyle } from '../types'

/** The calling operation's aggregate budget, never a per-cell allowance. */
export interface FormatBudget {
  reserve(bytes: number): void
  release(bytes: number): void
  retain?(targets: readonly object[], bytes: number, commit: () => void, kind?: 'diagnostic'): void
  /** Ends a retained target's charge now: its owner dropped it (no GC wait). */
  settle?(target: object): void
}

/** A CF paint host: the logical box, the fill under it, and (icons, Ruling S4-L) the un-inset text width and the cell
 * as laid out. Type-only: the eager side never imports the lazy painter. */
type CfHost = { x: number; y: number; width: number; height: number; fill?: string; textWidth?: number; cell?: Pick<import('../types').XlsxCell, 'value' | 'valueIsError' | 'style'> }

/** One prepared current-generation effective format for a source batch (Task 9).
 * Implementations live in lazy modules; eager consumers only call these methods.
 * `describe` returns borrowed facts owned (and charged) by the scope: callers must
 * not retain it past `dispose`. Absence of a scope, or an undefined per-cell
 * answer, always means base formatting (fail closed). */
export interface EffectiveFormatScope {
  readonly paintLayer?: import('../tableStyles/regionLayer').RegionStyleLayer
  /** Admitted source-space coverage for blank CF cells in a paged painter. */
  readonly regions?: readonly { minRow: number; maxRow: number; minCol: number; maxCol: number }[]
  /** Live content version the scope was prepared under (cfGen). */
  readonly gen: number
  /** Admitted bytes this scope retains, released by `dispose`. */
  readonly bytes: number
  /** Current-generation effective style, or the base when CF does not win. */
  effectiveStyle(row: number, col: number, base: XlsxCellStyle | undefined): XlsxCellStyle | undefined
  /** What wins at the cell, as facts for the viewer to word, or undefined when nothing applies. */
  describe(row: number, col: number): import('../cf/describe').CfDescriptor | undefined
  /** Current-generation data-bar descriptor (Ruling S3-S), or undefined when no bar paints the cell. */
  barAt?(row: number, col: number): import('../cf/model').CfBarDescriptor | undefined
  /** Paints the scope's bars (the paged painter's `CfPaintBatch.paintBars`, Task 22). */
  paintBars?(ctx: CanvasRenderingContext2D, cellRect: (row: number, col: number) => { x: number; y: number; width: number; height: number; fill?: string } | undefined,
    visible: { r0: number; c0: number; r1: number; c1: number }, scale: { zoom: number; dpr: number; output?: 'logical' | 'device' }): boolean
  /** Ruling S3-O: whether the canvas hides this cell's value text in this host at this scale (`CfPaintBatch.hidesTextAt`). */
  hidesTextAt?(row: number, col: number, host: CfHost, scale: { zoom: number; dpr: number; output?: 'logical' | 'device' }): boolean
  /** Current-generation icon descriptor where the icon paints (Ruling S4-L), or undefined (`CfPaintBatch.iconAt`). */
  iconAt?(row: number, col: number): import('../cf/model').CfIconDescriptor | undefined
  /** Paints the scope's icons after its bars (`CfPaintBatch.paintIcons`, Task 29). */
  paintIcons?(ctx: CanvasRenderingContext2D, cellRect: (row: number, col: number) => CfHost | undefined,
    visible: { r0: number; c0: number; r1: number; c1: number }, scale: { zoom: number; dpr: number; output?: 'logical' | 'device' }): boolean
  /** The text inset of a host whose icon paints there, else undefined (`CfPaintBatch.textInsetAt`). */
  textInsetAt?(row: number, col: number, host: CfHost, scale: { zoom: number; dpr: number; output?: 'logical' | 'device' }): { left: number; right: number } | undefined
  /** The static/print layout of one CF cell on its one host (`CfPaintBatch.layoutCell`, Task 29 fix round 1). */
  layoutCell?(ctx: CanvasRenderingContext2D, sheet: import('../types').XlsxSheet, cell: import('../types').XlsxCell, x: number, y: number, w: number, h: number,
    measured: (font: string, text: string) => number, overflow: { left: number; right: number } | undefined, scale: { zoom: number; dpr: number; output?: 'logical' | 'device' }):
    { layout: import('./textLayout').CellBodyLayout; host: CfHost }
  dispose(): void
}

/** Keep builders charged through the synchronous consumer of their output. */
export function withFormatWorkspace<T>(budget: FormatBudget, run: (allocation: FormatAllocation) => T): T {
  let held = 0, pending = 0
  const flush = () => { if (pending) { budget.release(pending); held -= pending; pending = 0 } }
  const allocation: FormatAllocation = {
    allocate: bytes => { flush(); budget.reserve(bytes); held += bytes },
    // A helper's old argument remains aliased until it returns to its caller.
    release: bytes => { pending += bytes },
    ...(budget.retain ? { retain: (targets: readonly object[], bytes: number, commit: () => void, kind?: 'diagnostic') => {
      flush()
      budget.retain!(targets, bytes, commit, kind)
      held -= bytes
    } } : {}),
  }
  try { return run(allocation) }
  finally { if (held) budget.release(held) }
}
