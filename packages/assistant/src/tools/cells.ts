import { withController } from '../errors'
import type { ToolContext } from '../run'
import type { ToolInputs } from '../types'
import { oneBased } from './messages'

export function getCells(ctx: ToolContext, input: ToolInputs['get_cells']): Promise<unknown> {
  const sheet = input.sheet !== undefined ? input.sheet : (input.sheet_number as number) - 1
  return withController(ctx, async (controller) => {
    const read = await controller.cells(sheet, input.range, { reveal: input.reveal ?? false })
    if ('error' in read) return oneBased(read, { sheet: { name: input.sheet, number: input.sheet_number }, unit: 'page' }, controller)
    const cap = ctx.limits.cells
    const cellsCut = read.cells.length > cap
    const result: Record<string, unknown> = {
      sheet: read.sheet,
      range: read.range,
      cells: read.cells.slice(0, cap).map((c) => ({ ref: c.ref, text: c.text })),
    }
    const cut = cellsCut ? positionOf(read.cells[cap].ref) : undefined
    const before = (read.unavailable ?? []).filter((ref) => {
      if (!cellsCut) return true
      const at = positionOf(ref)
      return at !== undefined && cut !== undefined && (at.row < cut.row || (at.row === cut.row && at.col < cut.col))
    })
    const unavailable = before.slice(0, cap)
    if (unavailable.length > 0) result.unavailable = unavailable
    result.truncated = read.truncated || cellsCut || unavailable.length < (read.unavailable?.length ?? 0)
    return result
  })
}

const A1 = /^\$?([A-Za-z]{1,3})\$?(\d+)$/

/** Row and column of an A1 reference, for row-major order; undefined for anything else. */
function positionOf(ref: string): { row: number; col: number } | undefined {
  const m = A1.exec(ref)
  if (!m) return undefined
  let col = 0
  for (const letter of m[1].toUpperCase()) col = col * 26 + (letter.charCodeAt(0) - 64)
  return { row: Number(m[2]), col }
}
