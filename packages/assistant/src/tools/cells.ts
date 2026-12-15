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
    const result: Record<string, unknown> = {
      sheet: read.sheet,
      range: read.range,
      cells: read.cells.slice(0, cap).map((c) => ({ ref: c.ref, text: c.text })),
    }
    if (read.unavailable) result.unavailable = [...read.unavailable]
    result.truncated = read.truncated || read.cells.length > cap
    return result
  })
}
