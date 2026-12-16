import type { ViewerTarget } from 'officeview'
import { withController } from '../errors'
import type { ToolContext } from '../run'
import type { ToolInputs } from '../types'
import { locate, sheetsNamed } from './locate'
import { oneBased, unitOf, type Unit } from './messages'

export function showMatch(ctx: ToolContext, input: ToolInputs['show_match']): Promise<unknown> {
  return withController(ctx, async (controller) => {
    const shown = await controller.showMatch(input.match - 1)
    if ('error' in shown) return oneBased(shown, { match: input.match, unit: unitOf(controller) }, controller)
    const position = controller.where()
    const sheet = position.page === shown.page ? position.sheet : undefined
    const named = position.kind === 'sheets' ? await sheetsNamed(controller, sheet) : true
    return { match: input.match, ...locate(position.kind, shown.page, sheet, named) }
  })
}

function targetOf(input: ToolInputs['go_to']): ViewerTarget {
  if (input.page !== undefined) return { page: input.page - 1 }
  if (input.slide !== undefined) return { slide: input.slide - 1 }
  if (input.sheet !== undefined) return { sheet: input.sheet }
  return { sheet: (input.sheet_number as number) - 1 }
}

export function goTo(ctx: ToolContext, input: ToolInputs['go_to']): Promise<unknown> {
  const target = targetOf(input)
  return withController(ctx, async (controller) => {
    const position = await controller.goTo(target)
    if ('error' in position) {
      const unit: Unit = input.slide !== undefined ? 'slide' : 'page'
      const number = input.page ?? input.slide
      const sheet = input.sheet !== undefined || input.sheet_number !== undefined ? { name: input.sheet, number: input.sheet_number } : undefined
      return oneBased(position, { page: number === undefined ? undefined : { unit, number }, sheet, unit }, controller)
    }
    const named = position.kind === 'sheets' ? await sheetsNamed(controller, position.sheet) : true
    const result: Record<string, unknown> = {
      kind: position.kind,
      ...locate(position.kind, position.page, position.sheet, named),
      count: position.count,
      presenting: position.presenting,
    }
    if (position.cell !== undefined) result.cell = position.cell
    return result
  })
}
