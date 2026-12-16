import type { ViewerTarget } from 'officeview'
import { withController } from '../errors'
import type { ToolContext } from '../run'
import type { ToolError, ToolInputs } from '../types'
import { oneBased, type Unit } from './messages'

const isHighSurrogate = (unit: number) => unit >= 0xd800 && unit <= 0xdbff
const isLowSurrogate = (unit: number) => unit >= 0xdc00 && unit <= 0xdfff

function pairStart(text: string, index: number): number {
  return index > 0 && index < text.length && isLowSurrogate(text.charCodeAt(index)) && isHighSurrogate(text.charCodeAt(index - 1)) ? index - 1 : index
}

function cutEnd(text: string, start: number, cap: number): number {
  const end = pairStart(text, Math.min(start + cap, text.length))
  return end > start ? end : Math.min(start + 2, text.length)
}

export function getText(ctx: ToolContext, input: ToolInputs['get_text']): Promise<unknown> {
  const label = input.page !== undefined ? { page: input.page } : { slide: input.slide as number }
  const target: ViewerTarget = input.page !== undefined ? { page: input.page - 1 } : { slide: (input.slide as number) - 1 }
  return withController(ctx, async (controller) => {
    const read = await controller.text(target, { reveal: input.reveal ?? false })
    if ('error' in read) {
      const unit: Unit = input.page !== undefined ? 'page' : 'slide'
      return oneBased(read, { page: { unit, number: (input.page ?? input.slide) as number }, unit }, controller)
    }
    const text = read.text
    const requested = input.offset ?? 0
    if (requested > text.length) {
      const error: ToolError = {
        error: 'bad-input',
        message: `get_text: "offset" ${requested} is past the end of the text, which is ${text.length} characters long.`,
      }
      return error
    }
    const start = pairStart(text, requested)
    const end = cutEnd(text, start, ctx.limits.textChars)
    const result: Record<string, unknown> = { ...label, text: text.slice(start, end), truncated: end < text.length }
    if (end < text.length) {
      result.next_offset = end
      result.total_chars = text.length
    }
    return result
  })
}
