import { withController } from '../errors'
import type { ToolContext } from '../run'
import type { ToolInputs } from '../types'
import { locate } from './locate'

const isHighSurrogate = (unit: number) => unit >= 0xd800 && unit <= 0xdbff

function cutSnippet(text: string, max: number): string {
  if (text.length <= max) return text
  let end = Math.max(0, max - 1)
  if (end > 0 && isHighSurrogate(text.charCodeAt(end - 1))) end -= 1
  return `${text.slice(0, end)}…`
}

export function search(ctx: ToolContext, input: ToolInputs['search']): Promise<unknown> {
  const { searchMatches, snippetChars } = ctx.limits
  return withController(ctx, async (controller) => {
    const found = await controller.search(input.query, { caseSensitive: input.case_sensitive ?? false, limit: searchMatches })
    if ('error' in found) return found
    const kind = controller.where().kind
    const shown = found.matches.slice(0, searchMatches)
    const matches = shown.map((m) => {
      const out: Record<string, unknown> = { match: m.index + 1, ...locate(kind, m.page, m.sheet) }
      if (m.cell !== undefined) out.cell = m.cell
      if (m.snippet !== undefined) out.snippet = cutSnippet(m.snippet, snippetChars)
      return out
    })
    return { query: found.query, total: found.total, truncated: found.total > shown.length, matches }
  })
}
