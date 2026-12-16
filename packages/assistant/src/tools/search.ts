import { withController } from '../errors'
import type { ToolContext } from '../run'
import type { ToolInputs } from '../types'
import { cutText } from './cut'
import { locate, sheetsNamed } from './locate'

export function search(ctx: ToolContext, input: ToolInputs['search']): Promise<unknown> {
  const { searchMatches, snippetChars } = ctx.limits
  return withController(ctx, async (controller) => {
    const found = await controller.search(input.query, { caseSensitive: input.case_sensitive ?? false, limit: searchMatches })
    if ('error' in found) return found
    const kind = controller.where().kind
    const shown = found.matches.slice(0, searchMatches)
    const named = kind === 'sheets' && shown.some((m) => m.sheet === undefined) ? await sheetsNamed(controller) : true
    const matches = shown.map((m) => {
      const out: Record<string, unknown> = { match: m.index + 1, ...locate(kind, m.page, m.sheet, named) }
      if (m.cell !== undefined) out.cell = m.cell
      if (m.snippet !== undefined) out.snippet = cutText(m.snippet, snippetChars)
      return out
    })
    return { query: found.query, total: found.total, truncated: found.total > shown.length, matches }
  })
}
