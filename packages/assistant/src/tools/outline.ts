import { withController } from '../errors'
import type { ToolContext } from '../run'

export function getOutline(ctx: ToolContext): Promise<unknown> {
  return withController(ctx, async (controller) => {
    const outline = await controller.outline()
    if ('error' in outline) return outline
    const cap = ctx.limits.outlineItems
    const result: Record<string, unknown> = { kind: outline.kind, count: outline.count, copy_allowed: outline.copyAllowed }
    let truncated = false
    if (outline.titles) {
      truncated ||= outline.titles.length > cap
      result.titles = outline.titles.slice(0, cap).map((t) => ({ slide: t.slide + 1, text: t.text }))
    }
    if (outline.headings) {
      truncated ||= outline.headings.length > cap
      result.headings = outline.headings.slice(0, cap).map((h) => ({ level: h.level, text: h.text }))
    }
    if (outline.sheets) result.sheets = [...outline.sheets]
    result.truncated = truncated
    return result
  })
}
