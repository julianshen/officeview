import { withController } from '../errors'
import type { ToolContext } from '../run'
import { cutText } from './cut'

export function getOutline(ctx: ToolContext): Promise<unknown> {
  return withController(ctx, async (controller) => {
    const outline = await controller.outline()
    if ('error' in outline) return outline
    const { outlineItems: cap, snippetChars } = ctx.limits
    const result: Record<string, unknown> = { kind: outline.kind, count: outline.count, copy_allowed: outline.copyAllowed }
    let truncated = false
    if (outline.titles) {
      truncated ||= outline.titles.length > cap
      result.titles = outline.titles.slice(0, cap).map((t) => ({ slide: t.slide + 1, text: cutText(t.text, snippetChars) }))
    }
    if (outline.headings) {
      truncated ||= outline.headings.length > cap
      result.headings = outline.headings.slice(0, cap).map((h) => ({ level: h.level, text: cutText(h.text, snippetChars) }))
    }
    if (outline.hidden) {
      truncated ||= outline.hidden.length > cap
      result.hidden = outline.hidden.slice(0, cap).map((page) => page + 1)
    }
    if (outline.sheets) {
      truncated ||= outline.sheets.length > cap
      result.sheets = outline.sheets.slice(0, cap)
    }
    result.truncated = truncated
    return result
  })
}
