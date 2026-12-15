import type { DocumentToolsLimits, DocumentToolsOptions, ToolDefinition, ToolError, ToolInputs, ToolName, ViewerRef } from './types'
import { TOOL_NAMES } from './types'
import { getCells } from './tools/cells'
import { getOutline } from './tools/outline'
import { getText } from './tools/text'
import { show, validateInput } from './validate'

export interface ToolContext {
  viewerRef: ViewerRef
  limits: DocumentToolsLimits
  options: DocumentToolsOptions
}

export type ToolHandlers = { [K in ToolName]: (ctx: ToolContext, input: ToolInputs[K]) => Promise<unknown> }

const notReady = async (): Promise<ToolError> => ({ error: 'not-ready', message: 'not implemented', retry: true })

export const HANDLERS: ToolHandlers = {
  get_outline: getOutline,
  get_text: getText,
  get_cells: getCells,
  search: notReady,
  show_match: notReady,
  go_to: notReady,
  slideshow: notReady,
}

export function createRun(
  ctx: ToolContext,
  definitions: readonly ToolDefinition[],
  handlers: ToolHandlers = HANDLERS,
): (name: string, input: unknown) => Promise<unknown> {
  const byName = new Map(definitions.map((d) => [d.name, d]))
  return async (name, input) => {
    const def = typeof name === 'string' ? byName.get(name) : undefined
    if (!def) {
      const error: ToolError = { error: 'unknown-tool', message: `No tool named ${show(name)}. The tools are: ${TOOL_NAMES.join(', ')}.` }
      return error
    }
    const checked = validateInput(def, input)
    if (!checked.ok) return checked.error
    const handler = handlers[def.name as ToolName] as (ctx: ToolContext, input: unknown) => Promise<unknown>
    return handler(ctx, checked.input)
  }
}
