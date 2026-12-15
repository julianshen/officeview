import type { DocumentToolsLimits, DocumentToolsOptions, ToolDefinition, ToolError, ToolInputs, ToolName, ViewerRef } from './types'
import { TOOL_NAMES } from './types'
import { toToolError } from './errors'
import { createQueue } from './queue'
import { getCells } from './tools/cells'
import { goTo, showMatch } from './tools/navigate'
import { getOutline } from './tools/outline'
import { search } from './tools/search'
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
  search,
  show_match: showMatch,
  go_to: goTo,
  slideshow: notReady,
}

const ALWAYS_MOVES_VIEW: ReadonlySet<string> = new Set<ToolName>(['go_to', 'show_match', 'search', 'slideshow'])
const MOVES_VIEW_WITH_REVEAL: ReadonlySet<string> = new Set<ToolName>(['get_text', 'get_cells'])

function movesView(name: string, input: Record<string, unknown>): boolean {
  return ALWAYS_MOVES_VIEW.has(name) || (MOVES_VIEW_WITH_REVEAL.has(name) && input.reveal === true)
}

export function createRun(
  ctx: ToolContext,
  definitions: readonly ToolDefinition[],
  handlers: ToolHandlers = HANDLERS,
): (name: string, input: unknown) => Promise<unknown> {
  const byName = new Map(definitions.map((d) => [d.name, d]))
  const queue = createQueue()
  return async (name, input) => {
    const def = typeof name === 'string' ? byName.get(name) : undefined
    if (!def) {
      const error: ToolError = { error: 'unknown-tool', message: `No tool named ${show(name)}. The tools are: ${TOOL_NAMES.join(', ')}.` }
      return error
    }
    const checked = validateInput(def, input)
    if (!checked.ok) return checked.error
    const handler = handlers[def.name as ToolName] as (ctx: ToolContext, input: unknown) => Promise<unknown>
    try {
      return await (movesView(def.name, checked.input) ? queue.enqueue(() => handler(ctx, checked.input)) : handler(ctx, checked.input))
    } catch (failure) {
      return toToolError(failure)
    }
  }
}
