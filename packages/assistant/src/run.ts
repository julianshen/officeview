import type { DocumentToolsLimits, DocumentToolsOptions, ToolDefinition, ToolError, ToolInputs, ToolName, ViewerRef } from './types'
import { TOOL_NAMES } from './types'
import { bind, clip, DISPOSED, readMember, toToolError, untilClosed, type Binding } from './errors'
import { createQueue, isSlot } from './queue'
import { createWatch, type DocumentWatch } from './watch'
import { getCells } from './tools/cells'
import { goTo, showMatch } from './tools/navigate'
import { getOutline } from './tools/outline'
import { search } from './tools/search'
import { slideshow } from './tools/slideshow'
import { getText } from './tools/text'
import { show, validateInput } from './validate'

export interface ToolContext {
  viewerRef: ViewerRef
  limits: DocumentToolsLimits
  options: DocumentToolsOptions
  /** The document this call was made on; set by `run` for every call that passed validation. */
  binding?: Binding
  /** Aborts when the tools object is disposed. */
  closed?: AbortSignal
}

/** What a tools object keeps for its whole life: its document watch, and the signal `dispose()` aborts. */
export interface ToolsLife {
  watch: DocumentWatch
  closed?: AbortSignal
}

export { DISPOSED } from './errors'

export type ToolHandlers = { [K in ToolName]: (ctx: ToolContext, input: ToolInputs[K]) => Promise<unknown> }

export const HANDLERS: ToolHandlers = {
  get_outline: getOutline,
  get_text: getText,
  get_cells: getCells,
  search,
  show_match: showMatch,
  go_to: goTo,
  slideshow,
}

const ALWAYS_MOVES_VIEW: ReadonlySet<string> = new Set<ToolName>(['go_to', 'show_match', 'search', 'slideshow'])
const MOVES_VIEW_WITH_REVEAL: ReadonlySet<string> = new Set<ToolName>(['get_text', 'get_cells'])

export function movesView(name: string, input: Record<string, unknown>): boolean {
  return ALWAYS_MOVES_VIEW.has(name) || (MOVES_VIEW_WITH_REVEAL.has(name) && input.reveal === true)
}

/** Every message `run` answers, whoever wrote it, is at most 400 characters. */
function capped(result: unknown): unknown {
  if (typeof result !== 'object' || result === null) return result
  const message = readMember(result, 'message')
  if (typeof readMember(result, 'error') !== 'string' || typeof message !== 'string') return result
  const cut = clip(message)
  return cut === message ? result : { ...result, message: cut }
}

export function createRun(
  ctx: ToolContext,
  definitions: readonly ToolDefinition[],
  handlers: ToolHandlers = HANDLERS,
  life: ToolsLife = { watch: createWatch() },
): (name: string, input: unknown) => Promise<unknown> {
  const byName = new Map(definitions.map((d) => [d.name, d]))
  const queue = createQueue()
  const { watch, closed } = life
  const live: ToolContext = { ...ctx, closed }
  const disposed = () => closed?.aborted === true
  return async (name, input) => capped(await dispatch(name, input).catch(toToolError))

  async function dispatch(name: string, input: unknown): Promise<unknown> {
    if (disposed()) return DISPOSED
    const def = typeof name === 'string' ? byName.get(name) : undefined
    if (!def) {
      const error: ToolError = { error: 'unknown-tool', message: `No tool named ${show(name)}. The tools are: ${TOOL_NAMES.join(', ')}.` }
      return error
    }
    const checked = validateInput(def, input)
    if (!checked.ok) return checked.error
    const handler = handlers[def.name as ToolName] as (ctx: ToolContext, input: unknown) => Promise<unknown>
    const place = movesView(def.name, checked.input) ? queue.reserve() : undefined
    if (place && !isSlot(place)) return place
    try {
      const binding = bind(watch, ctx.viewerRef, closed)
      const bound: ToolContext = { ...live, binding }
      if (place) {
        const stop = untilClosed(closed)
        const turn = await Promise.race([place.start, stop.closed]).finally(stop.cancel)
        if (turn) return turn
      }
      const controller = await binding.ready
      if (disposed()) return DISPOSED
      if ('error' in controller) return controller
      return await handler(bound, checked.input)
    } catch (failure) {
      return toToolError(failure)
    } finally {
      place?.done()
    }
  }
}
