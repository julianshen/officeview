import { createDefinitions } from './definitions'
import { resolveLimits } from './limits'
import { createRun } from './run'
import { createWatch } from './watch'
import type { DocumentTools, DocumentToolsOptions, ViewerRef } from './types'

export type { DocumentTools, DocumentToolsLimits, DocumentToolsOptions, ToolDefinition, ToolError } from './types'

export function createDocumentTools(viewerRef: ViewerRef, options: DocumentToolsOptions = {}): DocumentTools {
  const limits = resolveLimits(options.limits)
  const watch = createWatch()
  const closing = new AbortController()
  const run = createRun({ viewerRef, limits, options }, createDefinitions(limits), undefined, { watch, closed: closing.signal })
  return {
    definitions: createDefinitions(limits),
    run,
    dispose() {
      closing.abort()
      watch.dispose()
    },
  }
}
