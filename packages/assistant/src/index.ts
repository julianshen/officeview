import { createDefinitions } from './definitions'
import { resolveLimits } from './limits'
import { createRun } from './run'
import type { DocumentTools, DocumentToolsOptions, ViewerRef } from './types'

export type { DocumentTools, DocumentToolsLimits, DocumentToolsOptions, ToolDefinition, ToolError } from './types'

export function createDocumentTools(viewerRef: ViewerRef, options: DocumentToolsOptions = {}): DocumentTools {
  const limits = resolveLimits(options.limits)
  const definitions = createDefinitions(limits)
  return { definitions, run: createRun({ viewerRef, limits, options }, definitions) }
}
