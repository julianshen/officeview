import type { OfficeViewerHandle } from 'officeview'

export interface ToolDefinition {
  name: string
  description: string
  input_schema: Record<string, unknown>
}

export type ToolError = { error: string; message: string; retry?: true }

export interface DocumentToolsLimits {
  textChars: number
  searchMatches: number
  snippetChars: number
  cells: number
  outlineItems: number
  slideshowStartMs: number
}

export interface DocumentToolsOptions {
  limits?: Partial<DocumentToolsLimits>
  requestSlideshow?: (opts: { from?: number; signal: AbortSignal }) => Promise<'started' | 'dismissed'>
}

export interface DocumentTools {
  readonly definitions: readonly ToolDefinition[]
  run(name: string, input: unknown): Promise<unknown>
  /**
   * Retires this tools object: removes its listener from the viewer, ends a pending `slideshow start` with needs-user
   * (aborting its hook's signal), and makes every later `run` answer `disposed`. Safe to call more than once.
   */
  dispose(): void
}

export interface ViewerRef {
  readonly current: OfficeViewerHandle | null
}

export const TOOL_NAMES = ['get_outline', 'get_text', 'get_cells', 'search', 'show_match', 'go_to', 'slideshow'] as const
export type ToolName = (typeof TOOL_NAMES)[number]

export interface ToolInputs {
  get_outline: Record<string, never>
  get_text: { page?: number; slide?: number; offset?: number; reveal?: boolean }
  get_cells: { sheet?: string; sheet_number?: number; range: string; reveal?: boolean }
  search: { query: string; case_sensitive?: boolean }
  show_match: { match: number }
  go_to: { page?: number; slide?: number; sheet?: string; sheet_number?: number }
  slideshow: { action: 'start' | 'next' | 'previous' | 'go_to' | 'exit'; slide?: number }
}
