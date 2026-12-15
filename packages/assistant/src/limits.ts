import type { DocumentToolsLimits } from './types'

export const DEFAULT_LIMITS: DocumentToolsLimits = {
  textChars: 8000,
  searchMatches: 20,
  snippetChars: 160,
  cells: 500,
  outlineItems: 200,
  slideshowStartMs: 120000,
}

const MAX_TIMER_MS = 2147483647

export function resolveLimits(overrides: Partial<DocumentToolsLimits> | undefined): DocumentToolsLimits {
  const limits = { ...DEFAULT_LIMITS }
  if (!overrides) return limits
  for (const key of Object.keys(DEFAULT_LIMITS) as Array<keyof DocumentToolsLimits>) {
    const value = overrides[key]
    if (typeof value === 'number' && Number.isFinite(value) && value >= 1) limits[key] = key === 'slideshowStartMs' ? Math.min(Math.floor(value), MAX_TIMER_MS) : Math.floor(value)
  }
  return limits
}
