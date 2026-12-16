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
/** A surrogate pair is two UTF-16 units; a cut never splits one, so a text piece must hold at least two. */
const MIN_TEXT_CHARS = 2

export function resolveLimits(overrides: Partial<DocumentToolsLimits> | undefined): DocumentToolsLimits {
  const limits = { ...DEFAULT_LIMITS }
  if (!overrides) return limits
  for (const key of Object.keys(DEFAULT_LIMITS) as Array<keyof DocumentToolsLimits>) {
    const value = overrides[key]
    if (typeof value === 'number' && Number.isFinite(value) && value >= 1) limits[key] = Math.floor(value)
  }
  limits.slideshowStartMs = Math.min(limits.slideshowStartMs, MAX_TIMER_MS)
  limits.textChars = Math.max(limits.textChars, MIN_TEXT_CHARS)
  return limits
}
