import { describe, expect, it } from 'vitest'
import { DEFAULT_LIMITS, resolveLimits } from '../src/limits'

describe('resolveLimits', () => {
  it('returns the defaults without overrides', () => {
    expect(resolveLimits(undefined)).toEqual(DEFAULT_LIMITS)
  })

  it('falls back to the default for values that are not finite numbers of at least 1', () => {
    for (const bad of [Number.NaN, Number.POSITIVE_INFINITY, Number.NEGATIVE_INFINITY, 0, -5, 0.5, '9' as never, null as never]) {
      expect(resolveLimits({ textChars: bad, slideshowStartMs: bad }), String(bad)).toEqual(DEFAULT_LIMITS)
    }
  })

  it('floors a fractional value', () => {
    expect(resolveLimits({ cells: 10.9 }).cells).toBe(10)
  })

  it('clamps slideshowStartMs to the largest delay a timer accepts', () => {
    expect(resolveLimits({ slideshowStartMs: 2147483647 }).slideshowStartMs).toBe(2147483647)
    expect(resolveLimits({ slideshowStartMs: 2147483648 }).slideshowStartMs).toBe(2147483647)
    expect(resolveLimits({ slideshowStartMs: 1e12 }).slideshowStartMs).toBe(2147483647)
  })
})

describe('textChars floor', () => {
  it('raises textChars below 2 to 2, so a surrogate pair always fits', () => {
    expect(resolveLimits({ textChars: 1 }).textChars).toBe(2)
    expect(resolveLimits({ textChars: 1.9 }).textChars).toBe(2)
    expect(resolveLimits({ textChars: 2 }).textChars).toBe(2)
    expect(resolveLimits({ cells: 1 }).cells).toBe(1)
  })
})
