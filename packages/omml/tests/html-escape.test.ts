/** The review sheet and the MathML test aid put text into element content and quoted attributes. */
import { describe, expect, it } from 'vitest'
import { escapeHtml } from './helpers/html'

describe('escapeHtml', () => {
  it('escapes the five characters that end text or a quoted attribute', () => {
    expect(escapeHtml(`a&b<c>d"e'f`)).toBe('a&amp;b&lt;c&gt;d&quot;e&#39;f')
  })

  it('a value with quotes cannot leave a double- or single-quoted attribute', () => {
    const value = `x" onerror="alert(1)' y`
    expect(`<img src="${escapeHtml(value)}">`).not.toMatch(/src="[^"]*"\s+onerror/)
    expect(escapeHtml(value)).not.toMatch(/["']/)
  })

  it('escapes an ampersand once, before the entities it introduces', () => {
    expect(escapeHtml('&lt;')).toBe('&amp;lt;')
  })
})
