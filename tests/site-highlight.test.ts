/** The docs site's snippet highlighter: string tokens, and no blow-up on unterminated strings. */
import { describe, expect, it } from 'vitest'
import { tokenize } from '../site/src/highlight'

const strings = (code: string) => tokenize(code, 'tsx').filter(([cls]) => cls === 'tok-s').map(([, text]) => text)

describe('tokenize', () => {
  it('classes a typical snippet', () => {
    expect(tokenize(`const a = <Doc file="x" /> // hi`, 'tsx').filter(([cls]) => cls)).toEqual([
      ['tok-k', 'const'], ['tok-p', '='], ['tok-t', '<Doc'], ['tok-a', 'file'], ['tok-p', '='], ['tok-s', '"x"'], ['tok-t', '/>'], ['tok-c', '// hi'],
    ])
  })
  it.each(['"', "'", '`'])('reads escapes inside a %s string', (q) => {
    for (const body of ['', 'plain', `a\\${q}b`, '\\\\', `\\\\\\${q}`, '\\n\\t', '\\u00e9']) {
      const s = q + body + q
      expect(strings(`f(${s}, 1)`)).toEqual([s])
    }
  })
  it('spans lines only in a template literal, also after a backslash', () => {
    expect(strings('`a\nb`')).toEqual(['`a\nb`'])
    expect(strings('`a\\\nb`')).toEqual(['`a\\\nb`'])
    expect(strings('"a\nb"')).toEqual([])
  })
  it('keeps every character of the source', () => {
    const code = 'const s = "it\\"s" + `x${y}` // end\n"open\\'
    expect(tokenize(code, 'ts').map(([, text]) => text).join('')).toBe(code)
  })
  it.each(['"', "'", '`'])('does not blow up on an unterminated %s string of escapes', (q) => {
    // The short input first: exponential matching fails here in seconds instead of hanging on the long one.
    for (const n of [30, 20_000]) {
      const code = q + '\\!'.repeat(n)
      const start = performance.now()
      expect(tokenize(code, 'tsx').map(([, text]) => text).join('') === code).toBe(true)
      expect(performance.now() - start).toBeLessThan(2_000)
    }
  })
})
