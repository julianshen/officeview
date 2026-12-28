import { describe, expect, it } from 'vitest'
import { english, marked } from '../src/debug/marked'
import { fmt } from '../src/i18n/fmt'
import type { Fmt, ViewerMessages } from '../src/i18n/types'
import { SAMPLES } from './helpers/i18n-samples'
import { unmarked } from './helpers/unmarked'

const f = fmt('en-US')
const text = (table: ViewerMessages, key: string): string => {
  const m = table[key as keyof ViewerMessages] as string | ((args: unknown, f: Fmt) => string)
  return typeof m === 'string' ? m : m(SAMPLES[key as keyof typeof SAMPLES], f)
}

describe('the test language', () => {
  it('is at least 40% longer, keeps every value, and is marked once', () => {
    expect(Object.keys(marked)).toEqual(Object.keys(english))
    for (const key of Object.keys(english)) {
      const plain = text(english, key), long = text(marked, key)
      expect(long, key).toMatch(/^⟦[^⟦⟧]+⟧$/)
      expect(long, key).toContain(plain)
      expect(long.length, key).toBeGreaterThanOrEqual(plain.length * 1.4)
    }
  })
  it('can still wrap: no added word is longer than ten letters', () => {
    const added = text(marked, 'errors.unknownFile').replace(text(english, 'errors.unknownFile'), '')
    for (const word of added.replace(/[⟦⟧]/g, '').split(' ')) expect(word.length).toBeLessThanOrEqual(10)
  })
})

describe('unmarked', () => {
  const page = (html: string) => { const root = document.createElement('div'); root.innerHTML = html; return root }
  it('reports text, spoken attributes, and words beside a marked text', () => {
    expect(unmarked(page('<p>Zoom</p><button aria-label="Close" title="Shut">x</button><input placeholder="Search…"><b>⟦Page⟧ of many</b>')))
      .toEqual(['Zoom', 'aria-label: Close', 'title: Shut', 'placeholder: Search…', '⟦Page⟧ of many'])
  })
  it('skips numbers, signs, marked text, styles and the text of the document', () => {
    expect(unmarked(page('<p>100%</p><p>3 / 10</p><i title="⟦Zoom⟧">⟦Zoom xx⟧</i><style>a{color:red}</style><q data-doc title="Budget">Budget <b>2026 plan</b></q>'), '[data-doc]')).toEqual([])
  })
  it('reads the attributes of the root itself', () => {
    const root = page(''); root.setAttribute('aria-label', 'Viewer')
    expect(unmarked(root)).toEqual(['aria-label: Viewer'])
  })
})
