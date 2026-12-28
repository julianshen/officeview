/**
 * Task 1 (spec §6.8): the PostCSS scoping stage. Every selector the shipped
 * stylesheet emits must contain [data-ov-theme-root]; @property is dropped and
 * the --tw-* fallback becomes an unlayered, scoped rule.
 */
import { describe, expect, it } from 'vitest'
import postcss from 'postcss'
import css from '../src/styles/officeview.css?inline'
import { isOvEntry, isScopedSelector, scopeOvCss, unscopedSelectors } from '../scripts/postcss-ov-scope'

const SCOPE = ':is([data-ov-theme-root], [data-ov-theme-root] *)'

// Real tailwindcss 4.3.3 output for prefix(ov) (captured from a scratch compile).
const PROPERTIES_OUTPUT = `@layer properties;
.ov\\:border {
  border-style: var(--tw-border-style);
  border-width: 1px;
}
@property --tw-border-style {
  syntax: "*";
  inherits: false;
  initial-value: solid;
}
@property --tw-shadow {
  syntax: "*";
  inherits: false;
  initial-value: 0 0 #0000;
}
@layer properties {
  @supports ((-webkit-hyphens: none) and (not (margin-trim: inline))) or ((-moz-orient: inline) and (not (color:rgb(from red r g b)))) {
    *, ::before, ::after, ::backdrop {
      --tw-border-style: solid;
      --tw-shadow: 0 0 #0000;
    }
  }
}`

function selectorsOf(out: string): string[] {
  const list: string[] = []
  postcss.parse(out).walkRules((rule) => { list.push(...rule.selectors) })
  return list
}

describe('ovCssScope (spec §6.8)', () => {
  it('drops @property and rescopes the properties fallback', () => {
    const out = scopeOvCss(PROPERTIES_OUTPUT)
    expect(out).not.toContain('@property')
    expect(out).not.toContain('@layer')
    expect(out).not.toContain('@supports')
    const root = postcss.parse(out)
    const rules: postcss.Rule[] = []
    root.walkRules((r) => { rules.push(r) })
    // The fallback is unlayered, unconditional and placed before the utilities.
    expect(rules[0].parent?.type).toBe('root')
    expect(rules[0].selectors).toEqual([
      '[data-ov-theme-root]',
      '[data-ov-theme-root] *',
      '[data-ov-theme-root] ::before',
      '[data-ov-theme-root] ::after',
    ])
    const decls: string[] = []
    rules[0].walkDecls((d) => { decls.push(`${d.prop}: ${d.value}`) })
    expect(decls).toEqual(['--tw-border-style: solid', '--tw-shadow: 0 0 #0000'])
    expect(rules[1].selector).toBe(`.ov\\:border${SCOPE}`)
    expect(unscopedSelectors(out)).toEqual([])
  })

  it('appends the theme-root scope to utility selectors, variants and pseudo-elements', () => {
    const table: [input: string, expected: string][] = [
      ['.ov\\:flex { display: flex; }', `.ov\\:flex${SCOPE}`],
      ['@media (hover: hover) { .ov\\:hover\\:bg-hover:hover { background-color: var(--ov-color-hover); } }', `.ov\\:hover\\:bg-hover${SCOPE}:hover`],
      ['.ov\\:placeholder\\:text-muted::placeholder { color: var(--ov-color-muted); }', `.ov\\:placeholder\\:text-muted${SCOPE}::placeholder`],
      ['@media (pointer: coarse) { .ov\\:coarse\\:min-h-11 { min-height: calc(4px * 11); } }', `.ov\\:coarse\\:min-h-11${SCOPE}`],
      ['@media (prefers-reduced-motion: reduce) { .ov\\:motion-reduce\\:transition-none { transition-property: none; } }', `.ov\\:motion-reduce\\:transition-none${SCOPE}`],
      ['@media (hover: hover) { .ov\\:group-hover\\:flex:is(:where(.ov\\:group):hover *) { display: flex; } }', `.ov\\:group-hover\\:flex${SCOPE}:is(:where(.ov\\:group):hover *)`],
      ['.ov\\:bg-accent\\/50 { background-color: var(--ov-color-accent); }', `.ov\\:bg-accent\\/50${SCOPE}`],
    ]
    for (const [input, expected] of table) {
      const out = scopeOvCss(input)
      expect(selectorsOf(out), input).toEqual([expected])
      expect(unscopedSelectors(out), input).toEqual([])
    }
    // At-rule wrappers survive untouched.
    expect(scopeOvCss(table[3][0])).toContain('@media (pointer: coarse)')
    // Author rules that already carry the scope are left alone.
    const base = '[data-ov-theme-root] :is(button, input) { font: inherit; }'
    expect(selectorsOf(scopeOvCss(base))).toEqual(['[data-ov-theme-root] :is(button, input)'])
  })

  // tailwindcss 4.3.4 moved the utility inside the group/peer wrapper.
  it('scopes group and peer utilities that Tailwind wraps in :is()', () => {
    const group = ':is(:where(.ov\\:group):hover .ov\\:group-hover\\:flex)'
    const peer = ':is(:where(.ov\\:peer):checked ~ .ov\\:peer-checked\\:flex)'
    const nested = `:is(:where(.ov\\:group):hover ${peer})`
    const table: [input: string, expected: string][] = [
      [group, `${group}${SCOPE}`],
      [peer, `${peer}${SCOPE}`],
      [nested, `${nested}${SCOPE}`],
      [`${group}:focus`, `${group}${SCOPE}:focus`],
      [`${group}::before`, `${group}${SCOPE}::before`],
    ]
    for (const [input, expected] of table) {
      const out = scopeOvCss(`@media (hover: hover) { ${input} { display: flex; } }`)
      expect(selectorsOf(out), input).toEqual([expected])
      expect(unscopedSelectors(out), input).toEqual([])
      expect(selectorsOf(scopeOvCss(out)), input).toEqual([expected])
    }
  })

  it('a wrapped group utility matches only inside the theme root', () => {
    const utility = 'ov:group-focus-within:flex'
    const markup = `<div class="ov:group"><input><span class="${utility}"></span></div>`
    const page = document.createElement('div')
    page.innerHTML = `<section>${markup}</section><section data-ov-theme-root>${markup}</section>`
    document.body.appendChild(page)
    try {
      const [selector] = selectorsOf(scopeOvCss(':is(:where(.ov\\:group):focus-within .ov\\:group-focus-within\\:flex) { display: flex; }'))
      const [host, themed] = [...page.querySelectorAll('section')].map((section) => ({
        input: section.querySelector('input')!, span: section.querySelector('span')!,
      }))
      themed.input.focus()
      expect(themed.span.matches(selector)).toBe(true)
      host.input.focus()
      expect(host.span.matches(selector)).toBe(false)
    } finally {
      page.remove()
    }
  })

  it('refuses an :is() rule whose target is not an officeview utility', () => {
    for (const selector of [
      ':is(button, input)',
      ':is(.ov\\:group button)',
      ':is(.ov\\:flex, button)',
      ':is(:where(.ov\\:group):hover .ov\\:flex) ~ div',
    ]) expect(() => scopeOvCss(`${selector} { color: red }`), selector).toThrow(/unscoped/)
  })

  it('places the --tw-* fallback before a wrapped utility', () => {
    const wrapped = ':is(:where(.ov\\:group):hover .ov\\:group-hover\\:border)'
    const out = scopeOvCss(PROPERTIES_OUTPUT.replace('.ov\\:border {', `${wrapped} {`))
    expect(selectorsOf(out)).toEqual([
      '[data-ov-theme-root]',
      '[data-ov-theme-root] *',
      '[data-ov-theme-root] ::before',
      '[data-ov-theme-root] ::after',
      `${wrapped}${SCOPE}`,
    ])
  })

  it('unscopedSelectors reports any rule without [data-ov-theme-root] (mutation)', () => {
    expect(unscopedSelectors('.x{}')).toEqual(['.x'])
    expect(unscopedSelectors(':root{}')).toEqual([':root'])
    expect(unscopedSelectors('[data-ov-theme-root], .y {}')).toEqual(['.y'])
    expect(unscopedSelectors('@media print { .z {} }')).toEqual(['.z'])
    expect(unscopedSelectors(`.ov\\:flex${SCOPE}{}`)).toEqual([])
    // keyframe steps are not selectors
    expect(unscopedSelectors('@keyframes spin { from { opacity: 0 } to { opacity: 1 } }')).toEqual([])
    // A selector the transform cannot scope fails loudly instead of shipping unscoped.
    expect(() => scopeOvCss(':where(.ov\\:space-x-2 > :not(:last-child)) { margin: 0 }')).toThrow(/unscoped/)
  })

  it('the validator rejects selectors that can reach outside the theme root (review R1)', () => {
    const rejected = [
      ':not([data-ov-theme-root]) button',
      'body:not([data-ov-theme-root])',
      '[data-ov-theme-root] ~ div',
      '[data-ov-theme-root] + *',
      '[data-ov-theme-root]+button',
      // Ancestor-prefixed: rejected by design (the root must be leftmost).
      'body [data-ov-theme-root]',
      ':has([data-ov-theme-root])',
      'div:has(> [data-ov-theme-root])',
      `.ov\\:x${SCOPE} ~ div`,
      ':where(.a, [data-ov-theme-root])',
      '[data-ov-theme-root=x]',
      '.x',
      ':root',
    ]
    for (const selector of rejected) {
      expect(isScopedSelector(selector), selector).toBe(false)
      expect(unscopedSelectors(`${selector}{}`), selector).toEqual([selector])
    }
    // The transform refuses to ship them.
    expect(() => scopeOvCss('body:not([data-ov-theme-root]) { color: red }')).toThrow(/unscoped/)
    expect(() => scopeOvCss('[data-ov-theme-root] + button { color: red }')).toThrow(/unscoped/)
  })

  it('the root marker counts only as an attribute name, never inside a value (re-review R2)', () => {
    const probe = '[data-label="[data-ov-theme-root]"]'
    // Why it must be rejected: it matches host elements in a document with no theme root.
    const host = document.createElement('div')
    host.innerHTML = '<button data-label="[data-ov-theme-root]">host</button>'
    document.body.appendChild(host)
    expect(document.querySelector('[data-ov-theme-root]')).toBeNull()
    expect(host.querySelector(probe)).toBe(host.firstElementChild)
    host.remove()
    expect(isScopedSelector(probe)).toBe(false)
    expect(unscopedSelectors(`${probe}{color:red}`)).toEqual([probe])
    expect(() => scopeOvCss(`${probe}{color:red}`)).toThrow(/unscoped/)
    // Same for a quoted value elsewhere, a namespaced or valued root attribute,
    // nesting, and selectors the parser cannot read (fail closed).
    for (const selector of [
      "[title='[data-ov-theme-root] x'] button",
      '[data-ov-theme-root="1"]',
      '[*|data-ov-theme-root]',
      '& [data-ov-theme-root]',
      '[data-ov-theme-root',
      '',
    ]) expect(isScopedSelector(selector), selector).toBe(false)
    // The attribute name is case-insensitive in HTML.
    expect(isScopedSelector('[DATA-OV-THEME-ROOT] button')).toBe(true)
  })

  it('the validator accepts every form the stylesheet emits (dev, minified and browser-serialised)', () => {
    const accepted = [
      ':where([data-ov-theme-root])',
      ':where([data-ov-theme-root][data-ov-theme=dark])',
      ':where([data-ov-theme-root][data-ov-theme="system"])',
      '[data-ov-theme-root]',
      '[data-ov-theme-root] *',
      '[data-ov-theme-root] ::before',
      '[data-ov-theme-root] :after',
      '[data-ov-theme-root] :where(*:not([data-officeview-root]))',
      '[data-ov-theme-root] :where(:not([data-officeview-root]))',
      '[data-ov-theme-root] :is(button, input, select, textarea)',
      '[data-ov-theme-root] input:where([type=checkbox], [type=radio])',
      '[data-ov-theme-root] > a ~ b',
      `.ov\\:flex${SCOPE}`,
      '.ov\\:flex:is([data-ov-theme-root],[data-ov-theme-root] *)',
      `.ov\\:hover\\:bg-hover${SCOPE}:hover`,
      `.ov\\:placeholder\\:text-muted${SCOPE}::placeholder`,
      `.ov\\:group-hover\\:flex${SCOPE}:is(:where(.ov\\:group):hover *)`,
    ]
    for (const selector of accepted) expect(isScopedSelector(selector), selector).toBe(true)
  })

  it('isOvEntry matches the entry with or without Vite queries and nothing else', () => {
    const table: [string | undefined, boolean][] = [
      ['/a/src/styles/officeview.css', true],
      ['/a/src/styles/officeview.css?inline', true],
      ['/a/src/styles/officeview.css?direct', true],
      ['/a/src/styles/officeview.css?inline&used', true],
      ['C:\\a\\src\\styles\\officeview.css?inline', true],
      ['/a/src/styles/officeview.css#x', true],
      ['/a/src/styles/other.css?inline', false],
      ['/a/src/styles/officeview.css.map', false],
      ['/a/src/other/officeview.css', false],
      [undefined, false],
    ]
    for (const [id, expected] of table) expect(isOvEntry(id), String(id)).toBe(expected)
  })

  it('the ?inline compiled stylesheet is scoped (pipeline placement)', () => {
    expect(css.length).toBeGreaterThan(0)
    expect(unscopedSelectors(css)).toEqual([])
    expect(css).not.toContain('@property')
    expect(css).not.toMatch(/:root|:host/)
    const scoped = selectorsOf(css).filter((s) => s.startsWith('.ov\\:') && s.endsWith(SCOPE))
    expect(scoped.length).toBeGreaterThan(0)
  })
})
