/**
 * Injects the compiled, scoped stylesheet's theme contract into every jsdom
 * test (plan Global Constraints, test split): token values and the
 * --ov-sentinel the viewer's missing-stylesheet check reads come from the
 * real pipeline.
 *
 * Only the contract, by default: the token rules (light, dark, system) and
 * the print guard — the rules product code keys off when the sentinel is
 * present (canvasColors reads the tokens; PagedChrome leaves a denied print
 * to the stylesheet's @media print rule). jsdom resolves getComputedStyle by
 * matching every rule against the element, and Testing Library calls it for
 * every candidate of every role query (accessible names, isInaccessible), so
 * the ~150 utility and base rules made the whole suite about 1.4x slower
 * (full CI-equivalent run in a Linux container: 449 s vs 320 s) and the
 * longest viewer tests ~2.5x slower (policy eviction: 4.7 s vs 1.9 s;
 * getComputedStyle time 3,066 ms vs 428 ms), past vitest's 5 s timeout on
 * GitHub's runner. A file that asserts on utility or base-rule styles calls
 * installFullStylesheet() at module scope.
 */
import css from '../../src/styles/officeview.css?inline'

export const STYLE_ELEMENT_ID = 'officeview-test-styles'

const isContract = (rule: CSSRule): boolean => rule instanceof CSSMediaRule
  ? rule.media.mediaText === 'print' || Array.from(rule.cssRules).every(isContract)
  : rule instanceof CSSStyleRule && rule.selectorText.startsWith(':where([data-ov-theme-root]')

/**
 * jsdom does not compute color-mix(). The stylesheet writes the paper washes
 * as `color-mix(in srgb, var(--ov-accent) N%, transparent)`, which the CSS
 * pipeline compiles to a plain fallback plus a nested
 * `@supports (color: color-mix(...))` block; jsdom takes the fallback (the
 * opaque accent) and drops every declaration after the nested block. So the
 * nested blocks and those fallbacks are removed here, and every token rule
 * that names an accent gets the washes as the rgba() a browser arrives at.
 * The shares repeat the light block's (tests/ui-theme-foundation.test.tsx
 * pins those); real engines are covered by tests/browser/appearance-matrix.spec.ts.
 */
const WASHES: Record<string, number> = { 'selection-fill': 0.12, 'find': 0.14, 'text-selection': 0.28 }
function resolveWashes(text: string): string {
  return text
    .replace(/@supports \(color:\s*color-mix\(in lab,\s*red,\s*red\)\)\s*\{[^{}]*\}/g, '')
    .replace(/--ov-color-(?:selection-fill|find|text-selection):\s*(?:var\(--ov-accent\)|color-mix\([^;{}]*\));?/g, '')
    .replace(/--ov-accent:\s*#([0-9a-f]{6});?/gi, (declaration, hex: string) => {
      const n = parseInt(hex, 16)
      const washes = Object.entries(WASHES).map(([name, share]) => `--ov-color-${name}:rgba(${n >> 16},${n >> 8 & 255},${n & 255},${String(share).replace(/^0/, '')});`).join('')
      return `${declaration.replace(/;?$/, ';')}${washes}`
    })
}
const resolved = resolveWashes(css)

if (typeof document !== 'undefined' && !document.getElementById(STYLE_ELEMENT_ID)) {
  const style = document.createElement('style')
  style.id = STYLE_ELEMENT_ID
  style.textContent = resolved
  document.head.appendChild(style)
  const sheet = style.sheet!
  for (let i = sheet.cssRules.length - 1; i >= 0; i--) if (!isContract(sheet.cssRules[i])) sheet.deleteRule(i)
}

/** The whole compiled stylesheet (utilities and base rules too), for this file. */
export function installFullStylesheet(): void {
  const style = document.getElementById(STYLE_ELEMENT_ID)
  if (style) style.textContent = resolved
}
