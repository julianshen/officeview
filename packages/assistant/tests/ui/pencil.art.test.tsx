/**
 * The drawn pencil: the seven state cues, the barrel colour in both themes, the pointing pose that keeps the face
 * upright, and reduced motion. Runs in jsdom under the root vitest config.
 */
import { afterEach, describe, expect, it, vi } from 'vitest'
import { cleanup, render } from '@testing-library/react'
import { PENCIL_NAMES, Pencil } from '../../src/ui/Pencil'
import { ASSISTANT_CSS, PENCIL_PALETTE } from '../../src/ui/styles'
import { THEME_DEFAULTS } from '../../../../src/styles/tokens'
import type { PencilState } from '../../src/ui/index'

afterEach(() => {
  cleanup()
  vi.unstubAllGlobals()
})

const STATES: readonly PencilState[] = ['idle', 'listening', 'thinking', 'working', 'pointing', 'done', 'unsure']

const CUES = ['.rays', '.scribble', '.listen', '.thought', '.star', '.done-mouth', '.unsure', '.unsure-mouth'] as const

const EXPECTED_CUES: Record<PencilState, readonly string[]> = {
  idle: [],
  listening: ['.listen'],
  thinking: ['.thought'],
  working: ['.scribble'],
  pointing: ['.rays'],
  done: ['.star', '.done-mouth'],
  unsure: ['.unsure', '.unsure-mouth'],
}

function pencil(state: PencilState, point?: 'left' | 'up' | 'down') {
  const { container } = render(<Pencil state={state} point={point} />)
  const root = container.querySelector('svg[role="img"]') as SVGSVGElement
  expect(root).not.toBeNull()
  return { container, root }
}

function stubReducedMotion(reduce: boolean) {
  vi.stubGlobal('matchMedia', (query: string) => ({
    matches: reduce && query.includes('prefers-reduced-motion: reduce'),
    media: query,
    onchange: null,
    addEventListener: () => undefined,
    removeEventListener: () => undefined,
    addListener: () => undefined,
    removeListener: () => undefined,
    dispatchEvent: () => false,
  }))
}

function animated(root: ParentNode): Element[] {
  return [...root.querySelectorAll('*')].filter((el) => {
    if (el.hasAttribute('data-ov-assistant-motion')) return true
    const style = getComputedStyle(el)
    return (style.animationName !== '' && style.animationName !== 'none') || (style.animation !== '' && style.animation !== 'none')
  })
}

function luminance(hex: string): number {
  const [r, g, b] = [1, 3, 5].map((i) => parseInt(hex.slice(i, i + 2), 16) / 255).map((c) => (c <= 0.03928 ? c / 12.92 : ((c + 0.055) / 1.055) ** 2.4))
  return 0.2126 * r + 0.7152 * g + 0.0722 * b
}

function ratio(a: string, b: string): number {
  const [hi, lo] = [luminance(a), luminance(b)].sort((x, y) => y - x)
  return (hi + 0.05) / (lo + 0.05)
}

/** The CSS outside the `no-preference` motion block: what applies when motion is reduced. */
function cssWithoutMotion(): string {
  const start = ASSISTANT_CSS.indexOf('@media (prefers-reduced-motion: no-preference)')
  expect(start).toBeGreaterThanOrEqual(0)
  let depth = 0
  let end = start
  for (let i = ASSISTANT_CSS.indexOf('{', start); i < ASSISTANT_CSS.length; i++) {
    if (ASSISTANT_CSS[i] === '{') depth++
    if (ASSISTANT_CSS[i] === '}' && --depth === 0) {
      end = i + 1
      break
    }
  }
  return ASSISTANT_CSS.slice(0, start) + ASSISTANT_CSS.slice(end)
}

function ruleBody(css: string, selector: string): string {
  const start = css.indexOf(selector)
  expect(start, `no rule for ${selector}`).toBeGreaterThanOrEqual(0)
  return css.slice(css.indexOf('{', start) + 1, css.indexOf('}', start))
}

function declared(selector: string, property: string): string {
  const match = new RegExp(`${property}:\\s*([^;]+);`).exec(ruleBody(ASSISTANT_CSS, selector))
  expect(match, `${selector} declares ${property}`).not.toBeNull()
  return match![1]
}

function hexIn(value: string): string {
  const match = /#[0-9a-f]{6}/i.exec(value)
  expect(match, `"${value}" has a hex colour`).not.toBeNull()
  return match![0].toLowerCase()
}

/** What the stylesheet draws, by theme: the barrel, the face ink and the limbs. */
function rendered(theme: 'light' | 'dark') {
  const theming = theme === 'light' ? '.ov-assistant {' : '.ov-assistant-root[data-ov-theme=dark] {'
  return {
    body: hexIn(declared(theming, '--ov-assistant-barrel')),
    limb: hexIn(declared(theming, '--ov-assistant-limb-default')),
    ink: hexIn(declared('.ov-assistant .ov-pencil {', '--ink')),
  }
}

describe('state cues', () => {
  for (const state of STATES) {
    it(`${state} draws ${EXPECTED_CUES[state].join(' + ') || 'no extra cue'} and the face`, () => {
      const { root } = pencil(state)
      expect(root.getAttribute('data-state')).toBe(state)
      for (const cue of CUES) {
        expect(root.querySelector(cue) !== null, `${state}: ${cue}`).toBe(EXPECTED_CUES[state].includes(cue))
      }
      expect(root.querySelectorAll('.face .eye').length).toBe(2)
      const plainMouth = root.querySelector('.face .mouth') !== null
      expect(plainMouth, `${state}: plain mouth`).toBe(state !== 'done' && state !== 'unsure')
    })
  }

  it('thinking draws three thought dots and listening two strokes', () => {
    expect(pencil('thinking').root.querySelectorAll('.thought circle').length).toBe(3)
    cleanup()
    const strokes = (pencil('listening').root.querySelector('.listen path') as SVGPathElement).getAttribute('d')!
    expect(strokes.match(/[Mm]/g)!.length).toBe(2)
  })
})

describe('contract', () => {
  it('keeps the Stage 4 accessible names', () => {
    expect(PENCIL_NAMES).toEqual({
      idle: 'Assistant',
      listening: 'Assistant is listening',
      thinking: 'Assistant is thinking',
      working: 'Assistant is working',
      pointing: 'Assistant is pointing at something',
      done: 'Assistant is done',
      unsure: 'Assistant is unsure',
    })
    for (const state of STATES) {
      expect(pencil(state).root.getAttribute('aria-label')).toBe(PENCIL_NAMES[state])
      cleanup()
    }
  })

  it('sizes the drawing and defaults the point to down', () => {
    const { container } = render(<Pencil state="pointing" size={96} />)
    const root = container.querySelector('svg[role="img"]') as SVGSVGElement
    expect(root.getAttribute('width')).toBe('96')
    expect(root.getAttribute('height')).toBe('96')
    expect(root.getAttribute('data-point')).toBe('down')
    cleanup()
    expect((pencil('idle').root.getAttribute('width'))).toBe('56')
  })
})

describe('the barrel colour', () => {
  it('uses its own token with a yellow fallback and never the find highlight', () => {
    expect(ASSISTANT_CSS).not.toContain('--ov-color-find')
    expect(ASSISTANT_CSS).toContain('--ov-assistant-body')
    expect(ruleBody(ASSISTANT_CSS, '.ov-assistant .ov-pencil .shaft')).toContain('var(--body)')
    expect(PENCIL_PALETTE.light.body).toBe('#f4c84a')
    expect(ASSISTANT_CSS).toContain(PENCIL_PALETTE.light.body)
    expect(ASSISTANT_CSS).toContain(PENCIL_PALETTE.dark.body)
  })

  it('is yellow in both themes, not olive', () => {
    for (const theme of ['light', 'dark'] as const) {
      const hex = PENCIL_PALETTE[theme].body
      const [r, g, b] = [1, 3, 5].map((i) => parseInt(hex.slice(i, i + 2), 16))
      expect(r, theme).toBeGreaterThan(200)
      expect(g, theme).toBeGreaterThan(160)
      expect(b, theme).toBeLessThan(110)
      expect(g / r, theme).toBeGreaterThan(0.78)
    }
  })

  it('scopes the dark barrel to the dark and system themes', () => {
    expect(ASSISTANT_CSS).toMatch(/\[data-ov-theme=dark\][^{]*\{[^}]*--ov-assistant-barrel:\s*#e8b931/)
    expect(ASSISTANT_CSS).toMatch(/prefers-color-scheme: dark\)\s*\{[^@]*\[data-ov-theme=system\]/)
  })

  it('the face ink the stylesheet renders contrasts at least 3:1 with the barrel in both themes', () => {
    for (const theme of ['light', 'dark'] as const) {
      const { body, ink } = rendered(theme)
      expect(ratio(body, ink), `${theme}: ${ink} on ${body}`).toBeGreaterThanOrEqual(3)
    }
    expect(ruleBody(ASSISTANT_CSS, '.ov-assistant .ov-pencil .eye')).toContain('var(--ink)')
  })

  it('renders the palette it exports', () => {
    expect(rendered('light')).toEqual({ body: PENCIL_PALETTE.light.body, limb: PENCIL_PALETTE.light.limb, ink: PENCIL_PALETTE.ink })
    expect(rendered('dark')).toEqual({ body: PENCIL_PALETTE.dark.body, limb: PENCIL_PALETTE.dark.limb, ink: PENCIL_PALETTE.ink })
  })
})

describe('strokes drawn on the surface', () => {
  it('the limbs have their own token and contrast at least 3:1 with the surface in both themes', () => {
    expect(ruleBody(ASSISTANT_CSS, '.ov-assistant .ov-pencil .arms')).toContain('stroke: var(--limb)')
    expect(declared('.ov-assistant .ov-pencil {', '--limb')).toContain('--ov-assistant-limb')
    for (const theme of ['light', 'dark'] as const) {
      const { limb } = rendered(theme)
      expect(ratio(limb, THEME_DEFAULTS[theme].surface), `${theme}: limb ${limb} on surface`).toBeGreaterThanOrEqual(3)
    }
  })

  it('the cue marks (rays, listening strokes, scribble, dots, star, bubble outline) contrast with the surface in both themes', () => {
    for (const selector of ['.rays', '.thought', '.star', '.bubble']) {
      expect(ruleBody(ASSISTANT_CSS, `.ov-assistant .ov-pencil ${selector}`), selector).toMatch(/var\(--accent\)/)
    }
    expect(ruleBody(ASSISTANT_CSS, '.ov-assistant .ov-pencil .rays,')).toContain('stroke: var(--accent)')
    const fallback = hexIn(declared('.ov-assistant .ov-pencil {', '--accent'))
    for (const theme of ['light', 'dark'] as const) {
      const { surface, accent } = THEME_DEFAULTS[theme]
      expect(ratio(accent, surface), `${theme}: viewer accent on surface`).toBeGreaterThanOrEqual(3)
      expect(ratio(fallback, surface), `${theme}: fallback accent on surface`).toBeGreaterThanOrEqual(3)
    }
  })
})

describe('pointing', () => {
  const ANGLE = /rotate\((-?[\d.]+)deg\)/

  function rotationOf(el: Element | null): number {
    const style = (el as SVGElement | null)?.style.transform ?? ''
    const attr = el?.getAttribute('transform') ?? ''
    const match = ANGLE.exec(style) ?? /rotate\((-?[\d.]+)/.exec(attr)
    return match ? Number(match[1]) : 0
  }

  for (const point of ['left', 'up', 'down'] as const) {
    it(`point=${point}: the face and body are not rotated, the rays around the point are`, () => {
      const { root } = pencil('pointing', point)
      expect(root.getAttribute('data-point')).toBe(point)
      const face = root.querySelector('.face') as SVGGElement
      expect(face).not.toBeNull()
      for (let el: Element | null = face; el && el !== root; el = el.parentElement) {
        expect(rotationOf(el), `${el.getAttribute('class')} rotates`).toBe(0)
      }
      const group = root.querySelector('.pencil-point') as SVGGElement
      expect(group).not.toBeNull()
      expect(group.contains(face)).toBe(false)
      expect(group.querySelector('.rays')).not.toBeNull()
      expect(root.querySelector('.graphite')).not.toBeNull()
      expect(group.contains(root.querySelector('.graphite'))).toBe(false)
      if (point === 'down') expect(rotationOf(group)).toBe(0)
      else expect(Math.abs(rotationOf(group))).toBeGreaterThan(0)
    })
  }

  it('the three directions turn the point differently', () => {
    const angles = (['left', 'up', 'down'] as const).map((point) => {
      const group = pencil('pointing', point).root.querySelector('.pencil-point')
      cleanup()
      return rotationOf(group)
    })
    expect(new Set(angles).size).toBe(3)
  })

  it('other states never rotate the point group, whatever the direction', () => {
    for (const state of STATES.filter((s) => s !== 'pointing')) {
      const { root } = pencil(state, 'left')
      expect(rotationOf(root.querySelector('.pencil-point')), state).toBe(0)
      cleanup()
    }
  })

  it('the stylesheet rotates neither the whole pencil nor the face for a direction', () => {
    expect(ASSISTANT_CSS).not.toContain('--point-angle')
    expect(ASSISTANT_CSS).not.toMatch(/data-point[^{]*\{[^}]*rotate/)
    for (const selector of ['.pencil-core', '.face']) {
      for (const match of ASSISTANT_CSS.matchAll(new RegExp(`${selector.replace('.', '\\.')}\\s*\\{([^}]*)\\}`, 'g'))) {
        expect(match[1], selector).not.toMatch(/rotate/)
      }
    }
  })
})

describe('reduced motion', () => {
  it('animates only when motion is allowed', () => {
    stubReducedMotion(false)
    expect(animated(pencil('thinking').container).length).toBeGreaterThan(0)
  })

  for (const state of STATES) {
    it(`${state}: no element has an animation under prefers-reduced-motion`, () => {
      stubReducedMotion(true)
      const { container } = pencil(state, 'left')
      expect(animated(container)).toEqual([])
      expect(animated(document.body)).toEqual([])
    })
  }

  it('declares animation and transition only inside the no-preference block', () => {
    const still = cssWithoutMotion()
    expect(still).not.toMatch(/\banimation(-[a-z-]+)?\s*:/)
    expect(still).not.toMatch(/\btransition(-[a-z-]+)?\s*:/)
    expect(ASSISTANT_CSS).toMatch(/@keyframes ov-assistant-/)
  })

  it('prefixes every keyframe name and imports nothing', () => {
    for (const match of ASSISTANT_CSS.matchAll(/@keyframes\s+([\w-]+)/g)) expect(match[1]).toMatch(/^ov-assistant-/)
    expect(ASSISTANT_CSS).not.toContain('@import')
    expect(ASSISTANT_CSS).not.toMatch(/(^|\s)&[\s[:.]/m)
  })

  it('idle motion is a rare, small sway and a blink', () => {
    const css = ASSISTANT_CSS
    expect(css).toMatch(/data-state=idle\][^{]*\.pencil-core\s*\{[^}]*animation:\s*ov-assistant-rest 9s/)
    expect(css).toMatch(/@keyframes ov-assistant-rest\s*\{\s*0%,\s*82%,\s*100%\s*\{\s*transform:\s*none/)
  })
})
