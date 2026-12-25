/**
 * Task 1 (spec §6.2, §6.8): the theme root, the `theme` prop, the token blocks
 * and the missing-stylesheet warning. jsdom asserts attributes and token
 * values; computed chrome geometry and colours live in the Playwright spec
 * tests/browser/ui-host-isolation.spec.ts.
 */
import { afterEach, describe, expect, it, vi } from 'vitest'
import { cleanup, render, waitFor } from '@testing-library/react'
import { readFileSync } from 'node:fs'
import { join } from 'node:path'
import postcss from 'postcss'
import css from '../src/styles/officeview.css?inline'
import { OfficeDoc } from '../src/components/OfficeDoc'
import { OfficeFile } from '../src/components/OfficeFile'
import { accentVars, themeRootProps } from '../src/components/theme'
import { resetStyleWarningForTests } from '../src/components/styleWarning'
import { ACCENTS, ACCENT_KEYS, COLOR_TOKENS, CANVAS_TOKENS, THEME_DEFAULTS } from '../src/styles/tokens'
import { OfficePackage } from '../src/core/zip'
import { parseDocx } from '../src/docx/parse'
import { parseXlsx } from '../src/xlsx/parse'
import { buildDocx, buildXlsx } from '../src/testdata/ooxml-builders'
import { FIRST_PAINT_TEST, FIRST_PAINT_WAIT } from './helpers/viewer-timing'
import { STYLE_ELEMENT_ID } from './setup/styles'

afterEach(() => { cleanup(); vi.restoreAllMocks(); resetStyleWarningForTests() })

const docxBytes = () => buildDocx([{ runs: [{ text: 'theme root' }] }])
const docx = async () => parseDocx(await OfficePackage.load(await docxBytes()))
const xlsx = async () => parseXlsx(await OfficePackage.load(await buildXlsx([{ name: 'S', rows: [{ r: 1, cells: [{ ref: 'A1', v: 1 }] }] }])))

const themeRootOf = (c: HTMLElement) => c.querySelector('[data-ov-theme-root]') as HTMLElement | null

describe('theme root (spec §6.8)', () => {
  it('themeRootProps defaults to system and carries the instance id', () => {
    expect(themeRootProps(undefined, 'i1')).toEqual({ 'data-ov-theme-root': '', 'data-ov-theme': 'system', 'data-ov-accent': 'red', 'data-ov-instance': 'i1' })
    expect(themeRootProps('light', 'i3', 'teal')['data-ov-accent']).toBe('teal')
    expect(themeRootProps('dark', 'i2')['data-ov-theme']).toBe('dark')
  })

  it('marks the outer wrapper as theme root, data-ov-theme=system by default, honouring the prop', FIRST_PAINT_TEST, async () => {
    // Paged (DOCX) viewer: the LegacyOfficeDoc wrapper.
    const doc = await docx()
    const ui = render(<OfficeDoc document={doc} />)
    const root = themeRootOf(ui.container)!
    expect(root).toBe(ui.container.firstElementChild)
    expect(root.getAttribute('data-ov-theme')).toBe('system')
    expect(root.getAttribute('data-ov-instance')).toBeTruthy()
    expect(root.querySelector('[data-officeview-root]')).toBeTruthy()
    // The floating controls come from the lazy chunk and render inside it.
    const search = await ui.findByRole('searchbox', { name: 'Search document' })
    expect(root.contains(search)).toBe(true)
    ui.rerender(<OfficeDoc document={doc} theme="dark" />)
    expect(themeRootOf(ui.container)!.getAttribute('data-ov-theme')).toBe('dark')
    ui.unmount()

    // Interactive sheet viewer: its outer wrapper.
    const book = await xlsx()
    const sheet = render(<OfficeDoc document={book} interactiveSheets />)
    await waitFor(() => expect(sheet.container.querySelector('[data-officeview-sheet-instance]')).toBeTruthy(), FIRST_PAINT_WAIT)
    const sheetRoot = sheet.container.querySelector('[data-officeview-sheet-instance]') as HTMLElement
    expect(sheetRoot.hasAttribute('data-ov-theme-root')).toBe(true)
    expect(sheetRoot.getAttribute('data-ov-theme')).toBe('system')
    expect(sheetRoot.getAttribute('data-ov-instance')).toBe(sheetRoot.getAttribute('data-officeview-sheet-instance'))
    expect(sheetRoot.querySelector('[data-officeview-root]')).toBeTruthy()
    expect(sheetRoot.contains(sheet.getByRole('searchbox'))).toBe(true)
    sheet.rerender(<OfficeDoc document={book} interactiveSheets theme="light" />)
    expect(sheetRoot.getAttribute('data-ov-theme')).toBe('light')
    sheet.unmount()

    // OfficeFile passes the prop through.
    const file = render(<OfficeFile data={await docxBytes()} theme="dark" />)
    await waitFor(() => expect(themeRootOf(file.container)).toBeTruthy())
    expect(themeRootOf(file.container)!.getAttribute('data-ov-theme')).toBe('dark')
  })

  it('the lazy-sheet Suspense fallback is a theme root too', async () => {
    // A fresh module graph, so OfficeDoc's lazy() has not resolved the sheet chunk.
    vi.resetModules()
    const fresh = await import('../src/components/OfficeDoc')
    const ui = render(<fresh.OfficeDoc document={await xlsx()} interactiveSheets theme="dark" />)
    const status = ui.getByRole('status')
    expect(status.textContent).toBe('Loading spreadsheet viewer…')
    const root = themeRootOf(ui.container)!
    expect(root.getAttribute('data-ov-theme')).toBe('dark')
    expect(root.getAttribute('data-ov-instance')).toBeTruthy()
    expect(root.contains(status)).toBe(true)
    expect(root.querySelector('[data-officeview-root]')).toBe(status)
    await waitFor(() => expect(ui.container.querySelector('[data-officeview-sheet-instance]')).toBeTruthy(), FIRST_PAINT_WAIT)
  })

  it('data-officeview-root keeps host className/style and carries no ov: classes', FIRST_PAINT_TEST, async () => {
    const ui = render(<OfficeDoc document={await docx()} className="host-cls" style={{ outline: '3px solid red' }} />)
    const inner = ui.container.querySelector('[data-officeview-root]') as HTMLElement
    expect(inner.className).toBe('host-cls')
    expect(inner.style.outline).toBe('3px solid red')
    expect(inner.hasAttribute('data-ov-theme-root')).toBe(false)
    ui.unmount()

    const sheet = render(<OfficeDoc document={await xlsx()} interactiveSheets className="host-cls" style={{ outline: '3px solid red' }} />)
    await waitFor(() => expect(sheet.container.querySelector('[data-officeview-sheet-instance] [data-officeview-root]')).toBeTruthy())
    const sheetInner = sheet.container.querySelector('[data-officeview-sheet-instance] [data-officeview-root]') as HTMLElement
    expect(sheetInner.className).toBe('host-cls')
    expect(sheetInner.style.outline).toBe('3px solid red')
    for (const el of sheet.container.querySelectorAll('[data-officeview-root]')) {
      expect([...el.classList].filter((c) => c.startsWith('ov:'))).toEqual([])
    }
  })
})

describe('theme tokens (spec §6.8)', () => {
  function tokenBlock(selector: string, media?: string): Record<string, string> {
    const out: Record<string, string> = {}
    postcss.parse(css).walkRules((rule) => {
      if (rule.selector !== selector) return
      const parent = rule.parent as postcss.AtRule | postcss.Root
      const inMedia = parent.type === 'atrule' ? (parent as postcss.AtRule).params : undefined
      if (inMedia !== media) return
      rule.walkDecls((d) => { out[d.prop] = d.value })
    })
    return out
  }
  const hex2 = (n: number) => Math.round(n).toString(16).padStart(2, '0')
  const rgbOf = (hex: string) => [1, 3, 5].map(i => parseInt(hex.slice(i, i + 2), 16))
  /** A token value with var(--ov-accent*) and color-mix() resolved, as a browser computes it. */
  function resolve(value: string, vars: Record<string, string>): string {
    let out = value
    for (let i = 0; i < 4 && out.includes('var('); i++) out = out.replace(/var\((--[a-z-]+)\)/g, (_, name: string) => vars[name] ?? `var(${name})`)
    const mix = /^color-mix\(in srgb, (#[0-9a-f]{6}) (\d+)%, (transparent|#[0-9a-f]{6})\)$/.exec(out)
    if (!mix) return out
    const [r, g, b] = rgbOf(mix[1]), share = Number(mix[2]) / 100
    if (mix[3] === 'transparent') return `rgba(${r},${g},${b},${String(share).replace(/^0/, '')})`
    const base = rgbOf(mix[3])
    return `#${[r, g, b].map((v, i) => hex2(v * share + base[i] * (1 - share))).join('')}`
  }
  /** The block's tokens over the light block's, resolved: what a root matching both computes. */
  function resolved(block: Record<string, string>): Record<string, string> {
    const all = { ...tokenBlock(':where([data-ov-theme-root])'), ...block }
    return Object.fromEntries(Object.entries(all).map(([name, value]) => [name, resolve(value, all)]))
  }

  it('defines light tokens and the sentinel on the theme root', () => {
    const el = document.createElement('div')
    Object.entries(themeRootProps(undefined, 't')).forEach(([k, v]) => el.setAttribute(k, v))
    document.body.appendChild(el)
    const cs = getComputedStyle(el)
    expect(cs.getPropertyValue('--ov-accent').trim()).toBe('#b32a2a')
    expect(cs.getPropertyValue('--ov-sentinel').trim()).toBe('1')
    el.remove()
  })

  it('dark tokens apply for data-ov-theme=dark', () => {
    const el = document.createElement('div')
    Object.entries(themeRootProps('dark', 't')).forEach(([k, v]) => el.setAttribute(k, v))
    document.body.appendChild(el)
    expect(getComputedStyle(el).getPropertyValue('--ov-color-surface').trim()).toBe('#22282f')
    el.remove()
  })

  it('THEME_DEFAULTS mirror the stylesheet token blocks', () => {
    const light = resolved({})
    const dark = resolved(tokenBlock(':where([data-ov-theme-root][data-ov-theme=dark])'))
    const system = resolved(tokenBlock(':where([data-ov-theme-root][data-ov-theme=system])', '(prefers-color-scheme: dark)'))
    // The dark and system-dark blocks are the same declarations.
    expect(tokenBlock(':where([data-ov-theme-root][data-ov-theme=system])', '(prefers-color-scheme: dark)')).toEqual(tokenBlock(':where([data-ov-theme-root][data-ov-theme=dark])'))
    expect(light['--ov-sentinel']).toBe('1')
    for (const name of CANVAS_TOKENS) expect(COLOR_TOKENS).toContain(name)
    for (const name of COLOR_TOKENS) {
      expect(light[`--ov-color-${name}`], `light ${name}`).toBe(THEME_DEFAULTS.light[name])
      expect(dark[`--ov-color-${name}`], `dark ${name}`).toBe(THEME_DEFAULTS.dark[name])
      expect(system[`--ov-color-${name}`], `system ${name}`).toBe(THEME_DEFAULTS.dark[name])
    }
    // Radii and shadows (plan Global Constraints, Default values).
    expect(light['--ov-radius-control']).toBe('5px')
    expect(light['--ov-radius-panel']).toBe('8px')
    expect(light['--ov-shadow-rest']).toBe('0 1px 2px rgba(0,0,0,.05)')
    expect(light['--ov-shadow-popover']).toBe('0 18px 40px -12px rgba(0,0,0,.22)')
    expect(dark['--ov-shadow-rest']).toBe('0 1px 2px rgba(0,0,0,.4)')
    expect(system['--ov-shadow-popover']).toBe('0 18px 40px -12px rgba(0,0,0,.55)')
  })

  it('accent contract: four --ov-accent* sources, red by default, one zero-specificity block per built-in accent', () => {
    const light = tokenBlock(':where([data-ov-theme-root])')
    const dark = tokenBlock(':where([data-ov-theme-root][data-ov-theme=dark])')
    expect(light['--ov-color-accent']).toBe('var(--ov-accent)')
    expect(light['--ov-color-ring']).toBe('var(--ov-accent)')
    expect(light['--ov-color-selection']).toBe('var(--ov-accent)')
    // Chrome on the dark desk uses the signal tier; paper colours keep the accent tier (white paper in both themes).
    expect(dark['--ov-color-ring']).toBe('var(--ov-accent-signal)')
    for (const name of ['accent', 'on-accent', 'selection', 'selection-fill', 'find', 'find-active', 'text-selection']) expect(dark[`--ov-color-${name}`], name).toBeUndefined()
    for (const key of ACCENT_KEYS) {
      const block = key === 'red' ? light : tokenBlock(`:where([data-ov-theme-root][data-ov-accent=${key}])`)
      expect({ accent: block['--ov-accent'], hover: block['--ov-accent-hover'], signal: block['--ov-accent-signal'], pale: block['--ov-accent-pale'] }, key)
        .toEqual({ accent: ACCENTS[key].accent, hover: ACCENTS[key].hover, signal: ACCENTS[key].signal, pale: ACCENTS[key].pale })
    }
    const custom = tokenBlock(':where([data-ov-theme-root][data-ov-accent=custom])')
    expect(custom['--ov-accent']).toBeUndefined()
    expect(custom['--ov-accent-hover']).toBe('color-mix(in srgb, var(--ov-accent) 88%, #000000)')
    expect(custom['--ov-accent-signal']).toBe('color-mix(in srgb, var(--ov-accent) 78%, #ffffff)')
    expect(custom['--ov-accent-pale']).toBe('color-mix(in srgb, var(--ov-accent) 10%, #ffffff)')
  })

  it('every built-in accent carries white text at 4.5:1, and paper strokes at 3:1', () => {
    const luminance = (hex: string) => rgbOf(hex).map(v => v / 255)
      .map(v => v <= 0.04045 ? v / 12.92 : ((v + 0.055) / 1.055) ** 2.4)
      .reduce((sum, v, i) => sum + v * [0.2126, 0.7152, 0.0722][i], 0)
    const contrast = (a: string, b: string) => { const [x, y] = [luminance(a), luminance(b)]; return (Math.max(x, y) + 0.05) / (Math.min(x, y) + 0.05) }
    for (const key of ACCENT_KEYS) {
      expect(contrast(ACCENTS[key].accent, '#ffffff'), `${key} accent`).toBeGreaterThanOrEqual(4.5)
      expect(contrast(ACCENTS[key].hover, '#ffffff'), `${key} hover`).toBeGreaterThanOrEqual(4.5)
      // The focus ring on the dark desk and chrome.
      expect(contrast(ACCENTS[key].signal, '#2b333b'), `${key} signal on desk`).toBeGreaterThanOrEqual(3)
      expect(contrast(ACCENTS[key].signal, '#22282f'), `${key} signal on chrome`).toBeGreaterThanOrEqual(3)
    }
  })

  it('accent attributes and the custom colour reach the theme root', () => {
    expect(accentVars('custom', '#7A3E9D')).toEqual({ '--ov-accent': '#7A3E9D' })
    expect(accentVars('custom', 'purple')).toBeUndefined()
    expect(accentVars('blue', '#7A3E9D')).toBeUndefined()
    expect(accentVars(undefined, undefined)).toBeUndefined()
  })

  it('density, type, radii and destructive colours are tokens with their defaults (restyle Task 5)', () => {
    const light = tokenBlock(':where([data-ov-theme-root])')
    const dark = tokenBlock(':where([data-ov-theme-root][data-ov-theme=dark])')
    const system = tokenBlock(':where([data-ov-theme-root][data-ov-theme=system])', '(prefers-color-scheme: dark)')
    expect(light['--ov-color-destructive']).toBe('#8f1f1f')
    expect(light['--ov-color-on-destructive']).toBe('#ffffff')
    for (const block of [dark, system]) {
      expect(block['--ov-color-destructive']).toBe('#e57373')
      expect(block['--ov-color-on-destructive']).toBe('#1c2127')
    }
    const metrics: Record<string, string> = {
      '--ov-control-height': '32px',
      '--ov-radius-item': '4px',
      '--ov-radius-sheet': '8px',
      '--ov-font-family': 'Roboto, "Noto Sans TC", system-ui, sans-serif',
      '--ov-text-xs': '11px',
      '--ov-text-sm': '12px',
      '--ov-text-base': '13px',
      '--ov-font-weight-medium': '500',
      '--ov-font-weight-semibold': '600',
      '--ov-menu-list-height': '240px',
    }
    for (const [name, value] of Object.entries(metrics)) {
      expect(light[name], name).toBe(value)
      // They do not vary with the theme, so only the light block sets them.
      expect(dark[name], `dark ${name}`).toBeUndefined()
      expect(system[name], `system ${name}`).toBeUndefined()
    }
  })

  it('the scrim and error colours are tokens in all three blocks, mapped for utilities (restyle stage 3)', () => {
    const light = tokenBlock(':where([data-ov-theme-root])')
    const dark = tokenBlock(':where([data-ov-theme-root][data-ov-theme=dark])')
    const system = tokenBlock(':where([data-ov-theme-root][data-ov-theme=system])', '(prefers-color-scheme: dark)')
    expect(light['--ov-color-scrim']).toBe('rgba(51,51,51,.4)')
    expect(light['--ov-color-error']).toBe('#8f1f1f')
    for (const block of [dark, system]) {
      expect(block['--ov-color-scrim']).toBe('rgba(0,0,0,.6)')
      expect(block['--ov-color-error']).toBe('#e57373')
    }
    expect(THEME_DEFAULTS.light.scrim).toBe('rgba(51,51,51,.4)')
    expect(THEME_DEFAULTS.dark.error).toBe('#e57373')
    const source = readFileSync(join(__dirname, '..', 'src', 'styles', 'officeview.css'), 'utf8')
    const theme = /@theme inline reference \{([\s\S]*?)\n\}/.exec(source)![1]
    expect(theme).toContain('--color-scrim: var(--ov-color-scrim);')
    expect(theme).toContain('--color-error: var(--ov-color-error);')
  })

  it('the @theme map and the theme root base rule read the new tokens (restyle Task 5)', () => {
    const source = readFileSync(join(__dirname, '..', 'src', 'styles', 'officeview.css'), 'utf8')
    const theme = /@theme inline reference \{([\s\S]*?)\n\}/.exec(source)![1]
    for (const [key, token] of [
      ['--color-destructive', '--ov-color-destructive'], ['--color-on-destructive', '--ov-color-on-destructive'],
      ['--radius-item', '--ov-radius-item'], ['--radius-sheet', '--ov-radius-sheet'],
      ['--text-xs', '--ov-text-xs'], ['--text-sm', '--ov-text-sm'], ['--text-base', '--ov-text-base'],
      ['--font-weight-medium', '--ov-font-weight-medium'], ['--font-weight-semibold', '--ov-font-weight-semibold'],
    ]) expect(theme, key).toContain(`${key}: var(${token});`)
    const base: Record<string, string> = {}
    postcss.parse(css).walkRules((rule) => { if (rule.selector === '[data-ov-theme-root]') rule.walkDecls((d) => { base[d.prop] = d.value }) })
    expect(base['font-family']).toBe('var(--ov-font-family)')
    expect(base['font-size']).toBe('var(--ov-text-base)')
  })

  it('the theme root base rule turns off the native tap flash; touch feedback comes from the kit press states (restyle stage 5)', () => {
    const base: Record<string, string> = {}
    postcss.parse(css).walkRules((rule) => {
      if (rule.selector === '[data-ov-theme-root]' && rule.parent?.type === 'root') rule.walkDecls((d) => { base[d.prop] = d.value })
    })
    expect(base['-webkit-tap-highlight-color']).toBe('transparent')
  })

  it('form-field borders have their own input token at 3:1 against the field and chrome (final review, R8)', () => {
    const light = tokenBlock(':where([data-ov-theme-root])')
    const dark = tokenBlock(':where([data-ov-theme-root][data-ov-theme=dark])')
    const system = tokenBlock(':where([data-ov-theme-root][data-ov-theme=system])', '(prefers-color-scheme: dark)')
    expect(light['--ov-color-input']).toBe('#949494')
    expect(dark['--ov-color-input']).toBe('#6b7680')
    expect(system['--ov-color-input']).toBe('#6b7680')
    const luminance = (hex: string) => [1, 3, 5].map(i => parseInt(hex.slice(i, i + 2), 16) / 255)
      .map(v => v <= 0.04045 ? v / 12.92 : ((v + 0.055) / 1.055) ** 2.4)
      .reduce((sum, v, i) => sum + v * [0.2126, 0.7152, 0.0722][i], 0)
    const contrast = (a: string, b: string) => { const [x, y] = [luminance(a), luminance(b)]; return (Math.max(x, y) + 0.05) / (Math.min(x, y) + 0.05) }
    for (const [name, theme] of Object.entries(THEME_DEFAULTS)) {
      for (const bg of ['field', 'chrome', 'surface'] as const) {
        expect(contrast(theme.input, theme[bg]), `${name} input on ${bg}`).toBeGreaterThanOrEqual(3)
      }
    }
    expect(readFileSync(join(__dirname, '..', 'src', 'styles', 'officeview.css'), 'utf8')).toContain('--color-input: var(--ov-color-input);')
  })

  it('light muted text reaches 4.5:1 on every chrome background (restyle stage 5, S5-R5)', () => {
    const light = tokenBlock(':where([data-ov-theme-root])')
    expect(light['--ov-color-muted']).toBe(THEME_DEFAULTS.light.muted)
    const luminance = (hex: string) => [1, 3, 5].map(i => parseInt(hex.slice(i, i + 2), 16) / 255)
      .map(v => v <= 0.04045 ? v / 12.92 : ((v + 0.055) / 1.055) ** 2.4)
      .reduce((sum, v, i) => sum + v * [0.2126, 0.7152, 0.0722][i], 0)
    const contrast = (a: string, b: string) => { const [x, y] = [luminance(a), luminance(b)]; return (Math.max(x, y) + 0.05) / (Math.min(x, y) + 0.05) }
    for (const [name, theme] of Object.entries(THEME_DEFAULTS)) {
      for (const bg of ['surface', 'chrome', 'field', 'header', 'hover', 'backdrop'] as const) {
        expect(contrast(theme.muted, theme[bg]), `${name} muted on ${bg}`).toBeGreaterThanOrEqual(4.5)
      }
    }
  })

  it('paper colours follow the accent in both themes; the tile colours keep their 0.11.0 values', () => {
    for (const theme of [THEME_DEFAULTS.light, THEME_DEFAULTS.dark]) {
      expect(theme.selection).toBe(ACCENTS.red.accent)
      expect(theme['find-active']).toBe(ACCENTS.red.accent)
      // Find is drawn over the text, so it stays a translucent wash.
      expect(theme.find).toBe('rgba(179,42,42,.14)')
      expect(theme['pending-text']).toBe('#605e5c')
      expect(theme.freeze).toBe('#5f6368')
    }
    expect(THEME_DEFAULTS.light.pending).toBe('#eceff3')
    expect(THEME_DEFAULTS.dark.pending).toBe('#e1dfdd')
  })
})

describe('missing stylesheet warning (spec §5, R10)', () => {
  const MESSAGE = '[officeview] style.css not loaded: import "officeview/style.css"'

  it('warns once per page when the sentinel is missing, regardless of build mode', FIRST_PAINT_TEST, async () => {
    const style = document.getElementById(STYLE_ELEMENT_ID)!
    expect(style).toBeTruthy()
    const warn = vi.spyOn(console, 'warn').mockImplementation(() => {})
    const doc = await docx()
    style.remove()
    try {
      resetStyleWarningForTests()
      const a = render(<OfficeDoc document={doc} />)
      const b = render(<OfficeDoc document={doc} />)
      await waitFor(() => expect(warn).toHaveBeenCalled())
      await a.findAllByRole('searchbox')
      await b.findAllByRole('searchbox')
      expect(warn.mock.calls.filter((c) => String(c[0]).includes('style.css'))).toEqual([[MESSAGE]])
      cleanup()
    } finally {
      document.head.appendChild(style)
    }
    resetStyleWarningForTests()
    warn.mockClear()
    const c = render(<OfficeDoc document={doc} />)
    await c.findByRole('searchbox')
    const sheet = render(<OfficeDoc document={await xlsx()} interactiveSheets />)
    await waitFor(() => expect(sheet.container.querySelector('[data-officeview-sheet-instance]')).toBeTruthy())
    expect(warn.mock.calls.filter((call) => String(call[0]).includes('style.css'))).toEqual([])
  })

  it('the interactive sheet viewer warns too when the sentinel is missing', FIRST_PAINT_TEST, async () => {
    const style = document.getElementById(STYLE_ELEMENT_ID)!
    const warn = vi.spyOn(console, 'warn').mockImplementation(() => {})
    const book = await xlsx()
    style.remove()
    try {
      resetStyleWarningForTests()
      const ui = render(<OfficeDoc document={book} interactiveSheets />)
      await waitFor(() => expect(ui.container.querySelector('[data-officeview-sheet-instance]')).toBeTruthy())
      await waitFor(() => expect(warn.mock.calls.filter((c) => String(c[0]).includes('style.css'))).toEqual([[MESSAGE]]))
    } finally {
      document.head.appendChild(style)
    }
  })
})
