/**
 * Precision Paper stage 5: the reader's appearance (mode, accent, custom
 * accent), its contrast guard, its localStorage record and the Appearance
 * popover. The host's props win over the stored choice.
 */
import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest'
import { act, cleanup, fireEvent, render, within } from '@testing-library/react'
import { APPEARANCE_KEY, accentVars, guardAccent, setAppearance, themeRootProps, useAppearance, type Accent, type ThemeMode } from '../src/components/theme'
import { AppearanceMenu } from '../src/components/ui/appearance'
import { ACCENTS } from '../src/styles/tokens'

beforeEach(() => localStorage.clear())
afterEach(() => { cleanup(); localStorage.clear() })

const channel = (v: number) => (v /= 255) <= 0.03928 ? v / 12.92 : ((v + 0.055) / 1.055) ** 2.4
const lum = (hex: string) => [1, 3, 5].map((i) => channel(parseInt(hex.slice(i, i + 2), 16))).reduce((n, v, i) => n + v * [0.2126, 0.7152, 0.0722][i], 0)
const contrast = (a: string, b: string) => { const [x, y] = [lum(a), lum(b)].sort((p, q) => q - p); return (x + 0.05) / (y + 0.05) }

describe('guardAccent', () => {
  it('leaves an accent that already carries white text alone', () => {
    expect(guardAccent('#7A3E9D')).toEqual({ accent: '#7A3E9D', adjusted: false })
    for (const a of Object.values(ACCENTS)) expect(guardAccent(a.accent)).toMatchObject({ accent: a.accent, adjusted: false })
  })

  it('darkens a light accent until white text on it reaches 4.5:1, and says so', () => {
    for (const light of ['#ffd400', '#7fd4ff', '#ffffff', '#9be89b']) {
      const g = guardAccent(light)!
      expect(g.adjusted, light).toBe(true)
      expect(contrast(g.accent, '#ffffff'), light).toBeGreaterThanOrEqual(4.5)
    }
  })

  it('lightens the signal tier of a very dark accent until it reaches 3:1 on the dark desk', () => {
    const g = guardAccent('#101418')!
    expect(g.adjusted).toBe(false)
    expect(contrast(g.signal!, '#2b333b')).toBeGreaterThanOrEqual(3)
    // an accent whose derived signal already reads on the dark desk sets none: the stylesheet's rule stands
    expect(guardAccent('#b32a2a')!.signal).toBeUndefined()
  })

  it('is null for anything but #RRGGBB, so the default accent shows', () => {
    for (const bad of [undefined, '', 'red', '#fff', '#12345g', 'rgb(1,2,3)']) expect(guardAccent(bad)).toBeNull()
    expect(accentVars('custom', 'nope')).toBeUndefined()
    expect(accentVars('blue', '#112233')).toBeUndefined()
    expect(accentVars('custom', '#FFD400')).toEqual({ '--ov-accent': guardAccent('#ffd400')!.accent })
    expect(accentVars('custom', '#7A3E9D')).toEqual({ '--ov-accent': '#7A3E9D' })
    expect(accentVars('custom', '#101418')).toEqual({ '--ov-accent': '#101418', '--ov-accent-signal': guardAccent('#101418')!.signal })
  })
})

function Probe(p: { theme?: ThemeMode; accent?: Accent; customAccent?: string }) {
  const look = useAppearance(p.theme, p.accent, p.customAccent)
  return <div data-testid="root" {...themeRootProps(look.theme, 'i', look.accent)} style={accentVars(look.accent, look.customAccent)} data-locked={`${look.locked.mode},${look.locked.accent}`} />
}
const attrs = (el: HTMLElement) => [el.dataset.ovTheme, el.dataset.ovAccent, el.style.getPropertyValue('--ov-accent'), el.dataset.locked]

describe('useAppearance', () => {
  it('defaults to system and red; a stored choice applies, to every viewer at once, and is written under officeview:appearance', () => {
    const ui = render(<><Probe /><Probe /></>)
    const roots = ui.getAllByTestId('root')
    expect(attrs(roots[0])).toEqual(['system', 'red', '', 'false,false'])
    act(() => setAppearance({ mode: 'dark', accent: 'teal' }))
    for (const r of roots) expect(attrs(r)).toEqual(['dark', 'teal', '', 'false,false'])
    expect(JSON.parse(localStorage.getItem(APPEARANCE_KEY)!)).toEqual({ mode: 'dark', accent: 'teal' })
    act(() => setAppearance({ accent: 'custom', customAccent: '#336699' }))
    expect(attrs(roots[1])).toEqual(['dark', 'custom', '#336699', 'false,false'])
    expect(JSON.parse(localStorage.getItem(APPEARANCE_KEY)!)).toEqual({ mode: 'dark', accent: 'custom', customAccent: '#336699' })
  })

  it('a choice stored before the viewer mounts is the first thing it shows', () => {
    localStorage.setItem(APPEARANCE_KEY, JSON.stringify({ mode: 'light', accent: 'forest' }))
    expect(attrs(render(<Probe />).getByTestId('root'))).toEqual(['light', 'forest', '', 'false,false'])
  })

  it('the host prop wins and locks its part; the other part still follows the stored choice', () => {
    localStorage.setItem(APPEARANCE_KEY, JSON.stringify({ mode: 'dark', accent: 'custom', customAccent: '#336699' }))
    expect(attrs(render(<Probe theme="light" />).getByTestId('root'))).toEqual(['light', 'custom', '#336699', 'true,false'])
    cleanup()
    expect(attrs(render(<Probe accent="blue" />).getByTestId('root'))).toEqual(['dark', 'blue', '', 'false,true'])
    cleanup()
    // a host accent brings its own customAccent: the stored one is not mixed in
    expect(attrs(render(<Probe accent="custom" />).getByTestId('root'))).toEqual(['dark', 'custom', '', 'false,true'])
    cleanup()
    expect(attrs(render(<Probe theme="system" accent="custom" customAccent="#112233" />).getByTestId('root'))).toEqual(['system', 'custom', '#112233', 'true,true'])
  })

  it('storage that refuses the write: the choice still applies, to every viewer, for this page; a later saved choice replaces it', () => {
    const ui = render(<><Probe /><Probe /></>)
    const roots = ui.getAllByTestId('root')
    const full = vi.spyOn(Storage.prototype, 'setItem').mockImplementation(() => { throw new DOMException('full', 'QuotaExceededError') })
    try {
      act(() => setAppearance({ mode: 'dark' }))
      act(() => setAppearance({ accent: 'teal' }))
      for (const r of roots) expect(attrs(r)).toEqual(['dark', 'teal', '', 'false,false'])
      expect(localStorage.getItem(APPEARANCE_KEY)).toBeNull()
    } finally { full.mockRestore() }
    act(() => setAppearance({ accent: 'blue' }))
    for (const r of roots) expect(attrs(r)).toEqual(['dark', 'blue', '', 'false,false'])
    expect(JSON.parse(localStorage.getItem(APPEARANCE_KEY)!)).toEqual({ mode: 'dark', accent: 'blue' })
  })

  it('unknown stored values are dropped, and unreadable storage is the default', () => {
    localStorage.setItem(APPEARANCE_KEY, JSON.stringify({ mode: 'sepia', accent: 'pink', customAccent: 'url(x)' }))
    expect(attrs(render(<Probe />).getByTestId('root'))).toEqual(['system', 'red', '', 'false,false'])
    cleanup()
    localStorage.setItem(APPEARANCE_KEY, '{not json')
    expect(attrs(render(<Probe />).getByTestId('root'))).toEqual(['system', 'red', '', 'false,false'])
    cleanup()
    localStorage.setItem(APPEARANCE_KEY, 'null')
    expect(attrs(render(<Probe />).getByTestId('root'))).toEqual(['system', 'red', '', 'false,false'])
  })
})

function Menu(p: { theme?: ThemeMode; accent?: Accent; customAccent?: string }) {
  return <AppearanceMenu look={useAppearance(p.theme, p.accent, p.customAccent)} />
}

describe('AppearanceMenu', () => {
  const openMenu = (ui: ReturnType<typeof render>) => { fireEvent.click(ui.getByRole('button', { name: 'Appearance' })); return ui.getByRole('dialog', { name: 'Appearance' }) }

  it('the button opens a dialog popover with the mode segments and the eight accent cards; focus goes to the checked mode', () => {
    const ui = render(<Menu />)
    const button = ui.getByRole('button', { name: 'Appearance' })
    expect([button.getAttribute('aria-haspopup'), button.getAttribute('aria-expanded')]).toEqual(['dialog', 'false'])
    expect(ui.queryByRole('dialog')).toBeNull()
    const card = openMenu(ui)
    expect(button.getAttribute('aria-expanded')).toBe('true')
    expect(card.className.split(' ')).toEqual(expect.arrayContaining(['ov:accent-rule', 'ov:w-[min(344px,calc(100vw-24px))]']))
    const [mode, accent] = within(card).getAllByRole('radiogroup')
    expect(mode.getAttribute('aria-labelledby')).toBeTruthy()
    expect(within(mode).getAllByRole('radio').map((r) => [r.textContent, r.getAttribute('aria-checked')])).toEqual([['Light', 'false'], ['Dark', 'false'], ['System', 'true']])
    expect(within(accent).getAllByRole('radio').map((r) => r.textContent)).toEqual(['Precision Red', 'Precision Blue', 'Wafer Silver', 'Forest Jade', 'Copper Amber', 'Iris Violet', 'Circuit Teal', 'Custom'])
    expect(within(accent).getByRole('radio', { name: 'Precision Red' }).getAttribute('aria-checked')).toBe('true')
    expect(document.activeElement).toBe(within(mode).getByRole('radio', { name: 'System' }))
    // one tab stop per group: the checked radio
    expect(within(card).getAllByRole('radio').filter((r) => r.tabIndex === 0).map((r) => r.textContent)).toEqual(['System', 'Precision Red'])
  })

  it('picking a mode or an accent saves it; arrow keys move the choice as in a native radio group', () => {
    const ui = render(<Menu />)
    const card = openMenu(ui)
    fireEvent.click(within(card).getByRole('radio', { name: 'Dark' }))
    fireEvent.click(within(card).getByRole('radio', { name: 'Forest Jade' }))
    expect(JSON.parse(localStorage.getItem(APPEARANCE_KEY)!)).toEqual({ mode: 'dark', accent: 'forest' })
    expect(within(card).getByRole('radio', { name: 'Forest Jade' }).getAttribute('aria-checked')).toBe('true')
    const [mode, accent] = within(card).getAllByRole('radiogroup')
    fireEvent.keyDown(mode, { key: 'ArrowRight' })
    expect(JSON.parse(localStorage.getItem(APPEARANCE_KEY)!).mode).toBe('system')
    fireEvent.keyDown(mode, { key: 'ArrowRight' })
    expect(JSON.parse(localStorage.getItem(APPEARANCE_KEY)!).mode).toBe('light')
    fireEvent.keyDown(accent, { key: 'ArrowLeft' })
    expect(JSON.parse(localStorage.getItem(APPEARANCE_KEY)!).accent).toBe('silver')
    fireEvent.keyDown(accent, { key: 'End' })
    expect(JSON.parse(localStorage.getItem(APPEARANCE_KEY)!).accent).toBe('custom')
  })

  it('Custom shows a colour field; a colour too light for white text is darkened and the card says so', () => {
    const ui = render(<Menu />)
    const card = openMenu(ui)
    expect(within(card).queryByLabelText('Custom accent colour')).toBeNull()
    fireEvent.click(within(card).getByRole('radio', { name: 'Custom' }))
    const field = within(card).getByLabelText('Custom accent colour') as HTMLInputElement
    expect(field.type).toBe('color')
    expect(within(card).queryByTestId('officeview-accent-adjusted')).toBeNull()
    fireEvent.change(field, { target: { value: '#ffd400' } })
    expect(JSON.parse(localStorage.getItem(APPEARANCE_KEY)!)).toEqual({ accent: 'custom', customAccent: '#ffd400' })
    const note = within(card).getByTestId('officeview-accent-adjusted')
    expect(note.getAttribute('role')).toBe('status')
    expect(note.textContent).toBe(`Darkened to ${guardAccent('#ffd400')!.accent.toUpperCase()} so white text on it stays readable.`)
  })

  it('Escape closes it and returns focus to the button; a press outside closes it', () => {
    const ui = render(<><Menu /><button type="button">elsewhere</button></>)
    const button = ui.getByRole('button', { name: 'Appearance' })
    const card = openMenu(ui)
    fireEvent.keyDown(within(card).getByRole('radio', { name: 'System' }), { key: 'Escape' })
    expect(ui.queryByRole('dialog')).toBeNull()
    expect(document.activeElement).toBe(button)
    openMenu(ui)
    fireEvent.pointerDown(ui.getByRole('button', { name: 'elsewhere' }))
    expect(ui.queryByRole('dialog')).toBeNull()
  })

  it('a part the host fixed is not offered; with both fixed there is no button', () => {
    const light = render(<Menu theme="light" />)
    const card = openMenu(light)
    expect(within(card).getAllByRole('radiogroup')).toHaveLength(1)
    expect(within(card).queryByRole('radio', { name: 'Dark' })).toBeNull()
    expect(within(card).getAllByRole('radio')).toHaveLength(8)
    cleanup()
    const blue = render(<Menu accent="blue" />)
    expect(within(openMenu(blue)).getAllByRole('radio').map((r) => r.textContent)).toEqual(['Light', 'Dark', 'System'])
    cleanup()
    expect(render(<Menu theme="dark" accent="teal" />).queryByRole('button', { name: 'Appearance' })).toBeNull()
  })
})
