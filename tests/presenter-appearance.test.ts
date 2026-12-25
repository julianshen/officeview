/**
 * Precision Paper stage 6: the presenter window takes the viewer's appearance
 * (theme, accent and a custom accent's inline properties).
 */
// @vitest-environment jsdom
import { describe, expect, it } from 'vitest'
import { adoptAppearance } from '../src/slideshow/presenter/window'
import { accentVars, themeRootProps } from '../src/components/theme'

function viewer(theme: 'light' | 'dark' | 'system', accent: Parameters<typeof themeRootProps>[2], custom?: string): HTMLElement {
  const el = document.createElement('div')
  for (const [k, v] of Object.entries(themeRootProps(theme, 'v', accent))) el.setAttribute(k, v)
  for (const [k, v] of Object.entries(accentVars(accent, custom) ?? {})) el.style.setProperty(k, v)
  return el
}
function popupRoot(): HTMLElement {
  const el = document.createElement('div')
  for (const [k, v] of Object.entries(themeRootProps('system', 'presenter'))) el.setAttribute(k, v)
  return el
}

describe('adoptAppearance', () => {
  it('copies the theme and the accent', () => {
    const root = popupRoot()
    adoptAppearance(root, viewer('dark', 'teal'))
    expect([root.getAttribute('data-ov-theme'), root.getAttribute('data-ov-accent'), root.getAttribute('data-ov-instance')]).toEqual(['dark', 'teal', 'presenter'])
    expect(root.style.getPropertyValue('--ov-accent')).toBe('')
  })

  it('copies a custom accent as guarded: the accent and, when set, its signal tier', () => {
    const root = popupRoot()
    adoptAppearance(root, viewer('light', 'custom', '#101418'))
    expect(root.getAttribute('data-ov-accent')).toBe('custom')
    expect(root.style.getPropertyValue('--ov-accent')).toBe('#101418')
    expect(root.style.getPropertyValue('--ov-accent-signal')).toBe(accentVars('custom', '#101418')!['--ov-accent-signal'])
  })

  it('without a viewer the window keeps its defaults', () => {
    const root = popupRoot()
    adoptAppearance(root, null)
    expect([root.getAttribute('data-ov-theme'), root.getAttribute('data-ov-accent')]).toEqual(['system', 'red'])
  })
})
