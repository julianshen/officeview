/**
 * Theme root attributes (spec §6.2, §6.8). Eager and small: it must not
 * import src/styles/tokens.ts. The missing-stylesheet check lives in
 * styleWarning.ts, which only the lazy chunks import.
 */

import { useSyncExternalStore } from 'react'

export type ThemeMode = 'light' | 'dark' | 'system'

/** A built-in accent, or 'custom' for the colour given as `customAccent`. */
export type Accent = 'red' | 'blue' | 'silver' | 'forest' | 'amber' | 'violet' | 'teal' | 'custom'

const HEX = /^#[0-9a-f]{6}$/i
const rgb = (hex: string) => [1, 3, 5].map((i) => parseInt(hex.slice(i, i + 2), 16))
/** `hex` moved a fraction `t` of the way to black (to = 0) or white (to = 255). */
const mix = (hex: string, to: number, t: number) => '#' + rgb(hex).map((v) => Math.round(v + (to - v) * t).toString(16).padStart(2, '0')).join('')
/** WCAG relative luminance. */
const lum = (hex: string) => rgb(hex).map((v) => (v /= 255) <= 0.03928 ? v / 12.92 : ((v + 0.055) / 1.055) ** 2.4).reduce((n, v, i) => n + v * [0.2126, 0.7152, 0.0722][i], 0)
const ratio = (a: number, b: number) => (Math.max(a, b) + 0.05) / (Math.min(a, b) + 0.05)
/** The dark desk a signal tier is read against (--ov-color-backdrop in dark). */
const DARK_DESK = lum('#2b333b')

/**
 * The contrast guard for a custom accent: darkened until white text on it
 * reaches 4.5:1, and its signal tier (22% lighter, the stylesheet's rule)
 * lightened until it reaches 3:1 on the dark desk. `signal` is set only when
 * that rule's own result falls short. Null for anything but #RRGGBB.
 */
export function guardAccent(custom: string | undefined): { accent: string; signal?: string; adjusted: boolean } | null {
  if (!custom || !HEX.test(custom)) return null
  let accent = custom
  while (ratio(lum(accent), 1) < 4.5) accent = mix(accent, 0, 0.04)
  const derived = mix(accent, 255, 0.22)
  let signal = derived
  while (ratio(lum(signal), DARK_DESK) < 3) signal = mix(signal, 255, 0.06)
  return { accent, ...(signal !== derived ? { signal } : {}), adjusted: accent !== custom }
}

/** Inline custom properties for accent="custom": the guarded colour, from
 * which the stylesheet derives the hover, signal and pale tiers. Anything but
 * #RRGGBB is ignored, so the default accent shows. */
export function accentVars(accent: Accent | undefined, customAccent: string | undefined): Record<string, string> | undefined {
  const g = accent === 'custom' ? guardAccent(customAccent) : null
  return g ? { '--ov-accent': g.accent, ...(g.signal ? { '--ov-accent-signal': g.signal } : {}) } : undefined
}

/** The reader's own choice, kept in localStorage; a host prop always wins over it. */
export interface StoredAppearance { mode?: ThemeMode; accent?: Accent; customAccent?: string }
export const APPEARANCE_KEY = 'officeview:appearance'
const MODES = ['light', 'dark', 'system']
export const ACCENT_KEYS = ['red', 'blue', 'silver', 'forest', 'amber', 'violet', 'teal', 'custom'] as const
const NONE: StoredAppearance = {}
let raw: string | null = null, stored = NONE
const listeners = new Set<() => void>()
/** A choice that could not be saved; it stands until the stored text changes. */
let unsaved: StoredAppearance | null = null
/** The stored choice, re-read only when the stored text changes; unknown values are dropped. */
function read(): StoredAppearance {
  let text: string | null = null
  try { text = localStorage.getItem(APPEARANCE_KEY) } catch { /* storage is unavailable */ }
  if (text === raw) return unsaved ?? stored
  raw = text
  unsaved = null
  stored = NONE
  try {
    const v = JSON.parse(text ?? '{}') as StoredAppearance
    stored = { ...(MODES.includes(v.mode!) ? { mode: v.mode } : {}), ...(ACCENT_KEYS.includes(v.accent!) ? { accent: v.accent } : {}), ...(HEX.test(v.customAccent ?? '') ? { customAccent: v.customAccent } : {}) }
  } catch { /* not ours */ }
  return stored
}
function subscribe(fn: () => void): () => void {
  listeners.add(fn)
  window.addEventListener('storage', fn)
  return () => { listeners.delete(fn); window.removeEventListener('storage', fn) }
}
/** Save part of the reader's choice; every viewer on the page follows. */
export function setAppearance(patch: StoredAppearance): void {
  const next = { ...read(), ...patch }
  // Storage that is denied or full: the choice still holds, for this page only.
  try { localStorage.setItem(APPEARANCE_KEY, JSON.stringify(next)); unsaved = null } catch { unsaved = next }
  for (const fn of [...listeners]) fn()
}

/** What a viewer shows, and which parts the host fixed with a prop (those the reader cannot change). */
export interface Appearance { theme: ThemeMode; accent: Accent; customAccent?: string; locked: { mode: boolean; accent: boolean } }

/** A viewer's appearance: the host's props where given, else the reader's stored choice, else system and red. */
export function useAppearance(theme: ThemeMode | undefined, accent: Accent | undefined, customAccent: string | undefined): Appearance {
  const s = useSyncExternalStore(subscribe, read, () => NONE)
  const custom = accent ? customAccent : s.customAccent
  return { theme: theme ?? s.mode ?? 'system', accent: accent ?? s.accent ?? 'red', ...(custom ? { customAccent: custom } : {}), locked: { mode: theme !== undefined, accent: accent !== undefined } }
}

/** Attributes for a viewer's outer wrapper: the theme root every token and
 * scoped rule hangs off. */
export function themeRootProps(mode: ThemeMode | undefined, instance: string, accent?: Accent): { 'data-ov-theme-root': ''; 'data-ov-theme': ThemeMode; 'data-ov-accent': Accent; 'data-ov-instance': string } {
  return { 'data-ov-theme-root': '', 'data-ov-theme': mode ?? 'system', 'data-ov-accent': accent ?? 'red', 'data-ov-instance': instance }
}
