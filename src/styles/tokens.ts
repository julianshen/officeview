/**
 * Theme token names and defaults (spec §6.1, §6.8). Each colour token is the
 * CSS custom property `--ov-color-<name>` on the theme root; officeview.css
 * defines the same values (tests/ui-theme-foundation.test.tsx keeps the two in
 * step). Hosts re-brand by overriding the properties from any selector that
 * targets [data-ov-theme-root].
 *
 * Not eager: chrome reads tokens through CSS, and only the lazy canvas
 * painters need these values in script (plan Global Constraints, eager graph).
 */

/** Chrome colours: DOM toolbar, menus, headers and backdrop. `gridline` themes
 * only the DOM header dividers, never the canvas gridlines. */
const CHROME_TOKENS = [
  'surface', 'chrome', 'field', 'border', 'input', 'text', 'muted', 'icon', 'hover',
  'accent', 'on-accent', 'header', 'header-text', 'header-active', 'gridline', 'ring', 'destructive', 'on-destructive', 'scrim', 'error', 'backdrop',
  'dock', 'on-dock', 'dock-hover',
] as const

/** Overlay colours drawn on paper (white in both themes, decision B). */
export const CANVAS_TOKENS = [
  'selection', 'selection-fill', 'find', 'find-active', 'text-selection', 'pending', 'pending-text', 'freeze',
] as const

export type CanvasToken = typeof CANVAS_TOKENS[number]

export const COLOR_TOKENS = [...CHROME_TOKENS, ...CANVAS_TOKENS] as const

export type ColorToken = typeof COLOR_TOKENS[number]

/** Built-in accents (Precision Paper §4.2): accent, hover, signal (chrome on
 * the dark desk) and pale (selected chrome in light). officeview.css defines
 * the same values under [data-ov-accent=<key>]; red is the default. */
export const ACCENT_KEYS = ['red', 'blue', 'silver', 'forest', 'amber', 'violet', 'teal'] as const

export type AccentKey = typeof ACCENT_KEYS[number]

export type AccentScale = { accent: string; hover: string; signal: string; pale: string }

export const ACCENTS: Record<AccentKey, AccentScale & { name: string }> = {
  red: { name: 'Precision Red', accent: '#b32a2a', hover: '#8f1f1f', signal: '#d75353', pale: '#f7e6e6' },
  blue: { name: 'Precision Blue', accent: '#0b5fa5', hover: '#084a82', signal: '#2e86c8', pale: '#e3eef7' },
  silver: { name: 'Wafer Silver', accent: '#4a545e', hover: '#333b43', signal: '#9aa6b0', pale: '#e8ebed' },
  forest: { name: 'Forest Jade', accent: '#1f6b4a', hover: '#175238', signal: '#3e9b6e', pale: '#e2f0e8' },
  amber: { name: 'Copper Amber', accent: '#a85b12', hover: '#86480e', signal: '#d98e3b', pale: '#f7ebdd' },
  violet: { name: 'Iris Violet', accent: '#5b4cad', hover: '#483b8a', signal: '#8577d6', pale: '#e9e6f7' },
  teal: { name: 'Circuit Teal', accent: '#0e6e7e', hover: '#0a5663', signal: '#2e9db0', pale: '#e0f0f3' },
}

/** Resolved for the default (red) accent; the stylesheet derives them from
 * --ov-accent, so another accent changes all but the last three. Paper is
 * white in both themes, so dark keeps the accent tier here. */
const CANVAS_LIGHT: Record<CanvasToken, string> = {
  'selection': '#b32a2a',
  'selection-fill': 'rgba(179,42,42,.12)',
  'find': 'rgba(179,42,42,.14)',
  'find-active': '#b32a2a',
  'text-selection': 'rgba(179,42,42,.28)',
  'pending': '#eceff3',
  'pending-text': '#605e5c',
  'freeze': '#5f6368',
}

/** Values for the default (red) accent, with every var() and color-mix() of
 * the stylesheet resolved. */
export const THEME_DEFAULTS: { light: Record<ColorToken, string>; dark: Record<ColorToken, string> } = {
  light: {
    'surface': '#ffffff',
    'chrome': '#ffffff',
    'field': '#ffffff',
    'border': '#d9d9d9',
    'input': '#949494',
    'text': '#333333',
    'muted': '#666666',
    'icon': '#4a5560',
    'hover': '#ececec',
    'accent': '#b32a2a',
    'on-accent': '#ffffff',
    'header': '#f2f2f2',
    'header-text': '#4a5560',
    'header-active': '#f7e6e6',
    'gridline': '#d9d9d9',
    'backdrop': '#f2f2f2',
    'ring': '#b32a2a',
    'destructive': '#8f1f1f',
    'on-destructive': '#ffffff',
    'scrim': 'rgba(51,51,51,.4)',
    'error': '#8f1f1f',
    'dock': '#3c4854',
    'on-dock': '#ffffff',
    'dock-hover': '#4a5764',
    ...CANVAS_LIGHT,
  },
  dark: {
    'surface': '#22282f',
    'chrome': '#22282f',
    'field': '#1c2127',
    'border': '#39434e',
    'input': '#6b7680',
    'text': '#f2f2f2',
    'muted': '#b9c0c8',
    'icon': '#d7dde3',
    'hover': '#39434e',
    'accent': '#b32a2a',
    'on-accent': '#ffffff',
    'header': '#22282f',
    'header-text': '#d7dde3',
    'header-active': '#4a393f',
    'gridline': '#39434e',
    'backdrop': '#2b333b',
    'ring': '#d75353',
    'destructive': '#e57373',
    'on-destructive': '#1c2127',
    'scrim': 'rgba(0,0,0,.6)',
    'error': '#e57373',
    'dock': '#3c4854',
    'on-dock': '#ffffff',
    'dock-hover': '#4a5764',
    ...CANVAS_LIGHT,
    'pending': '#e1dfdd',
  },
}
