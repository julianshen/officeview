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
] as const

/** Overlay colours drawn on paper (white in both themes, decision B). */
export const CANVAS_TOKENS = [
  'selection', 'selection-fill', 'find', 'find-active', 'text-selection', 'pending', 'pending-text', 'freeze',
] as const

export type CanvasToken = typeof CANVAS_TOKENS[number]

export const COLOR_TOKENS = [...CHROME_TOKENS, ...CANVAS_TOKENS] as const

export type ColorToken = typeof COLOR_TOKENS[number]

const CANVAS_LIGHT: Record<CanvasToken, string> = {
  'selection': '#107c41',
  'selection-fill': 'rgba(16,124,65,.12)',
  'find': 'rgba(255,214,0,.45)',
  'find-active': '#ca5010',
  'text-selection': 'rgba(64,128,255,.35)',
  'pending': '#eceff3',
  'pending-text': '#605e5c',
  'freeze': '#5f6368',
}

export const THEME_DEFAULTS: { light: Record<ColorToken, string>; dark: Record<ColorToken, string> } = {
  light: {
    'surface': '#ffffff',
    'chrome': '#fafafa',
    'field': '#ffffff',
    'border': '#e4e4e7',
    'input': '#8b8b93',
    'text': '#09090b',
    'muted': '#71717a',
    'icon': '#3f3f46',
    'hover': '#f4f4f5',
    'accent': '#18181b',
    'on-accent': '#fafafa',
    'header': '#fafafa',
    'header-text': '#3f3f46',
    'header-active': '#e4e4e7',
    'gridline': '#e4e4e7',
    'backdrop': '#f4f4f5',
    'ring': '#71717a',
    'destructive': '#dc2626',
    'on-destructive': '#ffffff',
    'scrim': 'rgba(9,9,11,.4)',
    'error': '#dc2626',
    ...CANVAS_LIGHT,
  },
  dark: {
    'surface': '#18181b',
    'chrome': '#09090b',
    'field': '#09090b',
    'border': '#27272a',
    'input': '#71717a',
    'text': '#fafafa',
    'muted': '#a1a1aa',
    'icon': '#d4d4d8',
    'hover': '#27272a',
    'accent': '#fafafa',
    'on-accent': '#18181b',
    'header': '#18181b',
    'header-text': '#d4d4d8',
    'header-active': '#3f3f46',
    'gridline': '#27272a',
    'backdrop': '#09090b',
    'ring': '#a1a1aa',
    'destructive': '#dc2626',
    'on-destructive': '#ffffff',
    'scrim': 'rgba(0,0,0,.6)',
    'error': '#f87171',
    ...CANVAS_LIGHT,
    'pending': '#e1dfdd',
  },
}
