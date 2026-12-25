/**
 * Theme root attributes (spec §6.2, §6.8). Eager and small: it must not
 * import src/styles/tokens.ts. The missing-stylesheet check lives in
 * styleWarning.ts, which only the lazy chunks import.
 */

export type ThemeMode = 'light' | 'dark' | 'system'

/** A built-in accent, or 'custom' for the colour given as `customAccent`. */
export type Accent = 'red' | 'blue' | 'silver' | 'forest' | 'amber' | 'violet' | 'teal' | 'custom'

/** Inline custom property for accent="custom": the stylesheet derives the
 * hover, signal and pale tiers from it. Anything but #RRGGBB is ignored, so
 * the default accent shows. */
export function accentVars(accent: Accent | undefined, customAccent: string | undefined): Record<string, string> | undefined {
  return accent === 'custom' && customAccent && /^#[0-9a-f]{6}$/i.test(customAccent) ? { '--ov-accent': customAccent } : undefined
}

/** Attributes for a viewer's outer wrapper: the theme root every token and
 * scoped rule hangs off. */
export function themeRootProps(mode: ThemeMode | undefined, instance: string, accent?: Accent): { 'data-ov-theme-root': ''; 'data-ov-theme': ThemeMode; 'data-ov-accent': Accent; 'data-ov-instance': string } {
  return { 'data-ov-theme-root': '', 'data-ov-theme': mode ?? 'system', 'data-ov-accent': accent ?? 'red', 'data-ov-instance': instance }
}
