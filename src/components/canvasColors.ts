/** Canvas UI colours only: paper, authored content and gridlines never use these.
 * Lazy in both viewers. Ancestor-only stylesheet changes are sampled on the next
 * theme change or remount; root style/class/theme changes are observed directly.
 */
import { useEffect, useState, type RefObject } from 'react'
import { CANVAS_TOKENS, type CanvasToken } from '../styles/tokens'
import type { ThemeMode } from './theme'
export type { CanvasToken }
export type CanvasColors = Partial<Record<CanvasToken, string>>
/** The stylesheet writes the accent washes as `color-mix(in srgb, #rrggbb N%, transparent)`, and a custom property
 * keeps that text. Canvas 2D ignores a colour it cannot parse, so it is reduced to rgba() here; anything else passes through. */
const WASH = /^color-mix\(in srgb,\s*#([0-9a-f]{6})\s+([\d.]+)%,\s*transparent\)$/i
export function canvasColor(value: string): string {
  const wash = WASH.exec(value)
  if (!wash) return value
  const n = parseInt(wash[1], 16)
  return `rgba(${n >> 16},${n >> 8 & 255},${n & 255},${Number(wash[2]) / 100})`
}
export function readCanvasColors(root: Element): CanvasColors {
  const style = root.ownerDocument.defaultView!.getComputedStyle(root)
  // A browser has already substituted var() in a computed custom property; an engine that has not (jsdom) gets it here.
  const read = (name: string, depth = 0): string => {
    const value = style.getPropertyValue(name).trim()
    return depth < 4 && value.includes('var(') ? value.replace(/var\((--[\w-]+)\)/g, (_, inner: string) => read(inner, depth + 1)) : value
  }
  return Object.fromEntries(CANVAS_TOKENS.flatMap(token => {
    const value = read(`--ov-color-${token}`)
    return value ? [[token, canvasColor(value)]] : []
  }))
}
export function paletteKey(colors: CanvasColors): string {
  return JSON.stringify(CANVAS_TOKENS.map(token => colors[token] ?? ''))
}
export function useCanvasColors(root: RefObject<Element | null>, mode: ThemeMode): { colors: CanvasColors; key: string } {
  const [palette, setPalette] = useState(() => ({colors: {} as CanvasColors, key: paletteKey({})}))
  useEffect(() => {
    const el = root.current
    if (!el) return
    const update = () => {
      const colors = readCanvasColors(el), key = paletteKey(colors)
      setPalette(previous => previous.key === key ? previous : {colors, key})
    }
    update()
    const media = el.ownerDocument.defaultView?.matchMedia?.('(prefers-color-scheme: dark)')
    media?.addEventListener('change', update)
    const observer = new MutationObserver(update)
    observer.observe(el, {attributes:true, attributeFilter:['style','class','data-ov-theme','data-ov-accent']})
    return () => { observer.disconnect(); media?.removeEventListener('change', update) }
  }, [root, mode])
  return palette
}
