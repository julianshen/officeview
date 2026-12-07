/**
 * Document math settings (`m:mathPr` in Word's settings part), ECMA-376 Part 1 §22.1.2. Lengths are twips. Settings
 * never refuse and never throw: a missing or invalid value keeps its default, and so does input that is not a usable
 * node (a non-node child is skipped; a child list longer than any document could hold, or an adapter that throws,
 * gives the defaults).
 */
import { M_NS } from './xml/names.js'
import type { OmmlNodeLike } from './xml/node.js'
import { XML_LIMITS } from './xml/read.js'

export type MathSettings = {
  brkBin: 'before' | 'after' | 'repeat'
  brkBinSub: '--' | '-+' | '+-'
  defJc: 'left' | 'right' | 'center' | 'centerGroup'
  dispDef: boolean
  interSp: number
  intraSp: number
  intLim: 'subSup' | 'undOvr'
  naryLim: 'subSup' | 'undOvr'
  lMargin: number
  rMargin: number
  mathFont: string
  postSp: number
  preSp: number
  smallFrac: boolean
  wrapIndent: number
  wrapRight: boolean
}

export const DEFAULT_MATH_SETTINGS: MathSettings = Object.freeze({
  brkBin: 'before', brkBinSub: '--', defJc: 'centerGroup', dispDef: true, interSp: 0, intraSp: 0, intLim: 'subSup', naryLim: 'undOvr',
  lMargin: 0, rMargin: 0, mathFont: 'Cambria Math', postSp: 0, preSp: 0, smallFrac: false, wrapIndent: 1440, wrapRight: false,
})

const ENUMS: Partial<Record<keyof MathSettings, readonly string[]>> = {
  brkBin: ['before', 'after', 'repeat'],
  brkBinSub: ['--', '-+', '+-'],
  defJc: ['left', 'right', 'center', 'centerGroup'],
  intLim: ['subSup', 'undOvr'],
  naryLim: ['subSup', 'undOvr'],
}

/** Numbers whose value when present without `val` differs from their absent value: §22.1.2.59 and §22.1.2.90. */
const PRESENT_WITHOUT_VAL: Partial<Record<keyof MathSettings, number>> = { lMargin: 1440, rMargin: 1440 }

function mathVal(node: OmmlNodeLike): string | null {
  for (const ns of M_NS) {
    const value = node.getAttributeNS?.(ns, 'val')
    if (value != null) return value
  }
  return null
}

export function parseMathSettings(mathPr: OmmlNodeLike | undefined): MathSettings {
  try {
    return read(mathPr)
  } catch {
    return DEFAULT_MATH_SETTINGS
  }
}

function read(mathPr: OmmlNodeLike | undefined): MathSettings {
  const out: Record<string, unknown> = { ...DEFAULT_MATH_SETTINGS }
  const list = mathPr?.childNodes
  const length = list?.length ?? 0
  if (!Number.isInteger(length) || length < 0 || length > XML_LIMITS.elements) return DEFAULT_MATH_SETTINGS
  for (let i = 0; i < length; i++) {
    const child = list![i]
    if (child === null || typeof child !== 'object' || child.nodeType !== 1 || !M_NS.includes(child.namespaceURI ?? '')) continue
    const name = child.localName as keyof MathSettings
    if (!(name in DEFAULT_MATH_SETTINGS)) continue
    const value = mathVal(child)
    const fallback = DEFAULT_MATH_SETTINGS[name]
    if (typeof fallback === 'boolean') {
      if (value === null || ['1', 'on', 'true'].includes(value)) out[name] = true
      else if (['0', 'off', 'false'].includes(value)) out[name] = false
    } else if (typeof fallback === 'number') {
      if (value === null) out[name] = PRESENT_WITHOUT_VAL[name] ?? fallback
      else if (/^-?\d{1,9}$/.test(value)) out[name] = Number(value)
    } else if (ENUMS[name]) {
      if (value !== null && ENUMS[name]!.includes(value)) out[name] = value
    } else if (value !== null) {
      out[name] = value
    }
  }
  return out as MathSettings
}

/** Why a caller-supplied settings object is out of domain, or undefined when every field is valid. */
export function settingsError(settings: unknown): string | undefined {
  if (settings === null || typeof settings !== 'object') return 'settings must be an object'
  const given = settings as Record<string, unknown>
  for (const name of Object.keys(DEFAULT_MATH_SETTINGS) as (keyof MathSettings)[]) {
    const value = given[name], fallback = DEFAULT_MATH_SETTINGS[name], allowed = ENUMS[name]
    const ok = allowed ? typeof value === 'string' && allowed.includes(value)
      : typeof fallback === 'number' ? typeof value === 'number' && Number.isFinite(value)
        : typeof value === typeof fallback
    if (!ok) return `settings.${name} is ${String(value)}`
  }
  return undefined
}
