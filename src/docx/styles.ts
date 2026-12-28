import { attrs, elementChildren, getChildren, orderedChildren, type XmlNode } from '../core/xml'
import type { DocxParagraph, DocxTextRun } from './types'

export interface DocxTheme {
  colors: Map<string, string>
  fonts: Map<string, string>
}
export interface DocxStyleContext {
  theme: DocxTheme
  styles: Map<string, XmlNode>
  defaultParagraph?: string
  defaultTable?: string
  paragraphDefaults?: XmlNode
  runDefaults?: XmlNode
}

/** Whether `text` has a character Word sets in a run's complex-script font (`w:rFonts w:cs`): Hebrew, Arabic, Syriac, Thaana, Devanagari, Thai. */
export function hasComplexScript(text: string): boolean {
  return /[\u0590-\u05ff\u0600-\u06ff\u0700-\u074f\u0750-\u077f\u0780-\u07bf\u08a0-\u08ff\u0900-\u097f\u0e00-\u0e7f]/u.test(text)
}

/** Preserve the font's generic family when Office fonts are not installed. */
export function fontFamilyCss(family: string): string {
  const serif =
    /^(Cambria(?: Math)?|Constantia|Times New Roman|Georgia|Garamond|Palatino(?: Linotype)?|Book Antiqua)$/i.test(
      family
    )
  return `${JSON.stringify(family)}, ${serif ? 'serif' : 'sans-serif'}`
}

export function readTheme(root: XmlNode | undefined): DocxTheme {
  const theme: DocxTheme = { colors: new Map(), fonts: new Map() }
  const elements = getChildren(root, 'themeElements')[0]
  for (const [name, color] of elementChildren(getChildren(elements, 'clrScheme')[0])) {
    const value = attrs(getChildren(color, 'srgbClr')[0]).val ?? attrs(getChildren(color, 'sysClr')[0]).lastClr
    if (value) theme.colors.set(name, value)
  }
  for (const [alias, name] of [
    ['tx1', 'dk1'],
    ['tx2', 'dk2'],
    ['bg1', 'lt1'],
    ['bg2', 'lt2']
  ]) {
    const value = theme.colors.get(name)
    if (value) theme.colors.set(alias, value)
  }
  const scheme = getChildren(elements, 'fontScheme')[0]
  for (const family of ['major', 'minor']) {
    const font = getChildren(scheme, `${family}Font`)[0]
    const latin = attrs(getChildren(font, 'latin')[0]).typeface
    if (latin) {
      theme.fonts.set(`${family}HAnsi`, latin)
      theme.fonts.set(`${family}Ascii`, latin)
      theme.fonts.set(family, latin)
      theme.fonts.set(`+${family === 'major' ? 'mj' : 'mn'}-lt`, latin)
    }
    const ea = attrs(getChildren(font, 'ea')[0]).typeface
    if (ea) {
      theme.fonts.set(`${family}EastAsia`, ea)
      theme.fonts.set(`+${family === 'major' ? 'mj' : 'mn'}-ea`, ea)
    }
    const cs = attrs(getChildren(font, 'cs')[0]).typeface
    if (cs) {
      theme.fonts.set(`${family}Bidi`, cs)
      theme.fonts.set(`${family}Cs`, cs)
      theme.fonts.set(`+${family === 'major' ? 'mj' : 'mn'}-cs`, cs)
    }
  }
  return theme
}

export function styleContext(root: XmlNode | undefined, theme: DocxTheme): DocxStyleContext {
  const out: DocxStyleContext = { theme, styles: new Map() }
  const defaults = getChildren(root, 'docDefaults')[0]
  out.paragraphDefaults = getChildren(getChildren(defaults, 'pPrDefault')[0], 'pPr')[0]
  out.runDefaults = getChildren(getChildren(defaults, 'rPrDefault')[0], 'rPr')[0]
  for (const style of getChildren(root, 'style')) {
    const a = attrs(style)
    if (a.styleId) out.styles.set(a.styleId, style)
    if (a.default === '1' || a.default === 'true') {
      if (a.type === 'paragraph') out.defaultParagraph = a.styleId
      if (a.type === 'table') out.defaultTable = a.styleId
    }
  }
  return out
}

/** Base styles first; a broken/cyclic basedOn chain terminates at its first repeat. */
export function styleChain(id: string | undefined, context: DocxStyleContext): XmlNode[] {
  const out: XmlNode[] = [],
    visited = new Set<string>()
  while (id && !visited.has(id)) {
    visited.add(id)
    const style = context.styles.get(id)
    if (!style) break
    out.unshift(style)
    id = attrs(getChildren(style, 'basedOn')[0]).val
  }
  return out
}

import { parseDrawingColor, resolveDrawingColor, parseThemeContext, type ThemeContext, type DrawingColor } from '../drawing/style'
import type { TextAppearanceIssue } from '../drawing/text-parse'

const themeContextCache = new WeakMap<DocxTheme, ThemeContext>()

function getThemeContext(theme?: DocxTheme): ThemeContext | undefined {
  if (!theme) return undefined
  let ctx = themeContextCache.get(theme)
  if (!ctx) {
    ctx = parseThemeContext()
    for (const [name, value] of theme.colors) {
      if (/^[\da-f]{6}$/i.test(value)) {
        ctx.colors[name] = { kind: 'srgb', value, transforms: [] }
      }
    }
    themeContextCache.set(theme, ctx)
  }
  return ctx
}

function parseAngleAttribute(
  raw: string | undefined,
  issues?: TextAppearanceIssue[],
  feature?: string
): number | undefined {
  if (raw === undefined) return 0
  const n = Number(raw)
  if (!Number.isFinite(n) || n < -21600000 || n > 21600000) {
    if (issues && feature) {
      issues.push({
        kind: 'unsupported-text-appearance',
        feature,
        message: `WordArt angle ${raw} is out of range; using fallback`,
      })
    }
    return undefined
  }
  const rad = (n / 10800000) * Math.PI
  return Number.isFinite(rad) ? rad : 0
}

function textCssColor(color: DrawingColor): string {
  const rgb = [color.r, color.g, color.b]
  return color.a < 1 ? `rgba(${rgb.join(',')},${color.a})` : `#${rgb.map(v => v.toString(16).padStart(2, '0')).join('').toUpperCase()}`
}

/** The run's OpenType settings (`w:kern` and the w14 typography properties), for shaped text. */
function readOpenTypeProperties(rPr: XmlNode | undefined, out: Partial<DocxTextRun>): void {
  const kern = getChildren(rPr, 'kern')[0]
  if (kern) {
    // Half-points: the smallest font size that is kerned. Zero turns kerning off.
    const from = Number(attrs(kern).val)
    out.kernFromPt = Number.isFinite(from) && from > 0 ? from / 2 : 0
  }
  const ligatures = attrs(getChildren(rPr, 'ligatures')[0]).val
  if (ligatures !== undefined) {
    const value = String(ligatures).toLowerCase(), all = value === 'all'
    out.ligatures = { standard: all || value.includes('standard'), contextual: all || value.includes('contextual'), historical: all || value.includes('historical'), discretional: all || value.includes('discretional') }
  }
  const numForm = attrs(getChildren(rPr, 'numForm')[0]).val
  if (numForm !== undefined) out.numForm = numForm === 'lining' || numForm === 'oldStyle' ? numForm : undefined
  const numSpacing = attrs(getChildren(rPr, 'numSpacing')[0]).val
  if (numSpacing !== undefined) out.numSpacing = numSpacing === 'proportional' || numSpacing === 'tabular' ? numSpacing : undefined
  const sets = getChildren(rPr, 'stylisticSets')[0]
  if (sets) {
    out.stylisticSets = getChildren(sets, 'styleSet')
      .filter(set => !['0', 'false', 'off'].includes(String(attrs(set).val)))
      .map(set => Number(attrs(set).id))
      .filter(id => Number.isInteger(id) && id >= 1 && id <= 20)
  }
  const alternates = getChildren(rPr, 'cntxtAlts')[0]
  if (alternates) out.contextualAlternates = !['0', 'false', 'off'].includes(String(attrs(alternates).val))
}

export function readRunProperties(rPr: XmlNode | undefined, theme?: DocxTheme, issues?: TextAppearanceIssue[]): Partial<DocxTextRun> {
  const out: Partial<DocxTextRun> = {}
  const fonts = attrs(getChildren(rPr, 'rFonts')[0])
  const asciiFont = fonts.ascii ?? theme?.fonts.get(fonts.asciiTheme)
  const hAnsiFont = fonts.hAnsi ?? theme?.fonts.get(fonts.hAnsiTheme)
  const eaFont = fonts.eastAsia ?? theme?.fonts.get(fonts.eastAsiaTheme)
  const csFont = fonts.cs ?? theme?.fonts.get(fonts.cstheme)
  const isRtl = getChildren(rPr, 'rtl').length > 0 || getChildren(rPr, 'cs').length > 0
  const preferred = (isRtl || fonts.hint === 'cs')
    ? (csFont ?? asciiFont ?? hAnsiFont ?? eaFont)
    : fonts.hint === 'eastAsia'
      ? (eaFont ?? asciiFont ?? hAnsiFont ?? csFont)
      : (asciiFont ?? hAnsiFont ?? eaFont ?? csFont)
  if (preferred) out.fontFamily = preferred
  if (asciiFont || hAnsiFont || eaFont || csFont) {
    out.runFonts = {
      ...(asciiFont ? { ascii: asciiFont } : {}),
      ...(hAnsiFont ? { hAnsi: hAnsiFont } : {}),
      ...(eaFont ? { eastAsia: eaFont } : {}),
      ...(csFont ? { cs: csFont } : {}),
    }
  }
  const size = Number(attrs(getChildren(rPr, 'sz')[0]).val)
  if (Number.isFinite(size) && size > 0) out.fontSizePt = size / 2
  for (const [element, property] of [
    ['b', 'bold'],
    ['i', 'italic'],
    ['strike', 'strike']
  ] as const) {
    const node = getChildren(rPr, element)[0]
    if (node) out[property] = !['0', 'false', 'off'].includes(attrs(node).val)
  }
  const underline = getChildren(rPr, 'u')[0]
  if (underline) out.underline = attrs(underline).val !== 'none'
  const color = attrs(getChildren(rPr, 'color')[0])
  if (color.val !== undefined || color.themeColor) {
    out.color = color.val === 'auto' ? undefined : (color.val ?? theme?.colors.get(color.themeColor))
  }
  const highlight = attrs(getChildren(rPr, 'highlight')[0]).val
  if (highlight) out.highlight = highlight === 'none' ? undefined : highlight
  const vertAlign = attrs(getChildren(rPr, 'vertAlign')[0]).val
  if (vertAlign === 'superscript' || vertAlign === 'subscript') {
    out.vertAlign = vertAlign
  }
  readOpenTypeProperties(rPr, out)

  const textFill = getChildren(rPr, 'textFill')[0]
  if (textFill) {
    const rawChildren = orderedChildren(textFill).filter(([name]) => name !== '#text')
    if (rawChildren.length === 0) {
      // Explicit truly empty <w14:textFill/> element: CT_FillTextEffect specification:
      // "If this element has no child elements, a default of solid black fill is applied."
      // Overrides inherited/direct nonblack color, clears inherited gradient and noFill.
      out.color = '000000'
      out.textFill = undefined
      out.noFill = false
    } else {
      const grad = getChildren(textFill, 'gradFill')[0]
      const patt = getChildren(textFill, 'pattFill')[0]
      const blip = getChildren(textFill, 'blipFill')[0]
      const solid = getChildren(textFill, 'solidFill')[0]
      const noFill = getChildren(textFill, 'noFill')[0]

      if (noFill) {
        out.noFill = true
        out.textFill = undefined
      } else if (solid) {
        out.noFill = false
        out.textFill = undefined
        const themeCtx = getThemeContext(theme)
        const c = resolveDrawingColor(parseDrawingColor(solid), themeCtx)
        if (c) out.color = textCssColor(c)
      } else if (grad) {
        const gsLst = getChildren(grad, 'gsLst')[0]
        if (!gsLst) {
          // CT_GradientFillProperties: absent gsLst defaults to solid black fill.
          // Overrides inherited/direct nonblack color, clears inherited gradient and noFill.
          out.color = '000000'
          out.textFill = undefined
          out.noFill = false
        } else {
          const themeCtx = getThemeContext(theme)
          const stops = getChildren(gsLst, 'gs')
            .map(g => {
              const c = resolveDrawingColor(parseDrawingColor(g), themeCtx)
              const pos = attrs(g).pos
              const posNum = pos !== undefined && Number.isFinite(Number(pos)) ? Number(pos) : undefined
              return c && posNum !== undefined ? { position: posNum / 100000, color: textCssColor(c) } : undefined
            })
            .filter((s): s is { position: number; color: string } => !!s)
          const lin = getChildren(grad, 'lin')[0]
          const pathGrad = getChildren(grad, 'path')[0]
          if (pathGrad) {
            if (issues) issues.push({ kind: 'unsupported-text-appearance', feature: 'gradFill:path', message: 'WordArt path gradient is deferred; using first stop color' })
            if (stops.length > 0 && !out.color) out.color = stops[0].color
            out.textFill = undefined
          } else if (stops.length >= 2) {
            // Absent lin/path defaults to linear angle 0: CT_GradientFillProperties
            const angRaw = lin ? attrs(lin).ang : undefined
            const angle = parseAngleAttribute(angRaw, issues, 'gradFill:ang')
            if (angle !== undefined) {
              out.textFill = { kind: 'gradient', stops, angle }
            } else {
              if (stops.length > 0 && !out.color) out.color = stops[0].color
              out.textFill = undefined
            }
          } else {
            if (issues) issues.push({ kind: 'unsupported-text-appearance', feature: 'gradFill', message: 'WordArt gradient needs 2+ stops; using flat color' })
            if (stops.length > 0 && !out.color) out.color = stops[0].color
            out.textFill = undefined
          }
          out.noFill = false
        }
      } else if (patt) {
        const themeCtx = getThemeContext(theme)
        const fg = resolveDrawingColor(parseDrawingColor(getChildren(patt, 'fgClr')[0]), themeCtx)
        if (issues) issues.push({ kind: 'unsupported-text-appearance', feature: 'pattFill', message: 'WordArt pattern fill is unsupported; using flat color' })
        out.color = fg ? textCssColor(fg) : (out.color ?? '#000000')
        out.textFill = undefined
        out.noFill = false
      } else if (blip) {
        if (issues) issues.push({ kind: 'unsupported-text-appearance', feature: 'blipFill', message: 'WordArt picture fill is deferred; using flat color' })
        out.textFill = undefined
        out.noFill = false
      } else {
        const childName = rawChildren[0]?.[0] ?? 'unknownFill'
        if (issues) issues.push({ kind: 'unsupported-text-appearance', feature: `textFill:${childName}`, message: `WordArt fill ${childName} is unsupported; using flat fallback` })
        out.textFill = undefined
        out.noFill = false
      }
    }
  }

  const textOutline = getChildren(rPr, 'textOutline')[0]
  if (textOutline) {
    const wRaw = attrs(textOutline).w
    const wNum = wRaw !== undefined && Number.isFinite(Number(wRaw)) ? Number(wRaw) : undefined
    const solidLine = getChildren(textOutline, 'solidFill')[0]
    const themeCtx = getThemeContext(theme)
    const lineColor = solidLine ? resolveDrawingColor(parseDrawingColor(solidLine), themeCtx) : undefined
    if (lineColor && wNum !== undefined && wNum > 0) {
      out.textOutline = { color: textCssColor(lineColor), widthPx: Math.min((wNum * 96) / (12700 * 72), 100) }
    } else if (getChildren(textOutline, 'noFill').length) {
      out.textOutline = undefined
    } else {
      if (issues) issues.push({ kind: 'unsupported-text-appearance', feature: 'textOutline', message: 'WordArt outline needs a finite positive width and solid color; skipped' })
      out.textOutline = undefined
    }
  }

  const effectLst = getChildren(rPr, 'effectLst')[0]
  const glow = (effectLst ? getChildren(effectLst, 'glow')[0] : undefined) ?? getChildren(rPr, 'glow')[0]
  if (glow && issues) {
    issues.push({ kind: 'unsupported-text-appearance', feature: 'glow', message: 'WordArt text glow effect is unsupported; falling back to plain run' })
  }
  const reflection = (effectLst ? (getChildren(effectLst, 'reflection')[0] ?? getChildren(effectLst, 'refl')[0]) : undefined) ?? getChildren(rPr, 'reflection')[0] ?? getChildren(rPr, 'refl')[0]
  if (reflection && issues) {
    issues.push({ kind: 'unsupported-text-appearance', feature: 'reflection', message: 'WordArt text reflection effect is unsupported; falling back to plain run' })
  }

  const shadow = getChildren(rPr, 'shadow')[0] ?? (effectLst ? getChildren(effectLst, 'outerShdw')[0] : undefined) ?? getChildren(rPr, 'outerShdw')[0]
  if (shadow) {
    const sa = attrs(shadow)
    const themeCtx = getThemeContext(theme)
    const shadowColor = resolveDrawingColor(parseDrawingColor(shadow), themeCtx)
    if (shadowColor) {
      const distRaw = sa.dist
      const distNum = distRaw !== undefined ? Number(distRaw) : 0
      const dirAngle = parseAngleAttribute(sa.dir, issues, 'shadow:dir')

      if (dirAngle === undefined || !Number.isFinite(distNum) || distNum < -100000000 || distNum > 100000000) {
        if (issues && dirAngle !== undefined) {
          issues.push({ kind: 'unsupported-text-appearance', feature: 'shadow:dist', message: 'WordArt shadow distance is out of range; skipped' })
        }
        out.textShadow = undefined
      } else {
        const distPx = distNum / 9525
        const blurRaw = sa.blurRad ?? sa.bluRad
        const blurNum = blurRaw !== undefined ? Number(blurRaw) : undefined
        const blurPx = blurNum !== undefined && Number.isFinite(blurNum) ? Math.min(Math.max(0, blurNum / 9525), 100) : 0
        const cos = Math.cos(dirAngle)
        const sin = Math.sin(dirAngle)
        const offsetX = Number.isFinite(cos * distPx) ? cos * distPx : 0
        const offsetY = Number.isFinite(sin * distPx) ? sin * distPx : 0
        out.textShadow = {
          color: textCssColor(shadowColor),
          blurPx,
          offsetX,
          offsetY,
        }
      }
    } else {
      if (issues) issues.push({ kind: 'unsupported-text-appearance', feature: 'shadow', message: 'WordArt shadow needs a resolvable color; skipped' })
    }
  }

  return out
}

export type AppearanceCategory = 'fill' | 'outline' | 'shadow' | 'glow' | 'reflection'

export function authoredCategories(rPr: XmlNode | undefined): Set<AppearanceCategory> {
  const set = new Set<AppearanceCategory>()
  if (!rPr) return set
  if (getChildren(rPr, 'textFill').length > 0) {
    set.add('fill')
  }
  if (getChildren(rPr, 'textOutline').length > 0) {
    set.add('outline')
  }
  const effectLst = getChildren(rPr, 'effectLst')[0]
  if (getChildren(rPr, 'shadow').length > 0 || getChildren(rPr, 'outerShdw').length > 0 || (effectLst && getChildren(effectLst, 'outerShdw').length > 0)) {
    set.add('shadow')
  }
  if (getChildren(rPr, 'glow').length > 0 || (effectLst && getChildren(effectLst, 'glow').length > 0)) {
    set.add('glow')
  }
  if (getChildren(rPr, 'reflection').length > 0 || getChildren(rPr, 'refl').length > 0 || (effectLst && (getChildren(effectLst, 'reflection').length > 0 || getChildren(effectLst, 'refl').length > 0))) {
    set.add('reflection')
  }
  return set
}

export function issueCategory(feature: string): 'fill' | 'outline' | 'shadow' | 'glow' | 'reflection' {
  if (feature.startsWith('gradFill') || feature.startsWith('pattFill') || feature.startsWith('blipFill') || feature.startsWith('textFill')) {
    return 'fill'
  }
  if (feature === 'textOutline' || feature.startsWith('textOutline:')) return 'outline'
  if (feature === 'shadow' || feature.startsWith('shadow:') || feature === 'outerShdw' || feature.startsWith('outerShdw:')) return 'shadow'
  if (feature === 'glow' || feature.startsWith('glow:')) return 'glow'
  if (feature === 'reflection' || feature.startsWith('reflection:') || feature === 'refl' || feature.startsWith('refl:')) return 'reflection'
  return 'fill'
}

/** Table layers sit below paragraph styles and above document defaults. */
export interface ParagraphStyleLayers { pPr: Array<XmlNode | undefined>; rPr: Array<XmlNode | undefined> }
export function paragraphRunDefaults(
  p: XmlNode,
  context?: DocxStyleContext,
  table?: ParagraphStyleLayers,
  inheritedIssues?: TextAppearanceIssue[]
): Partial<DocxTextRun> {
  if (!context) return {}
  const id = attrs(getChildren(getChildren(p, 'pPr')[0], 'pStyle')[0]).val ?? context.defaultParagraph
  const layerNodes: Array<XmlNode | undefined> = [
    context.runDefaults,
    ...(table?.rPr ?? []),
    ...styleChain(id, context).map(style => getChildren(style, 'rPr')[0])
  ]
  const activeIssues = new Map<'fill' | 'outline' | 'shadow' | 'glow' | 'reflection', TextAppearanceIssue>()
  const merged: Partial<DocxTextRun> = {}

  for (const node of layerNodes) {
    if (!node) continue
    const authored = authoredCategories(node)
    const layerIssues: TextAppearanceIssue[] = []
    const layerProps = readRunProperties(node, context.theme, layerIssues)
    // Script font candidates merge per key (later layers win per script);
    // a blind assign would let a layer without East Asian fonts erase an
    // earlier layer's eastAsia/cs choice before script detection runs.
    const mergedFonts = { ...merged.runFonts, ...layerProps.runFonts }
    Object.assign(merged, layerProps)
    if (Object.keys(mergedFonts).length > 0) merged.runFonts = mergedFonts
    else delete merged.runFonts

    for (const cat of ['fill', 'outline', 'shadow', 'glow', 'reflection'] as const) {
      if (authored.has(cat)) {
        const issue = layerIssues.find(i => issueCategory(i.feature) === cat)
        if (issue) {
          activeIssues.set(cat, issue)
        } else {
          // Explicit supported override or clear suppresses earlier issue in this category
          activeIssues.delete(cat)
        }
      }
    }
  }

  if (inheritedIssues) {
    for (const issue of activeIssues.values()) {
      if (!inheritedIssues.some(existing => existing.kind === issue.kind && existing.feature === issue.feature)) {
        inheritedIssues.push(issue)
      }
    }
  }

  return merged
}

/** The size of the text a document's default paragraph style gives, in twips: Word's character unit for indents. */
function characterUnitTwips(context: DocxStyleContext): number {
  let halfPoints = 20
  for (const rPr of [context.runDefaults, ...styleChain(context.defaultParagraph, context).map(style => getChildren(style, 'rPr')[0])])
    halfPoints = Number(attrs(getChildren(rPr, 'sz')[0]).val) || halfPoints
  return halfPoints * 10
}

/**
 * The indents of a paragraph through its style layers. An indent in character units (w:leftChars and so on) is no
 * lesser copy of the one in twips: once a layer gives one, a later layer's twips do not replace it, only a later
 * character unit does, and zero there gives the word back to the twips ([MS-OI29500] 2.1.44). A left indent in
 * character units is where a hanging first line starts, so the hanging part is added to it for the other lines
 * (measured in Word for Mac; Word writes w:left beside it as that sum).
 */
class IndentCascade {
  private left?: number
  private right?: number
  private first?: number
  private charLeft?: number
  private charRight?: number
  private charFirst?: number

  private get hanging(): number { return Math.max(0, -(this.charFirst ?? this.first ?? 0)) }

  add(ind: Record<string, string | undefined>, context: DocxStyleContext): void {
    const number = (value: string | undefined): number | undefined => value === undefined || !Number.isFinite(Number(value)) ? undefined : Number(value)
    const units = (chars: number): number => chars / 100 * characterUnitTwips(context)
    const left = number(ind.left ?? ind.start), right = number(ind.right ?? ind.end)
    const hanging = number(ind.hanging), first = number(ind.firstLine) ?? (hanging === undefined ? undefined : -hanging)
    const hangingChars = number(ind.hangingChars), firstChars = number(ind.firstLineChars) || (hangingChars === undefined ? number(ind.firstLineChars) : -hangingChars)
    const leftChars = number(ind.leftChars ?? ind.startChars), rightChars = number(ind.rightChars ?? ind.endChars)
    if (first !== undefined) this.first = first
    if (firstChars !== undefined) this.charFirst = firstChars ? first ?? units(firstChars) : undefined
    if (left !== undefined) this.left = left
    if (leftChars !== undefined) this.charLeft = leftChars ? left !== undefined ? left - this.hanging : units(leftChars) : undefined
    if (right !== undefined) this.right = right
    if (rightChars !== undefined) this.charRight = rightChars ? right ?? units(rightChars) : undefined
  }

  applyTo(paragraph: DocxParagraph): void {
    const first = this.charFirst ?? this.first, right = this.charRight ?? this.right
    const left = this.charLeft === undefined ? this.left : this.charLeft + this.hanging
    if (left !== undefined) paragraph.indentLeftTwips = left
    if (right !== undefined) paragraph.indentRightTwips = right
    if (first !== undefined) paragraph.indentFirstLineTwips = first
  }
}

export function applyParagraphDefaults(paragraph: DocxParagraph, p: XmlNode, context?: DocxStyleContext, table?: ParagraphStyleLayers, listLevel?: XmlNode): void {
  if (!context) return
  const direct = getChildren(p, 'pPr')[0]
  const id = attrs(getChildren(direct, 'pStyle')[0]).val ?? context.defaultParagraph
  let lineValue: number | undefined, lineRule: 'auto' | 'exact' | 'atLeast' = 'auto'
  let jc: string | undefined
  const indents = new IndentCascade()
  for (const pPr of [context.paragraphDefaults, ...(table?.pPr ?? []), ...styleChain(id, context).map(style => getChildren(style, 'pPr')[0]), direct]) {
    const spacing = attrs(getChildren(pPr, 'spacing')[0])
    if (spacing.before !== undefined) paragraph.spacingBeforeTwips = Number(spacing.before)
    if (spacing.after !== undefined) paragraph.spacingAfterTwips = Number(spacing.after)
    if (spacing.line !== undefined) lineValue = Number(spacing.line)
    if (spacing.lineRule !== undefined) lineRule = spacing.lineRule as typeof lineRule
    jc = attrs(getChildren(pPr, 'jc')[0]).val ?? jc
    // BiDi direction inherits like other paragraph properties (CT_OnOff:
    // absent value means on). Later layers, including direct formatting, win.
    const bidiNode = getChildren(pPr, 'bidi')[0]
    if (bidiNode) paragraph.bidi = !['0', 'false', 'off'].includes(attrs(bidiNode).val as string)
    // the indents of the item's list level come after the styles' and before the paragraph's own
    for (const from of pPr === direct ? [listLevel, direct] : [pPr]) {
      const ind = getChildren(from, 'ind')[0]
      if (ind) indents.add(attrs(ind), context)
    }
    const outline = attrs(getChildren(pPr, 'outlineLvl')[0]).val
    if (outline !== undefined) paragraph.outlineLevel = Number(outline)
    const pageBreakBefore = getChildren(pPr, 'pageBreakBefore')[0]
    if (pageBreakBefore) paragraph.pageBreakBefore = !['0', 'false', 'off'].includes(attrs(pageBreakBefore).val as string)
    for (const name of ['kinsoku', 'overflowPunct', 'autoSpaceDE', 'autoSpaceDN', 'widowControl'] as const) {
      const node = getChildren(pPr, name)[0]
      if (node) paragraph[name] = !['0', 'false', 'off'].includes(attrs(node).val as string)
    }
  }
  indents.applyTo(paragraph)
  if (lineValue !== undefined) paragraph.lineSpacing = { value: lineValue, rule: lineRule }
  // Logical start/end (and no authored alignment, which means start) resolve
  // against the FINAL direction, wherever in the cascade either came from:
  // start is the right margin of an RTL paragraph (visual review NEW-2).
  if (jc === undefined || jc === 'start' || jc === 'end') paragraph.align = (jc === 'end') === !paragraph.bidi ? 'right' : 'left'
  else paragraph.align = jc === 'both' ? 'justify' : jc === 'center' || jc === 'right' ? jc : 'left'
}
