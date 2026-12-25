import { describe, it, expect } from 'vitest'
import { existsSync, readFileSync } from 'node:fs'
import { join } from 'node:path'
import { eagerModules, type ModuleMap } from './helpers/eager-graph'
import {
  alertCls, buttonCls, checkboxCls, dialogBackdropCls, dialogFooterCls, dialogPanelCls, dialogTitleCls, errorAlertCls, focusRing, footnoteCls, iconButtonCls, inputBaseCls, inputCls, insetFocusRing,
  menuItemCls, menuItemTouchCls, panelCls, radioCls, sectionLabelCls, selectCls, separatorCls, sheetScrimCls, tabCls,
} from '../src/components/ui/kit'

const KIT = 'src/components/ui/kit.ts'
const MENU = 'src/components/ui/menu.tsx'

describe('ui kit', () => {
  it('every interactive builder carries the compact height, the coarse 44 px floor, disabled and focus styles', () => {
    for (const cls of [buttonCls(), buttonCls('default'), buttonCls('ghost', 'icon'), inputCls, selectCls, menuItemCls]) {
      expect(cls).toMatch(/ov:(min-)?h-\(--ov-control-height\)|ov:size-\(--ov-control-height\)/)
      expect(cls).toContain('ov:coarse:min-h-11')
      expect(cls).toContain('ov:coarse:min-w-11')
      expect(cls).toContain('ov:focus-visible:outline-ring')
      expect(cls).toContain('ov:disabled:opacity-50')
      expect(cls).toContain('ov:disabled:cursor-default')
    }
  })

  it('the icon-tone ghost icon button draws its glyph in the icon colour, keeping the ghost icon button\'s other classes; disabled, it is muted with no hover fill', () => {
    const cls = iconButtonCls.split(/\s+/)
    expect(cls).toContain('ov:text-icon')
    expect(cls).not.toContain('ov:text-text')
    expect(cls).not.toContain('ov:hover:bg-hover')
    const ghost = buttonCls('ghost', 'icon').split(/\s+/)
    const swap: Record<string, string> = { 'ov:text-text': 'ov:text-icon', 'ov:hover:bg-hover': 'ov:enabled:hover:bg-hover' }
    expect(new Set(cls)).toEqual(new Set([...ghost.map(c => swap[c] ?? c), 'ov:disabled:text-muted']))
    for (const c of ['ov:coarse:min-h-11', 'ov:coarse:min-w-11', 'ov:border-0', 'ov:bg-transparent', 'ov:p-0', 'ov:focus-visible:outline-ring', 'ov:motion-reduce:transition-none']) expect(cls).toContain(c)
  })

  it('every builder that sets a transition turns it off under reduced motion', () => {
    const variants = ['default', 'outline', 'ghost', 'destructive'] as const, sizes = ['default', 'sm', 'icon'] as const
    const all = [
      ...variants.flatMap(v => sizes.map(s => buttonCls(v, s))), inputCls, selectCls, checkboxCls, menuItemCls,
      panelCls('popover'), panelCls('sheet'), separatorCls, sectionLabelCls, footnoteCls, alertCls, focusRing,
      radioCls, dialogBackdropCls, dialogPanelCls, dialogTitleCls, dialogFooterCls, tabCls(true), tabCls(false),
    ]
    const animated = all.filter(cls => /(^|\s)ov:(transition|duration-|animate-)/.test(cls))
    expect(animated.length, 'buttons animate their colours').toBeGreaterThanOrEqual(12)
    for (const cls of animated) expect(cls).toContain('ov:motion-reduce:transition-none')
  })

  it('the checkbox is a 16 px native control with the accent colour, focus ring and disabled styles, and no 30 px box', () => {
    expect(checkboxCls).toContain('ov:size-4')
    expect(checkboxCls).toContain('ov:accent-ring')
    expect(checkboxCls).toContain('ov:focus-visible:outline-ring')
    expect(checkboxCls).toContain('ov:disabled:opacity-50')
    expect(checkboxCls).toContain('ov:disabled:cursor-default')
    expect(checkboxCls).not.toContain('--ov-control-height')
    expect(checkboxCls).not.toContain('ov:coarse:min-h-11')
  })

  it('the radio is a 16 px native control like the checkbox: accent colour, focus ring, disabled styles, no 30 px box (restyle stage 3)', () => {
    for (const cls of ['ov:size-4', 'ov:accent-ring', 'ov:focus-visible:outline-ring', 'ov:disabled:opacity-50', 'ov:disabled:cursor-default']) expect(radioCls).toContain(cls)
    expect(radioCls).not.toContain('--ov-control-height')
    expect(radioCls).not.toContain('ov:coarse:min-h-11')
  })

  it('the dialog shell: a scrim backdrop above the viewer chrome, a popover panel, a title and a sticky footer (restyle stage 3)', () => {
    const backdrop = dialogBackdropCls.split(' ')
    for (const cls of ['ov:fixed', 'ov:inset-0', 'ov:bg-scrim', 'ov:flex', 'ov:items-center', 'ov:justify-center', 'ov:z-20']) expect(backdrop).toContain(cls)
    for (const cls of ['ov:rounded-panel', 'ov:border-border', 'ov:shadow-popover', 'ov:bg-surface', 'ov:accent-rule', 'ov:px-4', 'ov:max-h-[85dvh]', 'ov:overflow-y-auto']) expect(dialogPanelCls.split(' ')).toContain(cls)
    expect(dialogPanelCls).toContain('ov:w-[min(480px,calc(100vw-16px))]')
    for (const cls of ['ov:text-base', 'ov:font-semibold', 'ov:text-text']) expect(dialogTitleCls.split(' ')).toContain(cls)
    // The footer bleeds through its scroller's bottom padding (S3-R6): the sheet and dialog panels declare it.
    for (const cls of ['ov:sticky', 'ov:bottom-[calc(-1*var(--ov-footer-bleed,0px))]', 'ov:mb-[calc(-1*var(--ov-footer-bleed,0px))]', 'ov:pb-[calc(var(--ov-footer-bleed,0px)+env(safe-area-inset-bottom,0px))]', 'ov:flex', 'ov:justify-end', 'ov:gap-2', 'ov:border-t', 'ov:border-border', 'ov:bg-surface', 'ov:pt-3']) expect(dialogFooterCls.split(' ')).toContain(cls)
    expect(dialogPanelCls.split(' ')).toContain('ov:[--ov-footer-bleed:16px]')
    expect(panelCls('sheet').split(' ')).toContain('ov:[--ov-footer-bleed:6px]')
  })

  it('the phone sheet scrim: covers the page with the scrim, under the sheet (z 4) and inside the grid popup (restyle stage 5)', () => {
    const scrim = sheetScrimCls.split(' ')
    for (const cls of ['ov:fixed', 'ov:inset-0', 'ov:z-3', 'ov:bg-scrim']) expect(scrim).toContain(cls)
  })

  it('a tab is a ghost control; only the active tab has the accent underline (restyle stage 3)', () => {
    const active = tabCls(true).split(' '), idle = tabCls(false).split(' ')
    for (const cls of [active, idle]) {
      for (const c of ['ov:h-(--ov-control-height)', 'ov:px-3', 'ov:text-sm', 'ov:coarse:min-h-11', 'ov:focus-visible:outline-ring', 'ov:bg-transparent']) expect(cls).toContain(c)
    }
    expect(active).toContain('ov:border-ring')
    expect(active).toContain('ov:text-text')
    expect(idle).not.toContain('ov:border-ring')
    expect(idle).toContain('ov:text-muted')
    expect(idle).toContain('ov:hover:text-text')
  })

  it('every class is ov-prefixed', () => {
    const all = [
      buttonCls('default'), buttonCls('outline', 'sm'), buttonCls('ghost', 'icon'), buttonCls('destructive'), inputCls, selectCls, checkboxCls,
      menuItemCls, panelCls('popover'), panelCls('sheet'), separatorCls, sectionLabelCls, footnoteCls, alertCls, focusRing,
      radioCls, dialogBackdropCls, dialogPanelCls, dialogTitleCls, dialogFooterCls, tabCls(true), tabCls(false), sheetScrimCls,
    ]
    for (const cls of all) {
      for (const token of cls.split(/\s+/).filter(Boolean)) expect(token, token).toMatch(/^ov:/)
    }
  })

  it('variants differ and the primary uses the accent tokens', () => {
    expect(buttonCls('default')).toContain('ov:bg-accent')
    expect(buttonCls('default')).toContain('ov:text-on-accent')
    expect(new Set((['default', 'outline', 'ghost', 'destructive'] as const).map(v => buttonCls(v))).size).toBe(4)
  })

  it('defaults to the outline variant at the default size, and the icon size is a 30 px square', () => {
    expect(buttonCls()).toBe(buttonCls('outline', 'default'))
    expect(buttonCls('ghost', 'icon')).toContain('ov:size-(--ov-control-height)')
    expect(buttonCls('ghost', 'icon')).not.toBe(buttonCls('ghost', 'default'))
    expect(buttonCls('outline', 'sm')).not.toBe(buttonCls('outline', 'default'))
  })

  it('the select is the input plus room for the chevron', () => {
    // The input's horizontal padding splits into left and right, so one class sets each side (fix round 1).
    expect(selectCls).toContain(inputCls.replace('ov:px-2', 'ov:pl-2 ov:pr-7'))
    expect(selectCls.split(' ')).not.toContain('ov:px-2')
    expect(selectCls).toContain('ov:select-chevron')
  })

  it('the panels, separator, labels and alert use the restyle tokens', () => {
    expect(panelCls('popover')).toContain('ov:rounded-panel')
    expect(panelCls('popover')).toContain('ov:shadow-popover')
    expect(panelCls('popover')).toContain('ov:bg-surface')
    expect(panelCls('sheet')).toContain('ov:rounded-t-sheet')
    expect(panelCls('sheet')).toContain('ov:border-t')
    expect(panelCls('sheet')).not.toBe(panelCls('popover'))
    expect(separatorCls).toContain('ov:h-px')
    expect(sectionLabelCls).toContain('ov:text-xs')
    expect(footnoteCls).toContain('ov:text-sm')
    expect(alertCls).toContain('ov:rounded-control')
    expect(focusRing).toContain('ov:focus-visible:outline-2')
    expect(focusRing).toContain('ov:focus-visible:outline-offset-2')
  })

  it('stage 4 pieces: inputBaseCls is inputCls without the width, menuItemTouchCls is 44 px on any pointer, errorAlertCls is the error alert', () => {
    expect(inputCls).toBe(`${inputBaseCls} ov:w-full`)
    expect(inputBaseCls.split(/\s+/).some(t => t.startsWith('ov:w-'))).toBe(false)
    const touch = menuItemTouchCls.split(/\s+/)
    expect(touch).toContain('ov:min-h-11')
    expect(touch).not.toContain('ov:coarse:min-h-11')
    expect(touch).not.toContain('ov:coarse:min-w-11')
    expect(errorAlertCls).toBe(alertCls.replace('ov:text-text', 'ov:text-error').replace('ov:accent-bar', 'ov:error-bar'))
    expect(errorAlertCls.split(/\s+/)).toContain('ov:text-error')
    expect(errorAlertCls.split(/\s+/)).not.toContain('ov:text-text')
    for (const cls of [menuItemCls, menuItemTouchCls]) {
      for (const t of ['ov:aria-disabled:text-muted', 'ov:aria-disabled:opacity-50', 'ov:aria-disabled:cursor-default']) expect(cls.split(/\s+/)).toContain(t)
    }
  })

  it('every control builder declares colour, background, padding and border (spec §6.8 host isolation)', () => {
    // The same rule as tests/xlsx-viewer-visual-review.test.tsx: a host sheet (`.app button { padding: 20px }`) must not reach a kit control.
    const COLOUR = /^ov:text-(text|muted|icon|accent|ring|on-accent|on-destructive|header-text|inherit)$/, BACKGROUND = /^ov:bg-/, PADDING = /^ov:p[xytrbl]?-/, BORDER = /^ov:border(-0)?$/
    const controls = [
      ...(['default', 'outline', 'ghost', 'destructive'] as const).flatMap(v => (['default', 'sm', 'icon'] as const).map(size => buttonCls(v, size))),
      inputCls, selectCls, checkboxCls, menuItemCls, radioCls, tabCls(true), tabCls(false), menuItemTouchCls, inputBaseCls,
    ]
    for (const cls of controls) {
      const tokens = cls.split(/\s+/)
      expect(tokens.some(t => COLOUR.test(t)), `${cls}: colour`).toBe(true)
      expect(tokens.some(t => BACKGROUND.test(t)), `${cls}: background`).toBe(true)
      const inline = tokens.some(t => /^ov:px-/.test(t)) || (tokens.some(t => /^ov:pl-/.test(t)) && tokens.some(t => /^ov:pr-/.test(t)))
      expect(tokens.some(t => /^ov:p-/.test(t)) || (inline && tokens.some(t => /^ov:py-/.test(t))), `${cls}: padding`).toBe(true)
      expect(tokens.some(t => BORDER.test(t)), `${cls}: border`).toBe(true)
      expect(tokens.some(t => PADDING.test(t))).toBe(true)
    }
    // Icon buttons zero all padding so a host padding cannot squeeze the icon.
    expect(buttonCls('ghost', 'icon').split(' ')).toContain('ov:p-0')
  })

  it('every visual value is a token: no hex colour and no px literal in the kit source (restyle Task 5)', () => {
    const source = readFileSync(join(__dirname, '..', KIT), 'utf8')
    expect(source.match(/#[0-9a-f]{3,8}\b/gi) ?? []).toEqual([])
    expect(source.match(/\[\d+px\]/g) ?? []).toEqual([])
    expect(buttonCls('destructive')).toContain('ov:bg-destructive')
    expect(buttonCls('destructive')).toContain('ov:text-on-destructive')
    expect(menuItemCls).toContain('ov:rounded-item')
    expect(menuItemCls).toContain('ov:h-(--ov-control-height)')
    expect(inputCls).toContain('ov:h-(--ov-control-height)')
    for (const size of ['default', 'sm'] as const) expect(buttonCls('outline', size)).toContain('ov:h-(--ov-control-height)')
    expect(buttonCls('ghost', 'icon')).toContain('ov:size-(--ov-control-height)')
    expect(buttonCls()).toContain('ov:font-medium')
    expect(sectionLabelCls).toContain('ov:font-medium')
  })

  it('text inputs and selects take the 3:1 input border; outline buttons and panels keep the soft border (final review, R8)', () => {
    for (const cls of [inputCls, selectCls]) {
      expect(cls.split(' ')).toContain('ov:border-input')
      expect(cls.split(' ')).not.toContain('ov:border-border')
    }
    expect(buttonCls('outline').split(' ')).toContain('ov:border-border')
    expect(panelCls('popover').split(' ')).toContain('ov:border-border')
  })

  it('controlUi keeps only the control lifetime: the old class constants are gone (restyle stage 5)', async () => {
    expect(Object.keys(await import('../src/components/xlsx/controlUi')).sort()).toEqual(['failureText', 'useControlLifetime'])
  })

  it('a disabled primary drops the accent fill instead of only fading it', () => {
    expect(buttonCls('default')).toContain('ov:disabled:bg-hover')
    expect(buttonCls('default')).toContain('ov:disabled:text-muted')
  })

  it('the inset ring is the kit ring drawn 2 px inside the box, for controls whose outer ring would be clipped (restyle stage 5)', () => {
    const cls = insetFocusRing.split(/\s+/)
    expect(cls).toContain('ov:focus-visible:-outline-offset-2')
    expect(cls).not.toContain('ov:focus-visible:outline-offset-2')
    expect(insetFocusRing).toBe(focusRing.replace('ov:focus-visible:outline-offset-2', 'ov:focus-visible:-outline-offset-2'))
  })

  it('on a coarse pointer, quiet buttons and menu rows press to the hover fill (not over a pressed toggle); filled buttons fade (restyle stage 5)', () => {
    for (const cls of [buttonCls('ghost'), buttonCls('outline'), iconButtonCls, menuItemCls, menuItemTouchCls]) {
      expect(cls.split(/\s+/)).toContain('ov:coarse:active:not-aria-pressed:bg-hover')
    }
    for (const cls of [buttonCls('default'), buttonCls('destructive')]) {
      const tokens = cls.split(/\s+/)
      expect(tokens).toContain('ov:coarse:active:opacity-80')
      expect(tokens.filter(token => /^ov:coarse:active:(.*:)?bg-/.test(token))).toEqual([])
    }
    // The press state belongs to each variant, not the shared base.
    expect(buttonCls('default').split(/\s+/)).not.toContain('ov:coarse:active:not-aria-pressed:bg-hover')
  })

  it('the kit is not in the eager graph', () => {
    const synthetic: ModuleMap = {
      'index.js': { modules: ['/repo/src/index.ts'], imports: [], dynamicImports: ['lazy.js'] },
      'lazy.js': { modules: [`/repo/${KIT}`], imports: [], dynamicImports: [] },
    }
    expect([...eagerModules(synthetic)].some(id => id.endsWith(KIT))).toBe(false)
    const eagerKit: ModuleMap = { 'index.js': { modules: [`/repo/${KIT}`], imports: [], dynamicImports: [] } }
    expect([...eagerModules(eagerKit)].some(id => id.endsWith(KIT))).toBe(true)

    const moduleMapFile = join(__dirname, '..', 'dist', '.module-map.json')
    if (existsSync(moduleMapFile)) {
      const map = JSON.parse(readFileSync(moduleMapFile, 'utf8')) as ModuleMap
      expect([...eagerModules(map)].some(id => id.replace(/\\/g, '/').endsWith(KIT))).toBe(false)
    }
  })

  it('the menu primitive is not in the eager graph', () => {
    const synthetic: ModuleMap = {
      'index.js': { modules: ['/repo/src/index.ts'], imports: [], dynamicImports: ['lazy.js'] },
      'lazy.js': { modules: [`/repo/${MENU}`], imports: [], dynamicImports: [] },
    }
    expect([...eagerModules(synthetic)].some(id => id.endsWith(MENU))).toBe(false)
    const eagerMenu: ModuleMap = { 'index.js': { modules: [`/repo/${MENU}`], imports: [], dynamicImports: [] } }
    expect([...eagerModules(eagerMenu)].some(id => id.endsWith(MENU))).toBe(true)

    const moduleMapFile = join(__dirname, '..', 'dist', '.module-map.json')
    if (existsSync(moduleMapFile)) {
      const map = JSON.parse(readFileSync(moduleMapFile, 'utf8')) as ModuleMap
      expect([...eagerModules(map)].some(id => id.replace(/\\/g, '/').endsWith(MENU))).toBe(false)
    }
  })
})

/**
 * One class per CSS property (plan Global Constraints): two unconditional utilities on one element that set the same
 * property are resolved by stylesheet order, not class order. Variant classes (`hover:`, `disabled:`, `coarse:`, …)
 * are allowed over a base value and are skipped here.
 */
const SIDES = { t: ['top'], b: ['bottom'], l: ['left'], r: ['right'], x: ['left', 'right'], y: ['top', 'bottom'], '': ['top', 'right', 'bottom', 'left'] } as const
const FONT_SIZE = /^text-(xs|sm|base|lg|xl|\d?xl|\[\d+(\.\d+)?(px|rem|em)\])$/
const TEXT_ALIGN = /^text-(left|center|right|justify|start|end)$/
const FONT_WEIGHT = /^font-(thin|light|normal|medium|semibold|bold|extrabold|black|\[\d+\])$/
const BORDER_WIDTH = /^border(?:-([trblxy]))?(?:-(\d+|\[.+\]))?$/
/** The CSS properties an unconditional `ov:` utility sets, in the groups the rule is checked for. */
function properties(cls: string): string[] {
  if (!cls.startsWith('ov:')) return []
  const u = cls.slice(3)
  if (u.includes(':')) return [] // a variant over a base value
  if (FONT_SIZE.test(u)) return ['font-size']
  if (TEXT_ALIGN.test(u)) return ['text-align']
  if (/^text-/.test(u)) return ['color']
  if (FONT_WEIGHT.test(u)) return ['font-weight']
  if (/^bg-/.test(u)) return ['background']
  if (/^size-/.test(u)) return ['height', 'width']
  if (/^h-/.test(u)) return ['height']
  if (/^w-/.test(u)) return ['width']
  const pad = /^p([trblxy]?)-/.exec(u)
  if (pad) return SIDES[pad[1] as keyof typeof SIDES].map(side => `padding-${side}`)
  const border = BORDER_WIDTH.exec(u)
  if (border) return SIDES[(border[1] ?? '') as keyof typeof SIDES].map(side => `border-${side}-width`)
  if (/^border-/.test(u)) return ['border-color']
  if (/^rounded/.test(u)) return ['border-radius']
  return []
}
/**
 * The one sanctioned overlap (ruling S5-C3): a tab's underline. The §6.8 host-isolation rule requires a full
 * `ov:border-0` reset on every control, and the tab draws its 2 px underline over it. Only that exact pair, in that
 * order, and only in `tabCls`.
 */
const ALL_SIDES_RESET = 'ov:border-0'
const TAB_UNDERLINE = 'ov:border-b-2'
function duplicateProperties(cls: string, { tabUnderline = false } = {}): string[] {
  const seen = new Map<string, string>(), out: string[] = []
  let underline: string | undefined
  for (const c of new Set(cls.split(/\s+/).filter(Boolean))) {
    const sanctioned = tabUnderline && underline === undefined && c === TAB_UNDERLINE
      && properties(c).every(p => seen.get(p) === ALL_SIDES_RESET)
    if (sanctioned) { underline = c; continue }
    for (const p of properties(c)) {
      const prior = seen.get(p)
      if (prior !== undefined) out.push(`${p}: ${prior} + ${c}`)
      else seen.set(p, c)
    }
  }
  return out
}
/** Every duplicate in a kit module's outputs; a function export needs its argument combinations listed here. */
function kitProblems(kit: Record<string, unknown>, calls: Record<string, () => string[]>): string[] {
  const problems: string[] = []
  for (const [name, value] of Object.entries(kit)) {
    const outputs = typeof value === 'string' ? [value] : typeof value === 'function' ? calls[name]?.() : undefined
    if (outputs === undefined) { problems.push(`${name}: a new kit export needs its argument combinations listed here`); continue }
    for (const [i, cls] of outputs.entries()) for (const d of duplicateProperties(cls, { tabUnderline: name === 'tabCls' })) problems.push(`${name}#${i} ${d}`)
  }
  return problems
}

describe('one class per CSS property in every kit output (restyle stage 5, fix round 1)', () => {
  it('the classifier sees the property groups it checks', () => {
    expect(duplicateProperties('ov:text-base ov:text-sm')).toEqual(['font-size: ov:text-base + ov:text-sm'])
    expect(duplicateProperties('ov:px-2 ov:pr-7')).toEqual(['padding-right: ov:px-2 + ov:pr-7'])
    expect(duplicateProperties('ov:size-9 ov:h-7')).toEqual(['height: ov:size-9 + ov:h-7'])
    expect(duplicateProperties('ov:bg-field ov:bg-hover ov:text-text ov:text-icon')).toEqual(['background: ov:bg-field + ov:bg-hover', 'color: ov:text-text + ov:text-icon'])
    expect(duplicateProperties('ov:text-sm ov:text-text ov:text-left ov:hover:bg-hover ov:bg-surface ov:disabled:text-muted')).toEqual([])
  })

  it('border widths are checked per side; only a tab\'s ov:border-0 then ov:border-b-2 passes (ruling S5-C3, fix rounds 2-3)', () => {
    const tab = { tabUnderline: true }
    expect(duplicateProperties('ov:border-0 ov:border-b-2', tab)).toEqual([])
    // Overlaps that fail even in a tab
    expect(duplicateProperties('ov:border-0 ov:border-2', tab)).toEqual(['border-top-width: ov:border-0 + ov:border-2', 'border-right-width: ov:border-0 + ov:border-2', 'border-bottom-width: ov:border-0 + ov:border-2', 'border-left-width: ov:border-0 + ov:border-2'])
    expect(duplicateProperties('ov:border-t-0 ov:border-t-2', tab)).toEqual(['border-top-width: ov:border-t-0 + ov:border-t-2'])
    expect(duplicateProperties('ov:border-b-2 ov:border-b-0', tab)).toEqual(['border-bottom-width: ov:border-b-2 + ov:border-b-0'])
    expect(duplicateProperties('ov:border-b-2 ov:border-0', tab)).toHaveLength(1)
    expect(duplicateProperties('ov:border-0 ov:border-b-2 ov:border-t-2', tab)).toEqual(['border-top-width: ov:border-0 + ov:border-t-2'])
    expect(duplicateProperties('ov:border-0 ov:border-x-2', tab)).toHaveLength(2)
    // The same pair outside a tab fails
    expect(duplicateProperties('ov:border-0 ov:border-b-2')).toEqual(['border-bottom-width: ov:border-0 + ov:border-b-2'])
    expect(kitProblems({ alertCls: 'ov:border-0 ov:border-b-2', tabCls: () => 'ov:border-0 ov:border-b-2' }, { tabCls: () => ['ov:border-0 ov:border-b-2'] }))
      .toEqual(['alertCls#0 border-bottom-width: ov:border-0 + ov:border-b-2'])
    expect(kitProblems({ unlisted: () => '' }, {})).toEqual(['unlisted: a new kit export needs its argument combinations listed here'])
    // Only the exact underline is sanctioned in a tab: another side or another width fails (fix round 3)
    expect(kitProblems({ tabCls: () => '' }, { tabCls: () => ['ov:border-0 ov:border-t-2', 'ov:border-0 ov:border-b-4'] }))
      .toEqual(['tabCls#0 border-top-width: ov:border-0 + ov:border-t-2', 'tabCls#1 border-bottom-width: ov:border-0 + ov:border-b-4'])
  })

  it('every builder, variant and size emits at most one class per property', async () => {
    const kit = await import('../src/components/ui/kit')
    const variants = ['default', 'outline', 'ghost', 'destructive'] as const, sizes = ['default', 'sm', 'icon'] as const
    const calls: Record<string, () => string[]> = {
      buttonCls: () => variants.flatMap(v => sizes.map(s => kit.buttonCls(v, s))),
      panelCls: () => (['popover', 'sheet'] as const).map(kind => kit.panelCls(kind)),
      tabCls: () => [true, false].map(active => kit.tabCls(active)),
    }
    expect(kitProblems(kit, calls)).toEqual([])
  })
})

it('no ov: class is glued to a template interpolation, which Tailwind cannot extract (fix round 1)', async () => {
  const { readdirSync, statSync } = await import('node:fs')
  const files: string[] = []
  const walk = (dir: string) => { for (const name of readdirSync(dir)) { const path = join(dir, name); if (statSync(path).isDirectory()) walk(path); else if (/\.(ts|tsx)$/.test(name)) files.push(path) } }
  walk(join(__dirname, '..', 'src'))
  const glued = files.flatMap(file => [...readFileSync(file, 'utf8').matchAll(/ov:[\w:./()[\]-]+\$\{/g)].map(m => `${file}: ${m[0]}`))
  expect(glued).toEqual([])
})
