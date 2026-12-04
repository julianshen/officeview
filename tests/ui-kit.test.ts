import { describe, it, expect } from 'vitest'
import { existsSync, readFileSync } from 'node:fs'
import { join } from 'node:path'
import { eagerModules, type ModuleMap } from './helpers/eager-graph'
import {
  alertCls, buttonCls, checkboxCls, dialogBackdropCls, dialogFooterCls, dialogPanelCls, dialogTitleCls, errorAlertCls, focusRing, footnoteCls, iconButtonCls, inputBaseCls, inputCls, insetFocusRing,
  menuItemCls, menuItemTouchCls, panelCls, radioCls, sectionLabelCls, selectCls, separatorCls, sheetScrimCls, tabCls,
} from '../src/components/ui/kit'
import { CONTROL_BTN_CLS, CONTROL_CLS, CONTROL_PRIMARY_BTN_CLS, SELECT_CLS } from '../src/components/xlsx/controlUi'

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

  it('the icon-tone ghost icon button draws its glyph in the icon colour, keeping the ghost icon button\'s other classes', () => {
    const cls = iconButtonCls.split(/\s+/)
    expect(cls).toContain('ov:text-icon')
    expect(cls).not.toContain('ov:text-text')
    const ghost = buttonCls('ghost', 'icon').split(/\s+/)
    expect(new Set(cls)).toEqual(new Set(ghost.map(c => c === 'ov:text-text' ? 'ov:text-icon' : c)))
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
    expect(checkboxCls).toContain('ov:accent-accent')
    expect(checkboxCls).toContain('ov:focus-visible:outline-ring')
    expect(checkboxCls).toContain('ov:disabled:opacity-50')
    expect(checkboxCls).toContain('ov:disabled:cursor-default')
    expect(checkboxCls).not.toContain('--ov-control-height')
    expect(checkboxCls).not.toContain('ov:coarse:min-h-11')
  })

  it('the radio is a 16 px native control like the checkbox: accent colour, focus ring, disabled styles, no 30 px box (restyle stage 3)', () => {
    for (const cls of ['ov:size-4', 'ov:accent-accent', 'ov:focus-visible:outline-ring', 'ov:disabled:opacity-50', 'ov:disabled:cursor-default']) expect(radioCls).toContain(cls)
    expect(radioCls).not.toContain('--ov-control-height')
    expect(radioCls).not.toContain('ov:coarse:min-h-11')
  })

  it('the dialog shell: a scrim backdrop above the viewer chrome, a popover panel, a title and a sticky footer (restyle stage 3)', () => {
    const backdrop = dialogBackdropCls.split(' ')
    for (const cls of ['ov:fixed', 'ov:inset-0', 'ov:bg-scrim', 'ov:flex', 'ov:items-center', 'ov:justify-center', 'ov:z-20']) expect(backdrop).toContain(cls)
    for (const cls of ['ov:rounded-panel', 'ov:border-border', 'ov:shadow-popover', 'ov:bg-surface', 'ov:p-4', 'ov:max-h-[85dvh]', 'ov:overflow-y-auto']) expect(dialogPanelCls.split(' ')).toContain(cls)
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
    expect(active).toContain('ov:border-accent')
    expect(active).toContain('ov:text-text')
    expect(idle).not.toContain('ov:border-accent')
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
    expect(selectCls).toContain(inputCls)
    expect(selectCls).toContain('ov:pr-7')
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
    expect(errorAlertCls).toBe(alertCls.replace('ov:text-text', 'ov:text-error'))
    expect(errorAlertCls.split(/\s+/)).toContain('ov:text-error')
    expect(errorAlertCls.split(/\s+/)).not.toContain('ov:text-text')
    for (const cls of [menuItemCls, menuItemTouchCls]) {
      for (const t of ['ov:aria-disabled:text-muted', 'ov:aria-disabled:opacity-50', 'ov:aria-disabled:cursor-default']) expect(cls.split(/\s+/)).toContain(t)
    }
  })

  it('every control builder declares colour, background, padding and border (spec §6.8 host isolation)', () => {
    // The same rule as tests/xlsx-viewer-visual-review.test.tsx: a host sheet (`.app button { padding: 20px }`) must not reach a kit control.
    const COLOUR = /^ov:text-(text|muted|icon|accent|on-accent|on-destructive|header-text|inherit)$/, BACKGROUND = /^ov:bg-/, PADDING = /^ov:p[xytrbl]?-/, BORDER = /^ov:border(-0)?$/
    const controls = [
      ...(['default', 'outline', 'ghost', 'destructive'] as const).flatMap(v => (['default', 'sm', 'icon'] as const).map(size => buttonCls(v, size))),
      inputCls, selectCls, checkboxCls, menuItemCls, radioCls, tabCls(true), tabCls(false), menuItemTouchCls, inputBaseCls,
    ]
    for (const cls of controls) {
      const tokens = cls.split(/\s+/)
      expect(tokens.some(t => COLOUR.test(t)), `${cls}: colour`).toBe(true)
      expect(tokens.some(t => BACKGROUND.test(t)), `${cls}: background`).toBe(true)
      expect(tokens.some(t => /^ov:p-/.test(t)) || (tokens.some(t => /^ov:px-/.test(t)) && tokens.some(t => /^ov:py-/.test(t))), `${cls}: padding`).toBe(true)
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

  it('text inputs and selects outside the kit take the input border too; their buttons keep the soft border (Task 5 review, fix round 1)', () => {
    for (const cls of [CONTROL_CLS, SELECT_CLS]) {
      expect(cls.split(' ')).toContain('ov:border-input')
      expect(cls.split(' ')).not.toContain('ov:border-border')
    }
    for (const cls of [CONTROL_BTN_CLS, CONTROL_PRIMARY_BTN_CLS]) expect(cls.split(' ')).toContain('ov:border-border')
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
