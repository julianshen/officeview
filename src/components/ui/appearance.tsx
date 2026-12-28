/**
 * The Appearance popover (Precision Paper §5 `ov-theme-switcher`, §10): the
 * identity bar's palette button opens an inspector card with a mode segmented
 * control (Light / Dark / System) and the accent cards (seven built in, plus
 * Custom with a colour field). The choice is saved with setAppearance
 * (localStorage `officeview:appearance`) and every viewer on the page follows.
 *
 * A part the host fixed with a prop is not offered; with both fixed there is
 * no button. Changing either sets attributes and custom properties on the
 * theme root only: nothing is laid out again and no page is repainted.
 */
import { useContext, useEffect, useId, useRef, useState, type KeyboardEvent, type ReactElement } from 'react'
import { Palette } from 'lucide-react'
import { controls } from '../../i18n/en/controls'
import { TextContext, useText } from '../../i18n/react'
import { Icon } from '../Icon'
import { ACCENT_KEYS, guardAccent, setAppearance, type Accent, type Appearance, type ThemeMode } from '../theme'
import { ACCENTS } from '../../styles/tokens'
import { focusRing, iconButtonCls, inputCls, inspectorCls, sectionLabelCls } from './kit'

const MODES: readonly ThemeMode[] = ['light', 'dark', 'system']
const MODE_NAME = { light: 'controls.light', dark: 'controls.dark', system: 'controls.system' } as const satisfies Record<ThemeMode, keyof typeof controls>
const ACCENT_NAME = {
  red: 'controls.accentRed', blue: 'controls.accentBlue', silver: 'controls.accentSilver', forest: 'controls.accentForest',
  amber: 'controls.accentAmber', violet: 'controls.accentViolet', teal: 'controls.accentTeal', custom: 'controls.custom',
} as const satisfies Record<Accent, keyof typeof controls>
/** A custom accent before the reader picks one. */
const CUSTOM_DEFAULT = '#7a3e9d'

/** The segmented control: a quiet tray whose checked segment is a raised card. */
export const segmentedCls = 'ov:flex ov:gap-0.5 ov:p-0.5 ov:rounded-control ov:bg-hover'
export const segmentCls = `ov:grow ov:basis-0 ov:h-(--ov-control-height) ov:px-2 ov:py-0 ov:border-0 ov:rounded-item ov:bg-transparent ov:text-sm ov:font-medium ov:text-muted ov:cursor-pointer ov:aria-checked:bg-surface ov:aria-checked:text-text ov:aria-checked:shadow-rest ov:coarse:min-h-11 ${focusRing}`
const CARD = `ov:flex ov:items-center ov:gap-2 ov:min-w-0 ov:h-(--ov-control-height) ov:px-2 ov:py-0 ov:border ov:border-border ov:rounded-control ov:bg-surface ov:text-sm ov:text-text ov:text-left ov:cursor-pointer ov:hover:bg-hover ov:aria-checked:border-ring ov:aria-checked:bg-accent-pale ov:aria-checked:font-medium ov:coarse:min-h-11 ${focusRing}`

/** Arrow keys move a radio group's choice, as native radios do; Home and End go to its ends. */
function radioKeys<T>(event: KeyboardEvent, all: readonly T[], value: T, pick: (v: T) => void): void {
  const step = event.key === 'ArrowRight' || event.key === 'ArrowDown' ? 1 : event.key === 'ArrowLeft' || event.key === 'ArrowUp' ? -1 : 0
  const next = step ? all[(all.indexOf(value) + step + all.length) % all.length] : event.key === 'Home' ? all[0] : event.key === 'End' ? all[all.length - 1] : undefined
  if (next === undefined) return
  event.preventDefault()
  pick(next)
  const group = event.currentTarget
  queueMicrotask(() => group.querySelector<HTMLElement>('[aria-checked=true]')?.focus())
}

/** `touch`: a compact pane, where the button is a 44 px target whatever the pointer. */
export function AppearanceMenu({ look, touch = false }: { look: Appearance; touch?: boolean }): ReactElement | null {
  const t = useText(controls), tag = useContext(TextContext)?.tag
  const [open, setOpen] = useState(false)
  const root = useRef<HTMLDivElement | null>(null)
  const button = useRef<HTMLButtonElement | null>(null)
  const id = useId()
  const close = (refocus: boolean) => { setOpen(false); if (refocus) button.current?.focus() }

  // A press outside closes it; focus stays where the press put it.
  useEffect(() => {
    if (!open) return
    const outside = (e: PointerEvent) => { if (!root.current?.contains(e.target as Node)) setOpen(false) }
    document.addEventListener('pointerdown', outside, true)
    return () => document.removeEventListener('pointerdown', outside, true)
  }, [open])
  // Focus moves into the card: its checked mode, else its checked accent.
  useEffect(() => { if (open) root.current?.querySelector<HTMLElement>('[role=dialog] [aria-checked=true]')?.focus() }, [open])

  if (look.locked.mode && look.locked.accent) return null
  const custom = look.customAccent ?? CUSTOM_DEFAULT
  const guard = look.accent === 'custom' ? guardAccent(custom) : null
  const color = guard?.accent.toUpperCase() ?? '', darkened = t('controls.darkened', { color }), at = darkened.indexOf(color)
  const pickAccent = (accent: Accent) => setAppearance(accent === 'custom' ? { accent, customAccent: custom } : { accent })

  return (
    <div ref={root} lang={tag} data-officeview-ui="appearance" className="ov:relative ov:shrink-0"
      onKeyDown={(e) => { if (e.key === 'Escape' && open) { e.preventDefault(); e.stopPropagation(); close(true) } }}>
      <button ref={button} type="button" data-ov-control="appearance" aria-label={t('controls.appearance')} title={t('controls.appearance')} aria-haspopup="dialog" aria-expanded={open} aria-controls={open ? id : undefined}
        onClick={() => setOpen(!open)} className={`${iconButtonCls}${touch ? ' ov:min-h-11 ov:min-w-11' : ''} ov:shrink-0`}><Icon icon={Palette} name="palette" /></button>
      {open && (
        <div id={id} role="dialog" aria-label={t('controls.appearance')} data-officeview-chrome=""
          className={`${inspectorCls.replace('ov:w-[min(344px,calc(100%-24px))]', 'ov:w-[min(344px,calc(100vw-24px))]')} ov:absolute ov:right-0 ov:top-full ov:mt-2 ov:z-20 ov:flex ov:flex-col ov:gap-2`}>
          {!look.locked.mode && <>
            <div id={`${id}-mode`} className={sectionLabelCls.replace('ov:px-2', 'ov:px-0')}>{t('controls.mode')}</div>
            <div role="radiogroup" aria-labelledby={`${id}-mode`} className={segmentedCls} onKeyDown={(e) => radioKeys(e, MODES, look.theme, (mode) => setAppearance({ mode }))}>
              {MODES.map((mode) => (
                <button key={mode} type="button" role="radio" aria-checked={look.theme === mode} tabIndex={look.theme === mode ? 0 : -1} onClick={() => setAppearance({ mode })} className={segmentCls}>{t(MODE_NAME[mode])}</button>
              ))}
            </div>
          </>}
          {!look.locked.accent && <>
            <div id={`${id}-accent`} className={sectionLabelCls.replace('ov:px-2', 'ov:px-0')}>{t('controls.accent')}</div>
            <div role="radiogroup" aria-labelledby={`${id}-accent`} className="ov:grid ov:grid-cols-2 ov:gap-1.5" onKeyDown={(e) => radioKeys(e, ACCENT_KEYS, look.accent, pickAccent)}>
              {ACCENT_KEYS.map((key) => (
                <button key={key} type="button" role="radio" aria-checked={look.accent === key} tabIndex={look.accent === key ? 0 : -1} data-accent={key} onClick={() => pickAccent(key)} className={CARD}>
                  <span aria-hidden="true" className="ov:size-4 ov:shrink-0 ov:rounded-item ov:border ov:border-border" style={{ background: key === 'custom' ? guardAccent(custom)?.accent : ACCENTS[key].accent }} />
                  <span className="ov:min-w-0 ov:truncate">{t(ACCENT_NAME[key])}</span>
                </button>
              ))}
            </div>
            {look.accent === 'custom' && (
              <label className="ov:flex ov:items-center ov:gap-2 ov:text-sm ov:text-text">
                <span className="ov:shrink-0">{t('controls.customColor')}</span>
                <input type="color" aria-label={t('controls.customAccentColor')} value={custom} onChange={(e) => setAppearance({ accent: 'custom', customAccent: e.target.value })}
                  className={`${inputCls.replace('ov:px-2', 'ov:px-1').replace('ov:w-full', 'ov:w-14')} ov:cursor-pointer`} />
                <code className="ov:font-(family-name:--ov-font-mono) ov:text-xs ov:text-muted">{custom.toUpperCase()}</code>
              </label>
            )}
            {guard?.adjusted && (
              <p role="status" data-testid="officeview-accent-adjusted" className="ov:m-0 ov:text-sm ov:text-muted">
                {at < 0 ? darkened : <>{darkened.slice(0, at)}<code className="ov:font-(family-name:--ov-font-mono) ov:text-xs">{color}</code>{darkened.slice(at + color.length)}</>}
              </p>
            )}
          </>}
        </div>
      )}
    </div>
  )
}
