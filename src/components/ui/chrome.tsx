/**
 * Precision Paper chrome pieces shared by the viewers (§3): the identity
 * bar's mark, extension tag and View only chip, the command dock's surface
 * and controls, and the pill surface of the status and zoom readouts.
 * Lazy-only, like the rest of the kit.
 */
import { useContext, type ReactElement } from 'react'
import { controls } from '../../i18n/en/controls'
import { TextContext, useText } from '../../i18n/react'
import { buttonCls, iconButtonCls } from './kit'

/** The identity bar: one row on the chrome colour, ruled off from the desk below. */
export const IDENTITY_BAR = 'ov:flex ov:items-center ov:shrink-0 ov:min-w-0 ov:py-0 ov:bg-chrome ov:text-text ov:border-b ov:border-border ov:text-base'

/** The officeview mark: two overlapping lens rings, the second in the accent. Decorative. */
export function Mark(): ReactElement {
  return (
    <svg data-officeview-ui="mark" aria-hidden="true" width="30" height="20" viewBox="0 0 30 20" fill="none" strokeWidth="2.5" className="ov:shrink-0">
      <circle cx="10" cy="10" r="8" className="ov:stroke-text" />
      <circle cx="20" cy="10" r="8" className="ov:stroke-ring" />
    </svg>
  )
}

export type DocumentKind = 'document' | 'slides' | 'sheet-pages' | 'sheet'

const KIND_TAG = { document: 'controls.kindDocument', slides: 'controls.kindSlides', 'sheet-pages': 'controls.kindSheet', sheet: 'controls.kindSheet' } as const satisfies Record<DocumentKind, keyof typeof controls>

/** `.docx` from `Report.docx`; a name without an extension gives nothing. */
export function extensionOf(name: string | undefined): string | null {
  const m = name ? /\.([A-Za-z0-9]{1,5})$/.exec(name.trim()) : null
  return m ? `.${m[1].toLowerCase()}` : null
}

/**
 * The only format identity the chrome shows: the file name's own extension,
 * or the document kind when the name has none. No app colours or letter tiles.
 */
export function ExtensionTag({ name, kind }: { name?: string; kind: DocumentKind }): ReactElement {
  const t = useText(controls), tag = useContext(TextContext)?.tag, extension = extensionOf(name)
  return (
    <span data-testid="officeview-extension" lang={extension ? undefined : tag} className="ov:shrink-0 ov:rounded-item ov:border ov:border-border ov:bg-surface ov:px-1.5 ov:py-0.5 ov:text-xs ov:text-muted ov:font-(family-name:--ov-font-mono) ov:whitespace-nowrap ov:select-none">
      {extension ?? t(KIND_TAG[kind])}
    </span>
  )
}

/** The viewer is read-only, and says so. */
export function ViewOnly(): ReactElement {
  const t = useText(controls), tag = useContext(TextContext)?.tag
  return (
    <span data-testid="officeview-view-only" lang={tag} title={t('controls.viewOnlyWhy')} className="ov:shrink-0 ov:inline-flex ov:items-center ov:gap-1.5 ov:rounded-item ov:bg-accent-pale ov:px-2 ov:py-0.5 ov:text-xs ov:font-medium ov:text-text ov:whitespace-nowrap ov:select-none">
      <span aria-hidden="true" className="ov:size-1.5 ov:rounded-full ov:bg-ring" />
      {t('controls.viewOnly')}
    </span>
  )
}

/** The command dock: a slate slab floating over the desk band. Its position is the caller's. */
export const DOCK = 'ov:absolute ov:z-5 ov:flex ov:items-center ov:h-12 ov:box-border ov:rounded-panel ov:bg-dock ov:text-on-dock ov:shadow-popover'

export const DOCK_DIVIDER = 'ov:w-px ov:h-5 ov:mx-1 ov:shrink-0 ov:bg-dock-hover'

/** The kit classes re-toned for the dock: white glyphs and ring, the dock's own hover fill. */
const onDock = (cls: string): string => cls
  .replace('ov:text-icon', 'ov:text-on-dock')
  .replace('ov:text-text', 'ov:text-on-dock')
  .replace('ov:enabled:hover:bg-hover', 'ov:enabled:hover:bg-dock-hover')
  .replace('ov:hover:bg-hover', 'ov:hover:bg-dock-hover')
  .replace('ov:disabled:text-muted', 'ov:disabled:text-on-dock')
  .replace('ov:coarse:active:not-aria-pressed:bg-hover', 'ov:coarse:active:not-aria-pressed:bg-dock-hover')
  .replace('ov:focus-visible:outline-ring', 'ov:focus-visible:outline-on-dock')

/** A ghost icon button on the dock; a pressed toggle takes the dock's hover fill. */
export const dockButton = `${onDock(iconButtonCls)} ov:aria-pressed:bg-dock-hover ov:aria-expanded:bg-dock-hover`

/** A small ghost text button on the dock (the compact zoom readout). */
export const dockReadout = onDock(buttonCls('ghost', 'sm'))

/** The pill surface of the status and zoom readouts: a small card on the desk. */
export const PILL = 'ov:flex ov:items-center ov:h-10 ov:box-border ov:rounded-control ov:border ov:border-border ov:bg-surface ov:text-text ov:shadow-rest'
