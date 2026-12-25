export type ButtonVariant = 'default' | 'outline' | 'ghost' | 'destructive'
export type ButtonSize = 'default' | 'sm' | 'icon'

export const focusRing = 'ov:focus-visible:outline-2 ov:focus-visible:outline-solid ov:focus-visible:outline-offset-2 ov:focus-visible:outline-ring'

/** The kit ring drawn 2 px inside the box, for a control whose container clips an outer ring. */
export const insetFocusRing = focusRing.replace('ov:focus-visible:outline-offset-2', 'ov:focus-visible:-outline-offset-2')

/**
 * Touch press feedback (the theme root turns the native tap flash off). A quiet control presses to the hover fill,
 * except a pressed toggle, whose `aria-pressed` fill stays under its text; a filled control fades instead, since the
 * hover fill under its light text would be illegible.
 */
const pressQuiet = 'ov:coarse:active:not-aria-pressed:bg-hover'
const pressFilled = 'ov:coarse:active:opacity-80'

const disabled = 'ov:disabled:opacity-50 ov:disabled:cursor-default'
const coarseTarget = 'ov:coarse:min-h-11 ov:coarse:min-w-11'
/** No font size: each builder's size piece sets exactly one (one class per CSS property). */
const control = `ov:rounded-control ${disabled} ${coarseTarget} ${focusRing}`

const buttonBase = `ov:inline-flex ov:items-center ov:justify-center ov:gap-2 ov:font-medium ov:whitespace-nowrap ov:cursor-pointer ov:transition-colors ov:duration-150 ov:ease-out ov:motion-reduce:transition-none ${control}`

const buttonVariants: Record<ButtonVariant, string> = {
  default: `ov:border-0 ov:bg-accent ov:text-on-accent ov:enabled:hover:bg-accent-hover ov:disabled:bg-hover ov:disabled:text-muted ${pressFilled}`,
  outline: `ov:border ov:border-border ov:bg-field ov:text-text ov:hover:bg-hover ov:shadow-rest ${pressQuiet}`,
  ghost: `ov:border-0 ov:bg-transparent ov:text-text ov:hover:bg-hover ${pressQuiet}`,
  destructive: `ov:border-0 ov:bg-destructive ov:text-on-destructive ov:hover:opacity-90 ${pressFilled}`,
}

const buttonSizes: Record<ButtonSize, string> = {
  default: 'ov:h-(--ov-control-height) ov:px-3 ov:py-0 ov:text-base',
  sm: 'ov:h-(--ov-control-height) ov:px-2 ov:py-0 ov:text-sm',
  icon: 'ov:size-(--ov-control-height) ov:p-0 ov:text-base',
}

export function buttonCls(variant: ButtonVariant = 'outline', size: ButtonSize = 'default'): string {
  return `${buttonBase} ${buttonVariants[variant]} ${buttonSizes[size]}`
}

/**
 * A ghost icon button whose glyph takes the icon colour (`ov:text-icon` in place of the ghost's `ov:text-text`). Disabled,
 * its glyph turns muted like a disabled primary's label, and it takes no hover fill.
 */
export const iconButtonCls = `${buttonBase} ov:border-0 ov:bg-transparent ov:text-icon ov:enabled:hover:bg-hover ov:disabled:text-muted ${pressQuiet} ${buttonSizes.icon}`

/** A text input without a width, for a caller that sets its own (`inputCls` is this at full width). */
export const inputBaseCls = `ov:h-(--ov-control-height) ov:border ov:border-input ov:bg-field ov:text-text ov:text-base ov:px-2 ov:py-0 ov:placeholder:text-muted ${control}`

export const inputCls = `${inputBaseCls} ov:w-full`

/** The input with room on the right for the drawn chevron: its horizontal padding split into left and right. */
export const selectCls = `${inputCls.replace('ov:px-2', 'ov:pl-2 ov:pr-7')} ov:select-chevron`

/** A 16 px native check or radio; its 30 px (coarse 44 px) target is the wrapping row label (`menuItemCls`). */
const nativeChoice = `ov:size-4 ov:shrink-0 ov:p-0 ov:border-0 ov:bg-transparent ov:text-ring ov:accent-ring ov:cursor-pointer ${disabled} ${focusRing}`

export const checkboxCls = nativeChoice

export const radioCls = nativeChoice

/** A menu row; an `aria-disabled` row (one kept in the arrow order) looks like a `disabled` one. */
const menuItemBase = `ov:flex ov:w-full ov:items-center ov:gap-2 ov:h-(--ov-control-height) ov:px-2 ov:py-0 ov:border-0 ov:bg-transparent ov:rounded-item ov:text-base ov:text-text ov:text-left ov:cursor-pointer ov:hover:bg-hover ov:focus-visible:bg-hover ${pressQuiet} ov:disabled:text-muted ${disabled} ov:aria-disabled:text-muted ov:aria-disabled:opacity-50 ov:aria-disabled:cursor-default ${focusRing}`

export const menuItemCls = `${menuItemBase} ${coarseTarget}`

/** A menu row 44 px tall on any pointer, for menus opened from the compact toolbar (compact is decided by width, not pointer). */
export const menuItemTouchCls = `${menuItemBase} ov:min-h-11`

const popoverSurface = 'ov:rounded-panel ov:border ov:border-border ov:shadow-popover ov:bg-surface ov:text-text'

/**
 * An inspector: a floating 344 px card for a contextual tool (Find results, a column filter, the pivot field list),
 * never wider than its viewer, with the accent rule along its top.
 */
export const inspectorCls = `${popoverSurface} ov:accent-rule ov:box-border ov:w-[min(344px,calc(100%-24px))] ov:px-4 ov:pb-4 ov:pt-5.25`

/**
 * A scroller's bottom padding, for its sticky `dialogFooterCls` footer to bleed through: the footer reaches the
 * scroller's bottom edge, so no content shows below it. Each value equals its panel's padding utility (p-1.5, p-4).
 */
const SHEET_FOOTER_BLEED = 'ov:[--ov-footer-bleed:6px]'
const DIALOG_FOOTER_BLEED = 'ov:[--ov-footer-bleed:16px]'

/** A popover that is an inspector (the column filter): the popover panel with the accent rule above its padding. */
export const inspectorPanelCls = `${popoverSurface} ov:accent-rule ov:px-1.5 ov:pb-1.5 ov:pt-2.75`

export const panelCls = (kind: 'popover' | 'sheet'): string => kind === 'popover'
  ? `${popoverSurface} ov:p-1.5`
  : `ov:rounded-t-sheet ov:border-t ov:border-border ov:shadow-popover ov:bg-surface ov:text-text ov:p-1.5 ${SHEET_FOOTER_BLEED}`

/** The modal backdrop: covers the page with the scrim, above the viewer chrome, and centres its panel. */
export const dialogBackdropCls = 'ov:fixed ov:inset-0 ov:z-20 ov:flex ov:items-center ov:justify-center ov:bg-scrim'

/**
 * A phone sheet's scrim: covers the page under the sheet (z 4), inside the grid popup's stacking context. It is the
 * sheet's previous sibling; a tap on it cancels the sheet.
 */
export const sheetScrimCls = 'ov:fixed ov:inset-0 ov:z-3 ov:bg-scrim'

/** A modal dialog's panel: the popover surface with dialog padding, scrolling within 85% of the viewport. */
export const dialogPanelCls = `${popoverSurface} ov:accent-rule ov:px-4 ov:pb-4 ov:pt-5.25 ${DIALOG_FOOTER_BLEED} ov:box-border ov:w-[min(480px,calc(100vw-16px))] ov:max-h-[85dvh] ov:overflow-y-auto`

export const dialogTitleCls = 'ov:m-0 ov:text-base ov:font-semibold ov:text-text'

/**
 * The actions row: stays at the bottom of a scrolling panel, actions on the right (Cancel, then the primary). It
 * covers its scroller's bottom padding (`--ov-footer-bleed`, set by the sheet and dialog panels) with a negative
 * margin and inset, so it meets the scroller's bottom edge and content never shows beneath it.
 */
export const dialogFooterCls = 'ov:sticky ov:bottom-[calc(-1*var(--ov-footer-bleed,0px))] ov:mb-[calc(-1*var(--ov-footer-bleed,0px))] ov:flex ov:justify-end ov:gap-2 ov:border-t ov:border-border ov:bg-surface ov:pt-3 ov:pb-[calc(var(--ov-footer-bleed,0px)+env(safe-area-inset-bottom,0px))]'

const tabBase = `ov:inline-flex ov:items-center ov:justify-center ov:h-(--ov-control-height) ov:px-3 ov:py-0 ov:text-sm ov:font-medium ov:whitespace-nowrap ov:bg-transparent ov:border-0 ov:border-b-2 ov:rounded-none ov:cursor-pointer ov:transition-colors ov:duration-150 ov:ease-out ov:motion-reduce:transition-none ${disabled} ${coarseTarget} ${focusRing}`

/** A ghost tab; the active one is underlined in the accent colour. */
export function tabCls(active: boolean): string {
  return active ? `${tabBase} ov:border-ring ov:text-text` : `${tabBase} ov:border-transparent ov:text-muted ov:hover:text-text`
}

export const separatorCls = 'ov:h-px ov:bg-border ov:my-1.5 ov:-mx-1.5'

export const sectionLabelCls = 'ov:text-xs ov:font-medium ov:text-muted ov:px-2 ov:pt-1.5 ov:pb-1'

export const footnoteCls = 'ov:text-sm ov:text-muted'

export const alertCls = 'ov:text-sm ov:text-text ov:rounded-control ov:border ov:border-border ov:accent-bar ov:pl-3.25 ov:pr-2 ov:py-1.5'

/** The alert in the error colour. */
export const errorAlertCls = alertCls.replace('ov:text-text', 'ov:text-error').replace('ov:accent-bar', 'ov:error-bar')

/** A toast: a short confirmation on the slate (the print notice). */
export const toastCls = 'ov:text-sm ov:text-on-dock ov:rounded-control ov:border-0 ov:bg-dock ov:shadow-popover ov:pl-3 ov:pr-1 ov:py-1'

/** An indeterminate progress track, under the text of a `role="progressbar"`. */
export const progressTrackCls = 'ov:block ov:h-0.5 ov:mt-1.5 ov:rounded-full ov:progress-scan'
