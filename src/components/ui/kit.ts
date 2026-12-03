export type ButtonVariant = 'default' | 'outline' | 'ghost' | 'destructive'
export type ButtonSize = 'default' | 'sm' | 'icon'

export const focusRing = 'ov:focus-visible:outline-2 ov:focus-visible:outline-solid ov:focus-visible:outline-offset-2 ov:focus-visible:outline-ring'

const disabled = 'ov:disabled:opacity-50 ov:disabled:cursor-default'
const coarseTarget = 'ov:coarse:min-h-11 ov:coarse:min-w-11'
const control = `ov:rounded-control ov:text-base ${disabled} ${coarseTarget} ${focusRing}`

const buttonBase = `ov:inline-flex ov:items-center ov:justify-center ov:gap-2 ov:font-medium ov:whitespace-nowrap ov:cursor-pointer ov:transition-colors ov:duration-150 ov:ease-out ov:motion-reduce:transition-none ${control}`

const buttonVariants: Record<ButtonVariant, string> = {
  default: 'ov:border-0 ov:bg-accent ov:text-on-accent ov:hover:opacity-90 ov:disabled:bg-hover ov:disabled:text-muted',
  outline: 'ov:border ov:border-border ov:bg-field ov:text-text ov:hover:bg-hover ov:shadow-rest',
  ghost: 'ov:border-0 ov:bg-transparent ov:text-text ov:hover:bg-hover',
  destructive: 'ov:border-0 ov:bg-destructive ov:text-on-destructive ov:hover:opacity-90',
}

const buttonSizes: Record<ButtonSize, string> = {
  default: 'ov:h-(--ov-control-height) ov:px-3 ov:py-0',
  sm: 'ov:h-(--ov-control-height) ov:px-2 ov:py-0 ov:text-sm',
  icon: 'ov:size-(--ov-control-height) ov:p-0',
}

export function buttonCls(variant: ButtonVariant = 'outline', size: ButtonSize = 'default'): string {
  return `${buttonBase} ${buttonVariants[variant]} ${buttonSizes[size]}`
}

/** A ghost icon button whose glyph takes the icon colour (`ov:text-icon` in place of the ghost's `ov:text-text`). */
export const iconButtonCls = `${buttonBase} ov:border-0 ov:bg-transparent ov:text-icon ov:hover:bg-hover ${buttonSizes.icon}`

export const inputCls = `ov:h-(--ov-control-height) ov:w-full ov:border ov:border-input ov:bg-field ov:text-text ov:px-2 ov:py-0 ov:placeholder:text-muted ${control}`

export const selectCls = `${inputCls} ov:pr-7 ov:select-chevron`

export const checkboxCls = `ov:size-4 ov:shrink-0 ov:p-0 ov:border-0 ov:bg-transparent ov:text-accent ov:accent-accent ov:cursor-pointer ${disabled} ${focusRing}`

export const menuItemCls = `ov:flex ov:w-full ov:items-center ov:gap-2 ov:h-(--ov-control-height) ov:px-2 ov:py-0 ov:border-0 ov:bg-transparent ov:rounded-item ov:text-base ov:text-text ov:text-left ov:cursor-pointer ov:hover:bg-hover ov:focus-visible:bg-hover ov:disabled:text-muted ${disabled} ${coarseTarget} ${focusRing}`

export const panelCls = (kind: 'popover' | 'sheet'): string => kind === 'popover'
  ? 'ov:rounded-panel ov:border ov:border-border ov:shadow-popover ov:bg-surface ov:text-text ov:p-1.5'
  : 'ov:rounded-t-sheet ov:border-t ov:border-border ov:shadow-popover ov:bg-surface ov:text-text ov:p-1.5'

export const separatorCls = 'ov:h-px ov:bg-border ov:my-1.5 ov:-mx-1.5'

export const sectionLabelCls = 'ov:text-xs ov:font-medium ov:text-muted ov:px-2 ov:pt-1.5 ov:pb-1'

export const footnoteCls = 'ov:text-sm ov:text-muted'

export const alertCls = 'ov:text-sm ov:text-text ov:rounded-control ov:border ov:border-border ov:px-2 ov:py-1.5'
