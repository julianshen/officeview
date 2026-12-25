/**
 * The viewer's menu primitive (restyle stage 2): a trigger button that opens a
 * `role="menu"` popover, with the arrow-key contract of spec §6.5. Lazy-only,
 * like the kit and every Lucide icon: never import this from eager code.
 */
import {
  createContext, useCallback, useContext, useEffect, useId, useLayoutEffect, useRef, useState,
  type KeyboardEvent, type ReactElement, type ReactNode, type Ref, type RefObject,
} from 'react'
import { Check } from 'lucide-react'
import { Icon } from '../Icon'
import { menuItemCls, menuItemTouchCls, panelCls, sectionLabelCls, separatorCls } from './kit'

/** Precision Paper `ov-menu`: 320 to 380 px wide (never wider than the viewport) with 48 px rows; touch rows keep their 44 px floor. */
const MENU_WIDTH = 'ov:min-w-[min(320px,calc(100vw-16px))] ov:max-w-[min(380px,calc(100vw-16px))]'
const MENU_ROW = menuItemCls.replace('ov:h-(--ov-control-height)', 'ov:h-12')

const ITEMS = '[role^=menuitem]:not(:disabled)'

export interface RovingOptions {
  selector: string
  orientation: 'vertical' | 'horizontal'
  loop?: boolean
}

/** A keydown handler that moves focus among the container's `selector` matches: the arrows of the orientation, Home and End. Disabled matches are skipped. */
export function useRovingFocus(container: RefObject<HTMLElement | null>, opts: RovingOptions): (e: KeyboardEvent) => void {
  const { selector, orientation } = opts
  const loop = opts.loop ?? true
  return useCallback((e: KeyboardEvent) => {
    const root = container.current
    if (!root) return
    const next = orientation === 'vertical' ? 'ArrowDown' : 'ArrowRight', previous = orientation === 'vertical' ? 'ArrowUp' : 'ArrowLeft'
    if (e.key !== next && e.key !== previous && e.key !== 'Home' && e.key !== 'End') return
    const items = [...root.querySelectorAll<HTMLElement>(selector)].filter(el => !(el as HTMLButtonElement).disabled)
    if (items.length === 0) return
    const at = items.indexOf(root.ownerDocument.activeElement as HTMLElement)
    let to: number
    if (e.key === 'Home') to = 0
    else if (e.key === 'End') to = items.length - 1
    else if (at < 0) to = e.key === next ? 0 : items.length - 1
    else {
      to = at + (e.key === next ? 1 : -1)
      if (loop) to = (to + items.length) % items.length
      else to = Math.max(0, Math.min(items.length - 1, to))
    }
    e.preventDefault()
    items[to]?.focus()
  }, [container, selector, orientation, loop])
}

interface MenuContext { close: (refocus: boolean) => void; touch: boolean }
const MenuCtx = createContext<MenuContext>({ close: () => undefined, touch: false })

export interface MenuTriggerProps {
  ref: Ref<HTMLButtonElement>
  'aria-haspopup': 'menu'
  'aria-expanded': boolean
  'aria-controls': string
  onClick: () => void
  onKeyDown: (e: KeyboardEvent) => void
}

export interface MenuProps {
  /** The accessible name of the role="menu" element. */
  label: string
  trigger: (props: MenuTriggerProps) => ReactElement
  children: ReactNode
  align?: 'start' | 'end'
  /** The side tried first (default below). `above` is for a trigger at the bottom of its viewer, such as the dock. */
  prefer?: 'below' | 'above'
  /** An outside pointerdown also returns focus to the trigger (default false: Stage 2 behaviour). */
  refocusOnOutside?: boolean
  /** Rows are 44 px on any pointer (menuItemTouchCls), for menus opened from the compact toolbar (default false). */
  touch?: boolean
}

/** Room kept between the panel and the viewport edge; it also covers the 4 px gap under the trigger. */
const VIEWPORT_MARGIN = 8

interface Placement { shift: number; above: boolean; maxHeight?: number }
const HOME: Placement = { shift: 0, above: false }
const HOME_ABOVE: Placement = { shift: 0, above: true }

export function Menu({ label, trigger, children, align = 'end', prefer = 'below', refocusOnOutside = false, touch = false }: MenuProps): ReactElement {
  const [open, setOpen] = useState(false)
  const home = prefer === 'above' ? HOME_ABOVE : HOME
  const [placement, setPlacement] = useState<Placement>(home)
  const button = useRef<HTMLButtonElement | null>(null), panel = useRef<HTMLDivElement | null>(null)
  const id = useId()
  const roving = useRovingFocus(panel, { selector: ITEMS, orientation: 'vertical', loop: true })

  const close = useCallback((refocus: boolean) => {
    setOpen(false)
    if (refocus) button.current?.focus()
  }, [])

  // Keep the panel inside the viewport: slide it sideways, open below the trigger unless there is more room above,
  // and bound its height to the room on the chosen side so a long menu scrolls instead of running off screen.
  useLayoutEffect(() => {
    const el = panel.current
    if (!open || !el) { setPlacement(home); return }
    const view = el.ownerDocument.defaultView
    if (!view) return
    const box = el.getBoundingClientRect(), anchor = button.current?.getBoundingClientRect()
    const shift = box.right > view.innerWidth ? view.innerWidth - box.right : box.left < 0 ? -box.left : 0
    const below = anchor ? view.innerHeight - anchor.bottom : view.innerHeight - box.top, over = anchor ? anchor.top : 0
    const above = prefer === 'above' ? !(box.height > over && below > over) : box.height > below && over > below
    const room = (above ? over : below) - VIEWPORT_MARGIN
    setPlacement({ shift, above, maxHeight: box.height > room ? Math.max(0, room) : undefined })
  }, [open, prefer, home])

  useEffect(() => {
    if (!open) return
    panel.current?.querySelector<HTMLElement>(ITEMS)?.focus()
    const outside = (event: Event) => {
      const target = event.target as Node | null
      if (target && !panel.current?.contains(target) && !button.current?.contains(target)) close(refocusOnOutside)
    }
    // The owner document: a viewer rendered into a popup window listens there.
    const doc = button.current?.ownerDocument ?? document
    doc.addEventListener('pointerdown', outside, true)
    return () => doc.removeEventListener('pointerdown', outside, true)
  }, [open, close, refocusOnOutside])

  const onPanelKeyDown = (e: KeyboardEvent) => {
    if (e.key === 'Escape') { e.preventDefault(); e.stopPropagation(); close(true) }
    else if (e.key === 'Tab') close(false)
    else roving(e)
  }

  const onTriggerKeyDown = (e: KeyboardEvent) => {
    if (e.key === 'Escape' && open) { e.preventDefault(); e.stopPropagation(); close(true) }
    else if ((e.key === 'ArrowDown' || e.key === 'ArrowUp') && !open) { e.preventDefault(); setOpen(true) }
  }

  const triggerNode = trigger({
    ref: button, 'aria-haspopup': 'menu', 'aria-expanded': open, 'aria-controls': id,
    onClick: () => setOpen(o => !o), onKeyDown: onTriggerKeyDown,
  })

  const side = align === 'end' ? 'ov:right-0' : 'ov:left-0'
  const vertical = placement.above ? 'ov:bottom-full ov:mb-1' : 'ov:top-full ov:mt-1'
  return (
    <div className="ov:relative ov:inline-flex ov:shrink-0">
      {triggerNode}
      {open && (
        <MenuCtx.Provider value={{ close, touch }}>
          <div
            ref={panel}
            id={id}
            role="menu"
            aria-label={label}
            onKeyDown={onPanelKeyDown}
            style={{
              transform: placement.shift ? `translateX(${placement.shift}px)` : undefined,
              maxHeight: placement.maxHeight, overflowY: placement.maxHeight === undefined ? undefined : 'auto',
            }}
            className={`${panelCls('popover')} ov:absolute ${side} ${vertical} ov:z-10 ${MENU_WIDTH}`}
          >
            {children}
          </div>
        </MenuCtx.Provider>
      )}
    </div>
  )
}

interface ItemShape {
  role: 'menuitem' | 'menuitemradio' | 'menuitemcheckbox'
  checked?: boolean
  disabled?: boolean
  focusableWhenDisabled?: boolean
  icon?: ReactNode
  description?: string
  descriptionVisible?: boolean
  onActivate: () => void
  children: ReactNode
}

function Item({ role, checked, disabled, focusableWhenDisabled, icon, description, descriptionVisible = true, onActivate, children }: ItemShape): ReactElement {
  const { touch } = useContext(MenuCtx)
  const labelId = useId(), descriptionId = useId()
  // A reachable disabled item keeps no disabled attribute, so the arrows still stop on it.
  const reachable = disabled && focusableWhenDisabled
  const activate = () => { if (!disabled) onActivate() }
  return (
    <button
      type="button"
      role={role}
      aria-checked={checked}
      // The name is the label alone: a description is read as the description, not appended to the name.
      aria-labelledby={description ? labelId : undefined}
      aria-describedby={description ? descriptionId : undefined}
      disabled={reachable ? undefined : disabled}
      aria-disabled={reachable ? true : undefined}
      tabIndex={-1}
      onClick={activate}
      // Enter and Space activate here, not through the browser's click, so the Space keyup cannot activate twice.
      onKeyDown={e => { if (e.key === 'Enter' || e.key === ' ') { e.preventDefault(); activate() } }}
      onKeyUp={e => { if (e.key === ' ') e.preventDefault() }}
      className={touch ? menuItemTouchCls : MENU_ROW}
    >
      {role === 'menuitemradio' ? <span className="ov:inline-flex ov:size-4 ov:shrink-0">{checked && <Icon icon={Check} name="check" />}</span> : icon && <span className="ov:inline-flex ov:shrink-0" aria-hidden="true">{icon}</span>}
      <span id={labelId} className="ov:grow">{children}</span>
      {description && <span id={descriptionId} className={descriptionVisible ? 'ov:text-sm ov:text-muted' : 'ov:sr-only'}>{description}</span>}
      {role === 'menuitemcheckbox' && checked && <span className="ov:ml-auto ov:inline-flex ov:shrink-0"><Icon icon={Check} name="check" size={14} /></span>}
    </button>
  )
}

export interface MenuItemProps {
  onSelect: () => void
  disabled?: boolean
  icon?: ReactNode
  /** Exposed as the item's accessible description; drawn after the label (a shortcut hint) unless `descriptionVisible` is false (a sentence that would not fit one row). */
  description?: string
  descriptionVisible?: boolean
  /** With `disabled`: render aria-disabled="true" instead of the disabled attribute, so arrows still reach it; activation does nothing and the menu stays open. */
  focusableWhenDisabled?: boolean
  /** The action moves focus itself (a show start): close without refocusing the trigger. */
  keepFocus?: boolean
  children: ReactNode
}

export function MenuItem({ onSelect, disabled, focusableWhenDisabled, keepFocus, icon, description, descriptionVisible, children }: MenuItemProps): ReactElement {
  const { close } = useContext(MenuCtx)
  return (
    <Item role="menuitem" disabled={disabled} focusableWhenDisabled={focusableWhenDisabled} icon={icon} description={description} descriptionVisible={descriptionVisible}
      onActivate={() => { close(!keepFocus); onSelect() }}>{children}</Item>
  )
}

export interface MenuCheckboxItemProps {
  checked: boolean
  onCheckedChange: (next: boolean) => void
  icon?: ReactNode
  disabled?: boolean
  focusableWhenDisabled?: boolean
  children: ReactNode
}

/** A toggle row: role="menuitemcheckbox", a 14 px check at the row's end when on. */
export function MenuCheckboxItem({ checked, onCheckedChange, icon, disabled, focusableWhenDisabled, children }: MenuCheckboxItemProps): ReactElement {
  const { close } = useContext(MenuCtx)
  return (
    <Item role="menuitemcheckbox" checked={checked} disabled={disabled} focusableWhenDisabled={focusableWhenDisabled} icon={icon}
      onActivate={() => { close(true); onCheckedChange(!checked) }}>{children}</Item>
  )
}

export interface MenuRadioGroupProps<T extends string> {
  label: string
  value: T
  onChange: (v: T) => void
  options: readonly { value: T; label: string }[]
}

export function MenuRadioGroup<T extends string>({ label, value, onChange, options }: MenuRadioGroupProps<T>): ReactElement {
  const { close } = useContext(MenuCtx)
  return (
    <div role="group" aria-label={label}>
      {options.map(option => (
        <Item key={option.value} role="menuitemradio" checked={option.value === value} onActivate={() => { close(true); onChange(option.value) }}>{option.label}</Item>
      ))}
    </div>
  )
}

export function MenuSeparator(): ReactElement {
  return <div role="separator" className={separatorCls} />
}

export function MenuLabel({ children }: { children: ReactNode }): ReactElement {
  return <div aria-hidden="true" className={sectionLabelCls}>{children}</div>
}
