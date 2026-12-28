/**
 * The compact toolbar's More menu (spec §6.5 keyboard contract) on the kit
 * menu: it opens focused on its first item; ArrowUp/ArrowDown (wrapping), Home
 * and End move between items; Escape, Tab-away and outside clicks close it and
 * return focus to the More button. The menu exists only in the compact
 * toolbar, so its rows are 44px targets on any pointer.
 */
import type { ReactElement, ReactNode } from 'react'
import { Ellipsis } from 'lucide-react'
import { paged } from '../../i18n/en/paged'
import { useText } from '../../i18n/react'
import { Icon } from '../Icon'
import { Menu, MenuCheckboxItem, MenuItem } from '../ui/menu'

export interface MoreItem {
  key: string
  label: string
  icon: ReactNode
  onSelect(): void
  /** Set for a toggle (menuitemcheckbox). */
  checked?: boolean
  disabled?: boolean
  /** The action moved focus itself (a show start): keep the trigger's focus. */
  takeFocus?: boolean
}

export function MoreMenu({ items, buttonClass }: { items: readonly MoreItem[]; buttonClass: string }): ReactElement {
  const t = useText(paged)
  return (
    <Menu
      label={t('paged.more')}
      align="end"
      prefer="above"
      touch
      refocusOnOutside
      trigger={(props) => (
        <button {...props} type="button" aria-label={t('paged.more')} data-ov-control="more" className={buttonClass}>
          <Icon icon={Ellipsis} name="ellipsis" />
        </button>
      )}
    >
      {items.map((item) => item.checked !== undefined
        ? (
          <MenuCheckboxItem key={item.key} checked={item.checked} onCheckedChange={() => item.onSelect()} icon={item.icon}
            disabled={item.disabled} focusableWhenDisabled={item.disabled}>
            {item.label}
          </MenuCheckboxItem>
        )
        : (
          <MenuItem key={item.key} onSelect={item.onSelect} icon={item.icon} keepFocus={item.takeFocus}
            disabled={item.disabled} focusableWhenDisabled={item.disabled}>
            {item.label}
          </MenuItem>
        ))}
    </Menu>
  )
}
