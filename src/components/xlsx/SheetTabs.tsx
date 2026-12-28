/**
 * The worksheet tabs under the grid (restyle stage 2): a `role="tablist"` of
 * the workbook's sheets, in order (S2-R3). Activation is manual (S2-R4): the
 * arrows, Home and End move focus; Enter, Space or a click switches the sheet.
 * Lazy-only, like the kit and every Lucide icon.
 */
import { useContext, useLayoutEffect, useRef, useState, type ReactElement } from 'react'
import { ChevronLeft, ChevronRight } from 'lucide-react'
import { sheet as sheetText } from '../../i18n/en/sheet'
import { TextContext, useText } from '../../i18n/react'
import { Icon } from '../Icon'
import { buttonCls, focusRing } from '../ui/kit'
import { useRovingFocus } from '../ui/menu'

export interface SheetTabsProps {
  sheets: readonly { id: string; name: string }[]
  activeSheetId: string
  onSheetChange: (id: string) => void
  disabled?: boolean
}

const TABS = '[role=tab]'
/** Room kept beside a tab scrolled into view, so the neighbouring tab's edge shows. */
const REVEAL_MARGIN = 16

const tabBase = `ov:inline-flex ov:shrink-0 ov:items-center ov:max-w-[200px] ov:h-(--ov-control-height) ov:px-3 ov:py-0 ov:border ov:rounded-control ov:text-sm ov:whitespace-nowrap ov:cursor-pointer ov:transition-colors ov:duration-150 ov:ease-out ov:motion-reduce:transition-none ov:disabled:opacity-50 ov:disabled:cursor-default ov:coarse:min-h-11 ov:coarse:min-w-11 ${focusRing}`
/** The active sheet: an ink card (the text colour as its fill, the surface as its text), the same in both themes. */
const tabActive = `${tabBase} ov:border-text ov:bg-text ov:text-surface ov:shadow-rest ov:font-medium`
const tabIdle = `${tabBase} ov:border-transparent ov:bg-transparent ov:text-muted ov:font-[400] ov:enabled:hover:bg-hover ov:enabled:hover:text-text`

export function SheetTabs({ sheets, activeSheetId, onSheetChange, disabled }: SheetTabsProps): ReactElement {
  const t = useText(sheetText), tag = useContext(TextContext)?.tag
  const strip = useRef<HTMLDivElement | null>(null)
  const [overflow, setOverflow] = useState(false)
  const roving = useRovingFocus(strip, { selector: TABS, orientation: 'horizontal', loop: true })
  // The tab stop: the active tab, or the first while no listed sheet is active. It keeps a button's native tab order
  // (no tabindex attribute), so the viewer's only explicit tab stop stays the grid.
  const stop = sheets.some(sheet => sheet.id === activeSheetId) ? activeSheetId : sheets[0]?.id

  // The scroll buttons show only while the tabs overflow the strip. The strip and every tab are observed: a tab's own
  // width moves with its active styling (and font loading) while the strip's box stays the same.
  useLayoutEffect(() => {
    const el = strip.current
    if (!el) return
    const update = () => setOverflow(el.scrollWidth > el.clientWidth + 1)
    update()
    if (typeof ResizeObserver === 'undefined') return
    const ro = new ResizeObserver(update)
    ro.observe(el)
    for (const tab of el.querySelectorAll<HTMLElement>(TABS)) ro.observe(tab)
    return () => ro.disconnect()
  }, [sheets, activeSheetId])

  // The active tab is scrolled into view inside the strip only (scrollIntoView could scroll the host page).
  useLayoutEffect(() => {
    const el = strip.current
    const tab = el?.querySelector<HTMLElement>(`${TABS}[aria-selected=true]`)
    if (!el || !tab) return
    const start = tab.offsetLeft, end = start + tab.offsetWidth
    if (start < el.scrollLeft) el.scrollLeft = Math.max(0, start - REVEAL_MARGIN)
    else if (end > el.scrollLeft + el.clientWidth) el.scrollLeft = end - el.clientWidth + REVEAL_MARGIN
  }, [activeSheetId, overflow])

  const scrollBy = (direction: -1 | 1) => {
    const el = strip.current
    if (el) el.scrollLeft += direction * Math.max(40, el.clientWidth * 0.8)
  }

  return <div data-officeview-ui="sheet-tabs" lang={tag} className="ov:flex ov:items-center ov:gap-1 ov:min-w-0 ov:bg-chrome ov:border-t ov:border-border ov:px-1"
    onPointerDown={event => event.stopPropagation()} onDoubleClick={event => event.stopPropagation()}
    onKeyDown={event => { if (!((event.ctrlKey || event.metaKey) && event.key.toLowerCase() === 'f')) event.stopPropagation() }}>
    {overflow && <button type="button" aria-label={t('sheet.tabsLeft')} className={`${buttonCls('ghost', 'icon')} ov:shrink-0`} onClick={() => scrollBy(-1)}><Icon icon={ChevronLeft} name="chevron-left" size={14} /></button>}
    <div ref={strip} role="tablist" aria-label={t('sheet.tabs')} aria-orientation="horizontal" onKeyDown={roving}
      className="ov:relative ov:flex ov:flex-1 ov:items-center ov:gap-1 ov:min-w-0 ov:p-1 ov:overflow-x-auto ov:overflow-y-hidden ov:[scrollbar-width:none] ov:[&::-webkit-scrollbar]:hidden">
      {sheets.map(sheet => {
        const selected = sheet.id === activeSheetId
        return <button key={sheet.id} type="button" role="tab" lang={tag && ''} data-sheet-id={sheet.id} aria-selected={selected} tabIndex={sheet.id === stop ? undefined : -1}
          title={sheet.name} disabled={disabled} className={selected ? tabActive : tabIdle}
          onClick={() => { if (!selected) onSheetChange(sheet.id) }}>
          <span className="ov:truncate">{sheet.name}</span>
        </button>
      })}
    </div>
    {overflow && <button type="button" aria-label={t('sheet.tabsRight')} className={`${buttonCls('ghost', 'icon')} ov:shrink-0`} onClick={() => scrollBy(1)}><Icon icon={ChevronRight} name="chevron-right" size={14} /></button>}
  </div>
}
