import { useEffect, useId, useState, type ReactElement } from 'react'
import { sheet } from '../../i18n/en/sheet'
import { useText } from '../../i18n/react'
import { CornerDownLeft } from 'lucide-react'
import type { NavigatorRequest } from '../../xlsx/view/coordinates'
import { navigatorRequestFromA1 } from '../../xlsx/view/scrollWindow'
import { Icon } from '../Icon'
import { alertCls, buttonCls, inputCls } from '../ui/kit'
import { errorNotice, noticeText, plain, type Announce, type SheetNotice } from './sheetWords'

export interface SheetNavigatorProps {
  documentId: string
  activeSheetId: string
  /** The active cell, A1 in `space`; '' with no selection. Shown while the box is not being edited. */
  activeCell: string
  space: 'display' | 'source'
  onNavigate: (request: NavigatorRequest) => void
  onNotice?: Announce
  disabled?: boolean
}

const INVALID = plain('sheet.goToInvalid')

/** The name box: the active cell, edited as free text; Enter or Go To navigates in `space`. */
export function SheetNavigator({ documentId, activeSheetId, activeCell, space, onNavigate, onNotice, disabled }: SheetNavigatorProps): ReactElement {
  // null: the box shows the active cell; a string: the user's edit in progress.
  const [draft, setDraft] = useState<string | null>(null), [error, setError] = useState<SheetNotice | null>(null)
  const t = useText(sheet)
  const errorId = useId()
  const revert = () => { setDraft(null); setError(null) }
  useEffect(revert, [documentId, activeSheetId])
  // A Go To that moves the active cell shows it; one that leaves it in place (a hidden target) keeps the typed address.
  useEffect(revert, [activeCell])
  return <nav aria-label={t('sheet.goToNav')} data-officeview-ui="sheet-navigator" className="ov:relative ov:flex ov:items-center ov:gap-1 ov:grow ov:basis-[min-content] ov:min-w-min ov:max-w-max"
    onPointerDown={event => event.stopPropagation()} onDoubleClick={event => event.stopPropagation()}
    onKeyDown={event => { if (!((event.ctrlKey || event.metaKey) && event.key.toLowerCase() === 'f')) event.stopPropagation() }}
    // The edit survives focus moving between the box and Go To (Tab, then Enter submits it); leaving the navigator reverts it.
    onBlur={event => { const next = event.relatedTarget as Node | null; if (!next || !event.currentTarget.contains(next)) revert() }}>
    <form className="ov:flex ov:items-center ov:gap-1 ov:min-w-0" onSubmit={event => {
      event.preventDefault()
      if (disabled) return
      let request: NavigatorRequest
      try { request = navigatorRequestFromA1(draft ?? activeCell, space) } catch {
        setError(INVALID)
        onNotice?.(INVALID)
        return
      }
      setError(null)
      try { onNavigate(request) }
      catch (error) {
        const notice = errorNotice(error, 'sheet.goToFailed')
        setError(notice)
        onNotice?.(notice)
      }
    }}>
      {/* 96 px, shrinking to 72 px in a narrow toolbar; 72 px on a phone, where its 44 px row is shared with the actions. */}
      <div className="ov:w-24 ov:min-w-18 ov:shrink ov:coarse:w-18">
        <input aria-label={t('sheet.goToCell')} value={draft ?? activeCell} maxLength={16} placeholder="A1" disabled={disabled}
          className={`${inputCls} ov:tabular-nums ov:font-(family-name:--ov-font-mono)`} aria-invalid={error === INVALID} aria-describedby={error ? errorId : undefined}
          onChange={event => { setDraft(event.target.value); setError(null) }}
          onKeyDown={event => { if (event.key === 'Escape') { event.preventDefault(); revert() } }} />
      </div>
      {/* A click keeps focus in the box: WebKit does not focus a clicked button, so the blur would name no target inside
          the navigator and revert the edit before the click submits it. */}
      <button type="submit" aria-label={t('sheet.goTo')} disabled={disabled} className={`${buttonCls('ghost', 'icon')} ov:shrink-0`} onMouseDown={event => event.preventDefault()}>
        <Icon icon={CornerDownLeft} name="corner-down-left" size={14} />
      </button>
    </form>
    {error && <div id={errorId} role="alert" className={`${alertCls} ov:absolute ov:top-full ov:left-0 ov:mt-1 ov:z-10 ov:bg-surface ov:shadow-popover ov:w-max ov:max-w-64`}>{noticeText(error, t)}</div>}
  </nav>
}
