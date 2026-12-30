import { useId, useRef, useState } from 'react'
import type { KeyboardEvent as ReactKeyboardEvent } from 'react'
import { createPortal } from 'react-dom'
import { useWords } from './i18n/react'
import type { T } from './i18n/types'
import { Pencil } from './Pencil'
import type { PencilState } from './pencilState'
import type { AssistantSession } from './session'
import { noticeText, StepLine } from './StepLine'
import { useAssistantStyles, useClientLayoutEffect } from './styles'
import type { AssistantPart, SessionMessage } from './types'

export interface ShowCalloutProps {
  session: AssistantSession
  /** The running show's layer: the portal goes into it. */
  layer: HTMLElement
  messages: readonly SessionMessage[]
  pencil: PencilState
  running: boolean
  title: string
  /** The title's `lang`: empty for the host's own, whose language is unknown. */
  titleLang?: string
  placeholder: string
  /** The resolved theme of the assistant, set on the portal's own theme root. */
  theme: string
  /** The accent the assistant took from its viewer, set on the portal's theme root too. */
  accent?: { readonly key?: string; readonly style?: Record<string, string> }
}

interface Latest {
  part?: AssistantPart
  divider?: boolean
  notice?: string
}

/**
 * What the callout shows of the conversation: the last text run or step line of the current or last assistant turn
 * with its closing notice, or the document-changed divider when that came after the last turn.
 */
function latestOf(messages: readonly SessionMessage[], t: T): Latest | null {
  for (let at = messages.length - 1; at >= 0; at -= 1) {
    const message = messages[at]
    if (message.role === 'event') return { divider: true }
    if (message.role !== 'assistant') continue
    const notice = message.notice !== undefined ? noticeText(t, message.notice) : message.status === 'stopped' ? t('ui.stopped') : undefined
    const part = message.parts[message.parts.length - 1]
    if (!part && notice === undefined) return null
    return { part, notice }
  }
  return null
}

interface KeyboardLock {
  lock?(keys?: string[]): Promise<void>
  unlock?(): void
}

function keyboardOf(doc: Document): KeyboardLock | undefined {
  const nav = doc.defaultView?.navigator as (Navigator & { keyboard?: KeyboardLock }) | undefined
  return nav?.keyboard
}

function isEscape(event: KeyboardEvent): boolean {
  return event.key === 'Escape' || event.key === 'Esc'
}

function isComposing(event: { readonly keyCode: number; readonly isComposing?: boolean }): boolean {
  return event.isComposing === true || event.keyCode === 229
}

/**
 * Who needs the document's Keyboard Lock: open callouts in full screen and Esc holds. It is released when none does.
 * `state` is `held` only once the browser granted the lock; a refusal puts it back to `idle` so the next owner asks again.
 */
interface LockLedger {
  readonly owners: Set<object>
  state: 'idle' | 'pending' | 'held'
  /** Which request an answer belongs to; a release or a newer request makes an older answer stale. */
  ticket: number
}

const ledgers = new WeakMap<Document, LockLedger>()

function ledgerOf(doc: Document): LockLedger {
  let ledger = ledgers.get(doc)
  if (!ledger) {
    ledger = { owners: new Set(), state: 'idle', ticket: 0 }
    ledgers.set(doc, ledger)
  }
  return ledger
}

function takeLock(doc: Document, owner: object): void {
  const ledger = ledgerOf(doc)
  ledger.owners.add(owner)
  const keyboard = keyboardOf(doc)
  if (ledger.state !== 'idle' || typeof keyboard?.lock !== 'function') return
  ledger.state = 'pending'
  ledger.ticket += 1
  const ticket = ledger.ticket
  const answered = (state: 'held' | 'idle') => {
    if (ledger.ticket === ticket && ledger.state === 'pending') ledger.state = state
  }
  try {
    keyboard.lock(['Escape']).then(
      () => answered('held'),
      () => answered('idle'),
    )
  } catch {
    answered('idle')
  }
}

function dropLock(doc: Document, owner: object): void {
  const ledger = ledgerOf(doc)
  ledger.owners.delete(owner)
  if (ledger.owners.size > 0 || ledger.state === 'idle') return
  ledger.state = 'idle'
  ledger.ticket += 1
  keyboardOf(doc)?.unlock?.()
}

/** How long a held Esc may go without a repeat before its hold ends on its own (a keyup that never came). */
export const ESCAPE_HOLD_IDLE_MS = 1500

/**
 * Called when an Esc hides the callout. Until that Esc is released, its auto-repeats are stopped on the layer's
 * document before the show host hears them (the host would end the show), and the Keyboard Lock stays on if the
 * callout held it. The hold ends on a fresh Esc keydown, the Esc keyup, the window losing focus, the show ending or
 * the session going (the layer leaves the document, or the session has no show), or ESCAPE_HOLD_IDLE_MS without a repeat.
 */
function holdEscape(layer: HTMLElement, session: AssistantSession): void {
  const doc = layer.ownerDocument
  const win = doc.defaultView
  const owner = {}
  if (ledgerOf(doc).state !== 'idle') ledgerOf(doc).owners.add(owner)
  let idle: ReturnType<typeof setTimeout> | undefined
  const gone = () => !layer.isConnected || session.show() === null
  const release = () => {
    doc.removeEventListener('keydown', onKeyDown, true)
    doc.removeEventListener('keyup', onKeyUp, true)
    win?.removeEventListener('blur', release)
    if (idle !== undefined) clearTimeout(idle)
    off()
    dropLock(doc, owner)
  }
  const onKeyDown = (event: KeyboardEvent) => {
    if (!isEscape(event)) return
    if (!event.repeat || gone()) {
      release()
      return
    }
    event.stopPropagation()
    event.stopImmediatePropagation()
    event.preventDefault()
    if (idle !== undefined) clearTimeout(idle)
    idle = setTimeout(release, ESCAPE_HOLD_IDLE_MS)
  }
  const onKeyUp = (event: KeyboardEvent) => {
    if (isEscape(event)) release()
  }
  const off = session.subscribe(() => {
    if (gone()) release()
  })
  doc.addEventListener('keydown', onKeyDown, true)
  doc.addEventListener('keyup', onKeyUp, true)
  win?.addEventListener('blur', release)
  idle = setTimeout(release, ESCAPE_HOLD_IDLE_MS)
}

/**
 * While the layer is inside the full-screen element, asks the browser to deliver Esc to the page (Keyboard Lock), so
 * the callout's Esc does not leave full screen and end the show; a held Esc still leaves. Released when full screen
 * ends or the callout goes, unless an Esc hold still needs it. A browser without the API, or one that refuses, leaves
 * Esc to full screen.
 */
function useEscapeLock(layer: HTMLElement): void {
  useClientLayoutEffect(() => {
    const doc = layer.ownerDocument
    const owner = {}
    const update = () => {
      const full = doc.fullscreenElement
      if (full != null && full.contains(layer)) takeLock(doc, owner)
      else dropLock(doc, owner)
    }
    update()
    doc.addEventListener('fullscreenchange', update)
    return () => {
      doc.removeEventListener('fullscreenchange', update)
      dropLock(doc, owner)
    }
  }, [layer])
}

/**
 * The assistant inside a running show: the pencil in the bottom-right of the show's layer and one callout above it with
 * the latest reply line and the input. It is a portal into the layer, so the show's full screen includes it. The pencil
 * is a button that hides the callout. Every key pressed inside it stops at the layer, so none acts on the show; Esc clears a non-empty input, else hides the callout
 * and gives focus back to the show, where the next press of Esc ends the show (the held key's repeats are stopped
 * until it is released). In full screen that Esc reaches the page only under Keyboard Lock (useEscapeLock); the close button, the pencil and `A` (from the show, or with
 * focus on a callout button) hide the callout without Esc.
 */
export function ShowCallout({ session, layer, messages, pencil, running, title, titleLang, placeholder, theme, accent }: ShowCalloutProps) {
  const rootRef = useRef<HTMLDivElement>(null)
  const inputRef = useRef<HTMLTextAreaElement>(null)
  useAssistantStyles(rootRef)
  useEscapeLock(layer)
  const titleId = useId()
  const [draft, setDraft] = useState('')

  useClientLayoutEffect(() => {
    inputRef.current?.focus()
    const root = rootRef.current
    return () => {
      const active = root?.ownerDocument.activeElement ?? null
      const inside = root !== null && active !== null && root.contains(active)
      const host = layer.parentElement as { focus?: unknown } | null
      if (inside && layer.isConnected && typeof host?.focus === 'function') host.focus()
    }
  }, [layer])

  const hide = () => session.setSummoned(false)
  const submit = () => {
    if (session.running() || draft.trim().length === 0) return
    session.send(draft)
    setDraft('')
    session.setTyping(false)
  }
  const onKeyDown = (event: ReactKeyboardEvent<HTMLDivElement>) => {
    event.stopPropagation()
    if (isComposing(event.nativeEvent)) return
    const plain = !event.ctrlKey && !event.altKey && !event.metaKey
    if ((event.key === 'a' || event.key === 'A') && plain && !event.repeat && event.target !== inputRef.current) {
      event.preventDefault()
      hide()
      return
    }
    if (event.key !== 'Escape') return
    event.preventDefault()
    if (event.target === inputRef.current && draft.length > 0) {
      setDraft('')
      session.setTyping(false)
      return
    }
    holdEscape(layer, session)
    hide()
  }
  const onInputKeyDown = (event: ReactKeyboardEvent<HTMLTextAreaElement>) => {
    if (event.key !== 'Enter' || event.shiftKey || isComposing(event.nativeEvent)) return
    event.preventDefault()
    submit()
  }

  const { t, tag } = useWords()
  const latest = latestOf(messages, t)

  return createPortal(
    <div ref={rootRef} className="ov-assistant ov-assistant-root ov-assistant-inshow" lang={tag} data-ov-locale={tag} data-ov-theme-root="" data-ov-theme={theme} data-ov-accent={accent?.key} style={accent?.style} onKeyDown={onKeyDown}>
      <div role="dialog" aria-labelledby={titleId} className="ov-assistant-callout">
        <div className="ov-assistant-callout-header">
          <h2 id={titleId} className="ov-assistant-title" lang={titleLang}>
            {title}
          </h2>
          <button type="button" className="ov-assistant-button" data-variant="ghost" aria-label={t('ui.hide')} onClick={hide}>
            ×
          </button>
        </div>
        <div className="ov-assistant-callout-latest" aria-live="polite">
          {latest?.divider ? (
            <div className="ov-assistant-divider">
              <span>{t('ui.documentChanged')}</span>
            </div>
          ) : latest?.part?.type === 'text' ? (
            <p className="ov-assistant-text" lang={tag && ''}>{latest.part.text}</p>
          ) : latest?.part?.type === 'step' ? (
            <StepLine part={latest.part} />
          ) : null}
          {latest?.notice !== undefined ? <p className="ov-assistant-notice">{latest.notice}</p> : null}
        </div>
        <div className="ov-assistant-callout-composer">
          <textarea
            ref={inputRef}
            className="ov-assistant-input"
            rows={1}
            value={draft}
            placeholder={placeholder}
            aria-label={t('ui.messageTo', { title })}
            onChange={(event) => {
              setDraft(event.target.value)
              session.setTyping(event.target.value.length > 0)
            }}
            onFocus={() => session.setTyping(draft.length > 0)}
            onBlur={() => session.setTyping(false)}
            onKeyDown={onInputKeyDown}
          />
          <button
            type="button"
            className="ov-assistant-button"
            data-variant={running ? undefined : 'primary'}
            onClick={running ? () => session.stop() : submit}
          >
            {running ? t('ui.stop') : t('ui.send')}
          </button>
        </div>
      </div>
      <button type="button" className="ov-assistant-inshow-pencil" aria-label={t(`hide.${pencil}`)} onClick={hide}>
        <Pencil state={pencil} size={56} label={t(`pencil.${pencil}`)} />
      </button>
    </div>,
    layer,
  )
}
