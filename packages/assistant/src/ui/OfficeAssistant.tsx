import { useCallback, useEffect, useId, useRef, useState, useSyncExternalStore } from 'react'
import type { FocusEvent, KeyboardEvent as ReactKeyboardEvent, ReactNode } from 'react'
import type { OfficeViewerHandle } from 'officeview'
import type { DocumentToolsLimits } from '../types'
import { Pencil } from './Pencil'
import type { PencilState } from './pencilState'
import { createAssistantSession, type AssistantSession, type InShow, type SlideshowPrompt } from './session'
import { ShowCallout } from './ShowCallout'
import { DOCUMENT_CHANGED_TEXT, STOPPED_TEXT, StepLine } from './StepLine'
import { useAssistantStyles, useClientLayoutEffect } from './styles'
import type { Agent, SessionMessage } from './types'

export type AssistantTheme = 'light' | 'dark' | 'system'
export type AssistantPlacement = 'floating' | 'docked'

export interface OfficeAssistantProps {
  /** The viewer's ref (`<OfficeFile ref={viewer}>`). A different ref object starts a new conversation. */
  viewer: { readonly current: OfficeViewerHandle | null }
  agent: Agent
  /** `floating` (default): a pencil button in the bottom-right of the nearest positioned ancestor, opening a popover. `docked`: a column that fills its container's height. */
  placement?: AssistantPlacement
  /** The assistant's own theme. Without it, the nearest ancestor's `data-ov-theme`, else `system`. */
  theme?: AssistantTheme
  title?: string
  placeholder?: string
  /** Passed to the tools; compared by value. */
  limits?: Partial<DocumentToolsLimits>
  /** Gets what the agent threw. It is never shown. */
  onError?: (error: unknown) => void
  /** The popover's open state, when the host controls it. */
  open?: boolean
  onOpenChange?: (open: boolean) => void
  className?: string
}

export { DOCUMENT_CHANGED_TEXT, STOPPED_TEXT }

/** Every limit, once: the record's type makes a new DocumentToolsLimits field a compile error until it is listed. */
const LIMIT_FIELDS: Record<keyof DocumentToolsLimits, true> = { textChars: true, searchMatches: true, snippetChars: true, cells: true, outlineItems: true, slideshowStartMs: true }
const LIMIT_KEYS = Object.keys(LIMIT_FIELDS) as (keyof DocumentToolsLimits)[]
const NO_MESSAGES: readonly SessionMessage[] = Object.freeze([])
const THEMES: readonly string[] = ['light', 'dark', 'system']

/** The log follows new content while its bottom is within this many pixels. */
const PINNED_SLACK_PX = 8

/** Reports, as its popover is taken down and before the DOM goes, whether focus was inside it. */
function FocusWatch({ within, report }: { within: { readonly current: HTMLElement | null }; report(inside: boolean): void }) {
  useClientLayoutEffect(
    () => () => {
      const node = within.current
      const active = node?.ownerDocument.activeElement ?? null
      report(node !== null && active !== null && node.contains(active))
    },
    [within, report],
  )
  return null
}

function limitsKey(limits: Partial<DocumentToolsLimits> | undefined): string {
  return LIMIT_KEYS.map((key) => String(limits?.[key] ?? '')).join('|')
}

function noSubscription(): () => void {
  return () => undefined
}

/** Follows the nearest themed ancestor of `node` while `own` is unset. */
function useInheritedTheme(node: { readonly current: Element | null }, own: AssistantTheme | undefined): AssistantTheme | undefined {
  const [inherited, setInherited] = useState<AssistantTheme | undefined>(undefined)
  useClientLayoutEffect(() => {
    if (own !== undefined) return undefined
    const host = node.current?.parentElement?.closest('[data-ov-theme]') ?? null
    const read = () => {
      const value = host?.getAttribute('data-ov-theme') ?? undefined
      setInherited(value !== undefined && THEMES.includes(value) ? (value as AssistantTheme) : undefined)
    }
    read()
    if (!host || typeof MutationObserver !== 'function') return undefined
    const observer = new MutationObserver(read)
    observer.observe(host, { attributes: true, attributeFilter: ['data-ov-theme'] })
    return () => observer.disconnect()
  }, [node, own])
  return own ?? inherited
}

/** The accent an assistant takes from the nearest ancestor that has one: its key and, for a custom accent, its inline tiers. */
export interface InheritedAccent { readonly key?: string; readonly style?: Record<string, string> }
const ACCENT_VARS = ['--ov-accent', '--ov-accent-signal'] as const
const NO_ACCENT: InheritedAccent = {}

/**
 * Follows the accent of the nearest ancestor with `data-ov-accent` (a viewer the assistant is mounted in). The
 * assistant is its own theme root, so without this it would always draw the default accent.
 */
function useInheritedAccent(node: { readonly current: Element | null }): InheritedAccent {
  const [accent, setAccent] = useState<InheritedAccent>(NO_ACCENT)
  useClientLayoutEffect(() => {
    const host = node.current?.parentElement?.closest<HTMLElement>('[data-ov-accent]') ?? null
    if (!host) return undefined
    const read = () => {
      const key = host.getAttribute('data-ov-accent') ?? undefined
      const style: Record<string, string> = {}
      for (const name of ACCENT_VARS) { const value = host.style.getPropertyValue(name); if (value) style[name] = value }
      setAccent((was) => (was.key === key && JSON.stringify(was.style ?? {}) === JSON.stringify(style) ? was : { ...(key ? { key } : {}), ...(Object.keys(style).length ? { style } : {}) }))
    }
    read()
    if (typeof MutationObserver !== 'function') return undefined
    const observer = new MutationObserver(read)
    observer.observe(host, { attributes: true, attributeFilter: ['data-ov-accent', 'style'] })
    return () => observer.disconnect()
  }, [node])
  return accent
}

function Message({ message }: { message: SessionMessage }) {
  if (message.role === 'user') return <div className="ov-assistant-user">{message.text}</div>
  if (message.role === 'event') {
    return (
      <div className="ov-assistant-divider">
        <span>{DOCUMENT_CHANGED_TEXT}</span>
      </div>
    )
  }
  return (
    <div className="ov-assistant-reply" data-status={message.status}>
      {message.parts.map((part, index) =>
        part.type === 'text' ? (
          <p key={index} className="ov-assistant-text">
            {part.text}
          </p>
        ) : (
          <StepLine key={index} part={part} />
        ),
      )}
      {message.notice !== undefined ? <p className="ov-assistant-notice">{message.notice}</p> : null}
      {message.status === 'stopped' ? <p className="ov-assistant-notice">{STOPPED_TEXT}</p> : null}
    </div>
  )
}

interface PromptProps {
  prompt: SlideshowPrompt
  onStart(): void
  /** The show did not open after Start. */
  onStartFailed(): void
  /** False only when focus moves to another element: a browser may blur the button as it is removed. */
  onFocusChange(focused: boolean): void
}

function Prompt({ prompt, onStart, onStartFailed, onFocusChange }: PromptProps) {
  const start = () => {
    onStart()
    void prompt.start().then((opened) => {
      if (!opened) onStartFailed()
    })
  }
  const blur = (event: FocusEvent<HTMLDivElement>) => {
    if (event.relatedTarget !== null) onFocusChange(false)
  }
  return (
    <div className="ov-assistant-prompt" onFocus={() => onFocusChange(true)} onBlur={blur}>
      <p className="ov-assistant-prompt-text">{prompt.slide > 1 ? `Start the slideshow at slide ${prompt.slide}?` : 'Start the slideshow?'}</p>
      <button type="button" className="ov-assistant-button" data-variant="primary" onClick={start}>
        Start slideshow
      </button>
      <button type="button" className="ov-assistant-button" onClick={() => prompt.dismiss()}>
        Not now
      </button>
    </div>
  )
}

/** The assistant beside the viewer: a pencil that opens a chat popover, or a docked panel. */
export function OfficeAssistant(props: OfficeAssistantProps) {
  const { viewer, agent, placement = 'floating', theme, title = 'Assistant', placeholder = 'Ask about this document', limits, onError, open, onOpenChange, className } = props

  const agentRef = useRef(agent)
  const onErrorRef = useRef(onError)
  const limitsRef = useRef(limits)
  useClientLayoutEffect(() => {
    agentRef.current = agent
    onErrorRef.current = onError
    limitsRef.current = limits
  })

  const key = limitsKey(limits)
  const [session, setSession] = useState<AssistantSession | null>(null)
  useEffect(() => {
    const made = createAssistantSession({
      viewer,
      agent: (turn) => agentRef.current(turn),
      limits: limitsRef.current,
      onError: (error) => onErrorRef.current?.(error),
    })
    setSession(made)
    return () => made.dispose()
  }, [viewer, key])

  const subscribe = useCallback((listener: () => void) => (session ? session.subscribe(listener) : noSubscription()), [session])
  const messages = useSyncExternalStore(subscribe, () => session?.messages() ?? NO_MESSAGES, () => NO_MESSAGES)
  const pencil = useSyncExternalStore<PencilState>(subscribe, () => session?.pencil() ?? 'idle', () => 'idle')
  const running = useSyncExternalStore(subscribe, () => session?.running() ?? false, () => false)
  const prompt = useSyncExternalStore(subscribe, () => session?.slideshowPrompt() ?? null, () => null)
  const inShow = useSyncExternalStore<InShow | null>(subscribe, () => session?.show() ?? null, () => null)
  const showLayer = inShow?.summoned ? inShow.layer : null

  const rootRef = useRef<HTMLDivElement>(null)
  const launcherRef = useRef<HTMLButtonElement>(null)
  const inputRef = useRef<HTMLTextAreaElement>(null)
  const logRef = useRef<HTMLDivElement>(null)
  useAssistantStyles(rootRef)
  const themeValue = useInheritedTheme(rootRef, theme) ?? 'system'
  const accent = useInheritedAccent(rootRef)

  const floating = placement === 'floating'
  const [ownOpen, setOwnOpen] = useState(false)
  const shown = !floating || (open ?? ownOpen)
  const wasShown = useRef(shown)
  /** The popover element, kept after React detaches its ref, so FocusWatch can read it during removal. */
  const popoverRef = useRef<HTMLDivElement | null>(null)
  const keepPopover = useCallback((node: HTMLDivElement | null) => {
    if (node) popoverRef.current = node
  }, [])
  /** Whether focus was inside the popover as it was taken down. */
  const focusWasInside = useRef(false)
  const noteFocus = useCallback((inside: boolean) => {
    focusWasInside.current = inside
  }, [])

  const setOpen = (next: boolean) => {
    if (open === undefined) setOwnOpen(next)
    onOpenChange?.(next)
  }
  const close = () => setOpen(false)

  useEffect(() => {
    if (!floating) {
      focusWasInside.current = false
      wasShown.current = shown
      return
    }
    if (shown && !wasShown.current) inputRef.current?.focus()
    if (!shown && wasShown.current) {
      session?.setTyping(false)
      if (focusWasInside.current) launcherRef.current?.focus()
    }
    focusWasInside.current = false
    wasShown.current = shown
  }, [floating, shown, session])

  const pinned = useRef(true)
  useEffect(() => {
    if (shown) pinned.current = true
  }, [shown])
  const onLogScroll = () => {
    const log = logRef.current
    if (log) pinned.current = log.scrollHeight - log.scrollTop - log.clientHeight <= PINNED_SLACK_PX
  }
  const scrolledPrompt = useRef(prompt)
  useEffect(() => {
    const log = logRef.current
    if (prompt !== null && prompt !== scrolledPrompt.current) pinned.current = true
    scrolledPrompt.current = prompt
    if (log && pinned.current) log.scrollTop = log.scrollHeight
  }, [messages, prompt, shown])

  const [draft, setDraft] = useState('')
  const submit = () => {
    if (!session || session.running() || draft.trim().length === 0) return
    session.send(draft)
    pinned.current = true
    setDraft('')
    session.setTyping(false)
  }
  const onInputKeyDown = (event: ReactKeyboardEvent<HTMLTextAreaElement>) => {
    if (event.key !== 'Enter' || event.shiftKey || event.nativeEvent.isComposing || event.keyCode === 229) return
    event.preventDefault()
    submit()
  }
  const onRootKeyDown = (event: ReactKeyboardEvent<HTMLDivElement>) => {
    if (!floating || !shown || event.key !== 'Escape' || event.nativeEvent.isComposing) return
    event.stopPropagation()
    close()
  }

  const promptFocused = useRef(false)
  const promptStarted = useRef(false)
  const shownPrompt = useRef(prompt)
  useEffect(() => {
    const previous = shownPrompt.current
    shownPrompt.current = prompt
    if (prompt === previous) return
    const lostFocus = previous !== null && promptFocused.current && !promptStarted.current
    promptFocused.current = false
    promptStarted.current = false
    if (!lostFocus || !shown) return
    const doc = inputRef.current?.ownerDocument
    const active = doc?.activeElement ?? null
    if (active === null || active === doc?.body) inputRef.current?.focus()
  }, [prompt, shown])

  const titleId = useId()
  const panelId = useId()

  const body: ReactNode = (
    <>
      <div className="ov-assistant-header">
        {floating ? null : <Pencil state={pencil} size={32} />}
        <h2 id={titleId} className="ov-assistant-title">
          {title}
        </h2>
        {floating ? (
          <button type="button" className="ov-assistant-button" data-variant="ghost" aria-label="Close" onClick={close}>
            ×
          </button>
        ) : null}
      </div>
      <div ref={logRef} className="ov-assistant-log" role="log" aria-live="polite" aria-label="Conversation" onScroll={onLogScroll}>
        {messages.map((message, index) => (
          <Message key={index} message={message} />
        ))}
        {prompt ? (
          <Prompt
            prompt={prompt}
            onStart={() => {
              promptStarted.current = true
            }}
            onStartFailed={() => {
              const doc = inputRef.current?.ownerDocument
              const active = doc?.activeElement ?? null
              if (active === null || active === doc?.body) inputRef.current?.focus()
            }}
            onFocusChange={(focused) => {
              promptFocused.current = focused
            }}
          />
        ) : null}
      </div>
      <div className="ov-assistant-composer">
        <textarea
          ref={inputRef}
          className="ov-assistant-input"
          rows={2}
          value={draft}
          placeholder={placeholder}
          aria-label={`Message to ${title}`}
          onChange={(event) => {
            setDraft(event.target.value)
            session?.setTyping(event.target.value.length > 0)
          }}
          onFocus={() => session?.setTyping(draft.length > 0)}
          onBlur={() => session?.setTyping(false)}
          onKeyDown={onInputKeyDown}
        />
        <button
          type="button"
          className="ov-assistant-button"
          data-variant={running ? undefined : 'primary'}
          onClick={running ? () => session?.stop() : submit}
        >
          {running ? 'Stop' : 'Send'}
        </button>
      </div>
    </>
  )

  const callout =
    session && showLayer ? (
      <ShowCallout
        session={session}
        layer={showLayer}
        messages={messages}
        pencil={pencil}
        running={running}
        title={title}
        placeholder={placeholder}
        theme={themeValue}
        accent={accent}
      />
    ) : null

  const rootClass = ['ov-assistant', 'ov-assistant-root', floating ? 'ov-assistant-floating' : 'ov-assistant-docked', className].filter(Boolean).join(' ')

  return (
    <div ref={rootRef} className={rootClass} data-ov-theme-root="" data-ov-theme={themeValue} data-ov-accent={accent.key} style={accent.style} onKeyDown={onRootKeyDown}>
      {callout}
      {floating ? (
        showLayer ? null : (
        <>
          <button
            ref={launcherRef}
            type="button"
            className="ov-assistant-launcher"
            aria-expanded={shown}
            aria-controls={shown ? panelId : undefined}
            onClick={() => setOpen(!shown)}
          >
            <Pencil state={pencil} />
          </button>
          {shown ? (
            <div ref={keepPopover} id={panelId} role="dialog" aria-labelledby={titleId} className="ov-assistant-popover">
              <FocusWatch within={popoverRef} report={noteFocus} />
              <div className="ov-assistant-panel">{body}</div>
            </div>
          ) : null}
        </>
        )
      ) : (
        <section aria-labelledby={titleId} className="ov-assistant-panel">
          {body}
        </section>
      )}
    </div>
  )
}
