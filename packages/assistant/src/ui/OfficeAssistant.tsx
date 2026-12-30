import { useCallback, useEffect, useId, useMemo, useRef, useState, useSyncExternalStore } from 'react'
import type { FocusEvent, KeyboardEvent as ReactKeyboardEvent, ReactNode } from 'react'
import type { OfficeViewerHandle } from 'officeview'
import type { DocumentToolsLimits } from '../types'
import { keepClear } from './clearance'
import { useAssistantWords, useWords, WordsContext, type Follow } from './i18n/react'
import type { AssistantMessages } from './i18n/types'
import { Pencil } from './Pencil'
import type { PencilState } from './pencilState'
import { createAssistantSession, type AssistantSession, type InShow, type SlideshowPrompt } from './session'
import { ShowCallout } from './ShowCallout'
import { DOCUMENT_CHANGED_TEXT, noticeText, STOPPED_TEXT, StepLine } from './StepLine'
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
  /** The assistant's own theme. Without it, the nearest ancestor's `data-ov-theme`, else the theme of the viewer beside it, else `system`. */
  theme?: AssistantTheme
  /**
   * The assistant's own accent: one of the viewer's accent names, or `custom` with `customAccent`. Without it, the
   * accent of the nearest ancestor that has one, else of the viewer beside it (the reader's own choice included).
   */
  accent?: string
  /** The colour for `accent="custom"`, as `#RRGGBB`. */
  customAccent?: string
  /**
   * The language of the assistant's own text, as a BCP 47 tag: 'en-US' (default), 'en-GB', 'zh-CN', 'zh-TW', 'zh-HK',
   * 'ja', 'ko', 'de' or 'es', or a tag near one of them. Without it, the language of the viewer the assistant is in,
   * else of the viewer beside it. The agent's replies and what the tools give the model are not translated.
   */
  locale?: string
  /** The host's own text for some messages, by id, used before the language's. Keep the object the same between renders (`useMemo`). */
  messages?: Partial<AssistantMessages>
  /** The heading. Default: "Assistant", in the assistant's language. */
  title?: string
  /** The input's placeholder. Default: "Ask about this document", in the assistant's language. */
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

/**
 * The element whose `attr` the assistant follows: the nearest ancestor that carries it (an assistant mounted inside a
 * viewer or a themed container), else the viewer beside it, which is the nearest viewer root under any ancestor.
 * A viewer's wrapper carries `data-ov-instance`; the assistant's own theme roots do not.
 */
function followed(node: Element, attr: string): HTMLElement | null {
  const above = node.parentElement?.closest<HTMLElement>(`[${attr}]`)
  if (above) return above
  for (let p = node.parentElement; p; p = p.parentElement) {
    const beside = p.querySelector<HTMLElement>(`[data-ov-theme-root][data-ov-instance][${attr}]`)
    if (beside) return beside
  }
  return null
}

/**
 * Runs `read` with the element `followed` finds now, and again whenever that element's `attrs` change or the page's
 * tree changes which element it is (a viewer that mounts later, or is replaced).
 */
function follow(node: Element, attr: string, attrs: string[], read: (host: HTMLElement | null) => void): () => void {
  let host: HTMLElement | null = null
  const watch = typeof MutationObserver === 'function' ? new MutationObserver(() => read(host)) : null
  const find = () => {
    // A followed element that is still in the page stays the one: the search runs only while there is none.
    if (host?.isConnected) return
    host = followed(node, attr)
    watch?.disconnect()
    if (host) watch?.observe(host, { attributes: true, attributeFilter: attrs })
    read(host)
  }
  find()
  const tree = typeof MutationObserver === 'function' ? new MutationObserver(find) : null
  tree?.observe(node.ownerDocument.body, { childList: true, subtree: true })
  return () => { watch?.disconnect(); tree?.disconnect() }
}

/** Follows the theme of the nearest themed ancestor, else of the viewer beside the assistant, while `own` is unset. */
function useInheritedTheme(node: { readonly current: Element | null }, own: AssistantTheme | undefined): AssistantTheme | undefined {
  const [inherited, setInherited] = useState<AssistantTheme | undefined>(undefined)
  useClientLayoutEffect(() => {
    const el = node.current
    if (own !== undefined || !el) return undefined
    return follow(el, 'data-ov-theme', ['data-ov-theme'], (host) => {
      const value = host?.getAttribute('data-ov-theme') ?? undefined
      setInherited(value !== undefined && THEMES.includes(value) ? (value as AssistantTheme) : undefined)
    })
  }, [node, own])
  return own ?? inherited
}

/** The accent an assistant shows: its key and, for a custom accent, its inline tiers. */
export interface InheritedAccent { readonly key?: string; readonly style?: Record<string, string> }
const ACCENT_VARS = ['--ov-accent', '--ov-accent-signal'] as const
const NO_ACCENT: InheritedAccent = {}

/**
 * The assistant's accent: its own `accent` prop, else the accent of the nearest ancestor that has one, else that of
 * the viewer beside it (what the reader picked in its Appearance popover included). The assistant is its own theme
 * root, so without this it would always draw the default accent.
 */
function useInheritedAccent(node: { readonly current: Element | null }, own: string | undefined, ownCustom: string | undefined): InheritedAccent {
  const [accent, setAccent] = useState<InheritedAccent>(NO_ACCENT)
  useClientLayoutEffect(() => {
    const el = node.current
    if (own !== undefined || !el) return undefined
    return follow(el, 'data-ov-accent', ['data-ov-accent', 'style'], (host) => {
      const key = host?.getAttribute('data-ov-accent') ?? undefined
      const style: Record<string, string> = {}
      if (host) for (const name of ACCENT_VARS) { const value = host.style.getPropertyValue(name); if (value) style[name] = value }
      setAccent((was) => (was.key === key && JSON.stringify(was.style ?? {}) === JSON.stringify(style) ? was : { ...(key ? { key } : {}), ...(Object.keys(style).length ? { style } : {}) }))
    })
  }, [node, own])
  return useMemo(() => (own === undefined ? accent : { key: own, ...(own === 'custom' && ownCustom ? { style: { '--ov-accent': ownCustom } } : {}) }), [own, ownCustom, accent])
}

/** Follows the language of the viewer: an element with `data-ov-instance`, so a themed container around both is passed over. */
function useViewerLanguage(node: { readonly current: Element | null }): Follow {
  return useCallback((read) => {
    const el = node.current
    return el ? follow(el, 'data-ov-instance', ['data-ov-locale'], (host) => read(host ? (host.getAttribute('data-ov-locale') ?? undefined) : null)) : undefined
  }, [node])
}

function Message({ message }: { message: SessionMessage }) {
  const { t, tag } = useWords()
  // What the reader and the agent wrote can be in any language.
  const unknown = tag && ''
  if (message.role === 'user') return <div className="ov-assistant-user" lang={unknown}>{message.text}</div>
  if (message.role === 'event') {
    return (
      <div className="ov-assistant-divider">
        <span>{t('ui.documentChanged')}</span>
      </div>
    )
  }
  return (
    <div className="ov-assistant-reply" data-status={message.status}>
      {message.parts.map((part, index) =>
        part.type === 'text' ? (
          <p key={index} className="ov-assistant-text" lang={unknown}>
            {part.text}
          </p>
        ) : (
          <StepLine key={index} part={part} />
        ),
      )}
      {message.notice !== undefined ? <p className="ov-assistant-notice">{noticeText(t, message.notice)}</p> : null}
      {message.status === 'stopped' ? <p className="ov-assistant-notice">{t('ui.stopped')}</p> : null}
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
  const { t } = useWords()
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
      <p className="ov-assistant-prompt-text">{prompt.slide > 1 ? t('ui.askStartAt', { n: prompt.slide }) : t('ui.askStart')}</p>
      <button type="button" className="ov-assistant-button" data-variant="primary" onClick={start}>
        {t('ui.start')}
      </button>
      <button type="button" className="ov-assistant-button" onClick={() => prompt.dismiss()}>
        {t('ui.notNow')}
      </button>
    </div>
  )
}

/** The assistant beside the viewer: a pencil that opens a chat popover, or a docked panel. */
export function OfficeAssistant(props: OfficeAssistantProps) {
  const { viewer, agent, placement = 'floating', theme, locale, limits, onError, open, onOpenChange, className } = props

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
  const accent = useInheritedAccent(rootRef, props.accent, props.customAccent)
  const words = useAssistantWords(locale, props.messages, useViewerLanguage(rootRef))
  const { t, tag } = words
  const title = props.title ?? t('ui.title')
  const placeholder = props.placeholder ?? t('ui.placeholder')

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

  const hasButton = floating && showLayer === null
  useClientLayoutEffect(() => {
    const root = rootRef.current
    const button = launcherRef.current
    if (!hasButton || !root || !button) return undefined
    return keepClear(root, button, () => followed(root, 'data-ov-instance'))
  }, [hasButton])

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
        {floating ? null : <Pencil state={pencil} size={32} label={t(`pencil.${pencil}`)} />}
        <h2 id={titleId} className="ov-assistant-title" lang={tag && props.title !== undefined ? '' : undefined}>
          {title}
        </h2>
        {floating ? (
          <button type="button" className="ov-assistant-button" data-variant="ghost" aria-label={t('ui.close')} onClick={close}>
            ×
          </button>
        ) : null}
      </div>
      <div ref={logRef} className="ov-assistant-log" role="log" aria-live="polite" aria-label={t('ui.conversation')} onScroll={onLogScroll}>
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
          aria-label={t('ui.messageTo', { title })}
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
          {running ? t('ui.stop') : t('ui.send')}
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
        titleLang={tag && props.title !== undefined ? '' : undefined}
        placeholder={placeholder}
        theme={themeValue}
        accent={accent}
      />
    ) : null

  const rootClass = ['ov-assistant', 'ov-assistant-root', floating ? 'ov-assistant-floating' : 'ov-assistant-docked', className].filter(Boolean).join(' ')

  return (
    <WordsContext.Provider value={words}>
    <div ref={rootRef} className={rootClass} lang={tag} data-ov-locale={tag} data-ov-theme-root="" data-ov-theme={themeValue} data-ov-accent={accent.key} style={accent.style} onKeyDown={onRootKeyDown}>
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
            <Pencil state={pencil} label={t(`pencil.${pencil}`)} />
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
    </WordsContext.Provider>
  )
}
