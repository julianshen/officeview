/**
 * <Pencil> and <OfficeAssistant> in jsdom (root vitest config). Fake viewers come from tests/fake.ts and helpers.ts;
 * agents are small async generators or async functions driven by deferreds.
 */
import { afterEach, describe, expect, it, vi } from 'vitest'
import { act, cleanup, fireEvent, render, screen, waitFor, within } from '@testing-library/react'
import { StrictMode, useState } from 'react'
import { renderToString } from 'react-dom/server'
import type { ViewerController } from 'officeview'
import { OfficeAssistant, Pencil, FAILED_NOTICE } from '../../src/ui/index'
import type { Agent, AgentTurn, PencilState } from '../../src/ui/index'
import { fakeViewer } from '../fake'
import { deckViewer, deferred, flush, motionSplit } from './helpers'

const STYLE = 'style[data-ov-assistant]'

afterEach(() => {
  cleanup()
  vi.restoreAllMocks()
  vi.unstubAllGlobals()
})

/** An agent that replies with fixed text chunks. */
function says(...chunks: string[]): Agent {
  return async function* () {
    for (const chunk of chunks) yield chunk
  }
}

async function mount(ui: React.ReactElement) {
  const result = render(ui)
  await act(async () => {
    await flush()
  })
  return result
}

function pencilButton(): HTMLElement {
  return screen.getByRole('button', { name: /^Assistant/ })
}

async function openPopover(): Promise<HTMLElement> {
  fireEvent.click(pencilButton())
  return screen.getByRole('dialog')
}

function textbox(): HTMLTextAreaElement {
  return screen.getByRole('textbox') as HTMLTextAreaElement
}

async function send(text: string) {
  fireEvent.change(textbox(), { target: { value: text } })
  fireEvent.keyDown(textbox(), { key: 'Enter' })
  await act(async () => {
    await flush()
  })
}

describe('Pencil', () => {
  const names: Record<PencilState, string> = {
    idle: 'Assistant',
    listening: 'Assistant is listening',
    thinking: 'Assistant is thinking',
    working: 'Assistant is working',
    pointing: 'Assistant is pointing at something',
    done: 'Assistant is done',
    unsure: 'Assistant is unsure',
  }
  for (const [state, name] of Object.entries(names) as [PencilState, string][]) {
    it(`renders an image named "${name}" for ${state}`, () => {
      render(<Pencil state={state} />)
      expect(screen.getByRole('img', { name })).toBeTruthy()
    })
  }
})

describe('floating placement', () => {
  it('opens a dialog with the title, a polite log and a labelled textarea, and focuses the textarea', async () => {
    const v = fakeViewer()
    await mount(<OfficeAssistant viewer={v.ref} agent={says('hi')} title="Helper" />)
    const button = pencilButton()
    expect(button.getAttribute('aria-expanded')).toBe('false')
    expect(screen.queryByRole('dialog')).toBeNull()
    const dialog = await openPopover()
    expect(button.getAttribute('aria-expanded')).toBe('true')
    expect(dialog.getAttribute('aria-labelledby')).toBeTruthy()
    expect(within(dialog).getByRole('heading', { name: 'Helper' })).toBeTruthy()
    const log = within(dialog).getByRole('log')
    expect(log.getAttribute('aria-live')).toBe('polite')
    const input = within(dialog).getByRole('textbox')
    expect(input.tagName).toBe('TEXTAREA')
    expect(input.getAttribute('aria-label') ?? input.getAttribute('aria-labelledby')).toBeTruthy()
    expect(document.activeElement).toBe(input)
  })

  it('Enter sends, Shift+Enter does not, and Esc closes and returns focus to the pencil', async () => {
    const turns: string[] = []
    const agent: Agent = async ({ message }) => {
      turns.push(message)
      return 'ok'
    }
    await mount(<OfficeAssistant viewer={fakeViewer().ref} agent={agent} />)
    await openPopover()
    fireEvent.change(textbox(), { target: { value: 'line one' } })
    const shifted = fireEvent.keyDown(textbox(), { key: 'Enter', shiftKey: true })
    expect(shifted).toBe(true)
    expect(turns).toEqual([])
    fireEvent.keyDown(textbox(), { key: 'Enter' })
    await act(async () => {
      await flush()
    })
    expect(turns).toEqual(['line one'])
    expect(textbox().value).toBe('')
    fireEvent.keyDown(textbox(), { key: 'Escape' })
    expect(screen.queryByRole('dialog')).toBeNull()
    expect(document.activeElement).toBe(pencilButton())
    expect(pencilButton().getAttribute('aria-expanded')).toBe('false')
  })

  it('Esc on the pencil button closes the open popover', async () => {
    await mount(<OfficeAssistant viewer={fakeViewer().ref} agent={says('a')} />)
    await openPopover()
    pencilButton().focus()
    fireEvent.keyDown(pencilButton(), { key: 'Escape' })
    expect(screen.queryByRole('dialog')).toBeNull()
    expect(document.activeElement).toBe(pencilButton())
  })

  it('does not send while an IME composition is under way', async () => {
    const turns: string[] = []
    await mount(<OfficeAssistant viewer={fakeViewer().ref} agent={async ({ message }) => (turns.push(message), 'ok')} />)
    await openPopover()
    fireEvent.change(textbox(), { target: { value: 'こんにちは' } })
    fireEvent.keyDown(textbox(), { key: 'Enter', isComposing: true })
    await act(async () => {
      await flush()
    })
    expect(turns).toEqual([])
  })
})

describe('turn rendering', () => {
  it('shows the user message, streamed text, step lines running then done, and Stop while running', async () => {
    const search = deferred<unknown>()
    const v = fakeViewer({ search: () => search.promise as ReturnType<ViewerController['search']> })
    const resume = deferred<void>()
    const agent: Agent = async function* ({ tools }) {
      yield 'Let me look.'
      await tools.run('search', { query: 'fox' })
      await resume.promise
      yield ' Found it.'
    }
    await mount(<OfficeAssistant viewer={v.ref} agent={agent} />)
    const dialog = await openPopover()
    await send('where is the fox?')
    const log = within(dialog).getByRole('log')
    expect(within(log).getByText('where is the fox?')).toBeTruthy()
    expect(within(log).getByText('Let me look.')).toBeTruthy()
    expect(within(log).getByText("Searching for 'fox'…")).toBeTruthy()
    expect(within(dialog).getByRole('button', { name: 'Stop' })).toBeTruthy()
    expect(within(dialog).queryByRole('button', { name: 'Send' })).toBeNull()
    await act(async () => {
      search.resolve({ query: 'fox', total: 1, matches: [{ page: 0, snippet: 'fox' }] })
      await flush()
    })
    expect(within(log).queryByText("Searching for 'fox'…")).toBeNull()
    expect(within(log).getByText("1 match for 'fox'")).toBeTruthy()
    await act(async () => {
      resume.resolve()
      await flush()
    })
    expect(within(log).getByText('Found it.')).toBeTruthy()
    expect(within(dialog).queryByRole('button', { name: 'Stop' })).toBeNull()
    expect(within(dialog).getByRole('button', { name: 'Send' })).toBeTruthy()
  })

  it('Stop ends the turn and the Stop button goes away', async () => {
    const never = deferred<void>()
    const agent: Agent = async function* () {
      yield 'Working on it'
      await never.promise
      yield 'late text'
    }
    await mount(<OfficeAssistant viewer={fakeViewer().ref} agent={agent} />)
    const dialog = await openPopover()
    await send('go')
    const stop = within(dialog).getByRole('button', { name: 'Stop' })
    fireEvent.click(stop)
    await act(async () => {
      never.resolve()
      await flush()
    })
    expect(within(dialog).queryByRole('button', { name: 'Stop' })).toBeNull()
    expect(within(dialog).getByRole('button', { name: 'Send' })).toBeTruthy()
    expect(within(dialog).queryByText(/late text/)).toBeNull()
  })

  it('shows the document-changed divider', async () => {
    const a = fakeViewer()
    const b = fakeViewer()
    await mount(<OfficeAssistant viewer={a.ref} agent={says('one')} />)
    const dialog = await openPopover()
    await send('first')
    await act(async () => {
      a.swapTo(b)
      await flush()
    })
    expect(within(dialog).getByText('A different document is open now')).toBeTruthy()
  })
})

describe('slideshow prompt', () => {
  function startingAgent(result: { answer?: unknown }): Agent {
    return async ({ tools }) => {
      result.answer = await tools.run('slideshow', { action: 'start', slide: 3 })
      return 'Enjoy.'
    }
  }

  it('shows Start slideshow and Not now, and Start calls present inside the click', async () => {
    const v = deckViewer({ presentFrom: (page) => page })
    const result: { answer?: unknown } = {}
    await mount(<OfficeAssistant viewer={v.ref} agent={startingAgent(result)} />)
    const dialog = await openPopover()
    await send('present it')
    const start = within(dialog).getByRole('button', { name: 'Start slideshow' })
    expect(within(dialog).getByRole('button', { name: 'Not now' })).toBeTruthy()
    expect(v.presents).toEqual([])
    fireEvent.click(start)
    expect(v.presents).toEqual([{ opts: { from: 2 } }])
    await act(async () => {
      await flush()
    })
    expect(within(dialog).queryByRole('button', { name: 'Start slideshow' })).toBeNull()
  })

  it('Not now dismisses the prompt', async () => {
    const v = deckViewer()
    const result: { answer?: unknown } = {}
    await mount(<OfficeAssistant viewer={v.ref} agent={startingAgent(result)} />)
    const dialog = await openPopover()
    await send('present it')
    fireEvent.click(within(dialog).getByRole('button', { name: 'Not now' }))
    await act(async () => {
      await flush()
    })
    expect(within(dialog).queryByRole('button', { name: 'Start slideshow' })).toBeNull()
    expect(v.presents).toEqual([])
  })

  it('focus moves to the textarea when the focused prompt goes, so Esc still closes the popover', async () => {
    const v = deckViewer()
    const result: { answer?: unknown } = {}
    await mount(<OfficeAssistant viewer={v.ref} agent={startingAgent(result)} />)
    const dialog = await openPopover()
    await send('present it')
    const notNow = within(dialog).getByRole('button', { name: 'Not now' })
    notNow.focus()
    expect(document.activeElement).toBe(notNow)
    fireEvent.click(notNow)
    await act(async () => {
      await flush()
    })
    expect(document.activeElement).toBe(textbox())
    fireEvent.keyDown(document.activeElement as Element, { key: 'Escape' })
    expect(screen.queryByRole('dialog')).toBeNull()
    expect(document.activeElement).toBe(pencilButton())
  })

  it('the buttons go when the hook signal aborts', async () => {
    const v = deckViewer()
    const result: { answer?: unknown } = {}
    await mount(<OfficeAssistant viewer={v.ref} agent={startingAgent(result)} limits={{ slideshowStartMs: 400 }} />)
    const dialog = await openPopover()
    await send('present it')
    expect(within(dialog).getByRole('button', { name: 'Start slideshow' })).toBeTruthy()
    await waitFor(() => expect(within(dialog).queryByRole('button', { name: 'Start slideshow' })).toBeNull(), { timeout: 3000 })
    expect(within(dialog).queryByRole('button', { name: 'Not now' })).toBeNull()
    expect(v.presents).toEqual([])
  })
})

describe('placement and theming', () => {
  it('docked renders the panel without the floating pencil button', async () => {
    await mount(<OfficeAssistant viewer={fakeViewer().ref} agent={says('hi')} placement="docked" />)
    expect(screen.queryByRole('button', { name: /^Assistant/ })).toBeNull()
    expect(screen.queryByRole('dialog')).toBeNull()
    const panel = screen.getByRole('region', { name: 'Assistant' })
    expect(within(panel).getByRole('log')).toBeTruthy()
    expect(within(panel).getByRole('textbox')).toBeTruthy()
  })

  it('injects the stylesheet once for two assistants and removes it after the last unmounts', async () => {
    const first = await mount(<OfficeAssistant viewer={fakeViewer().ref} agent={says('a')} />)
    const second = await mount(<OfficeAssistant viewer={fakeViewer().ref} agent={says('b')} placement="docked" />)
    const styles = document.head.querySelectorAll(STYLE)
    expect(styles.length).toBe(1)
    expect(styles[0].textContent).toContain('.ov-assistant')
    first.unmount()
    expect(document.head.querySelectorAll(STYLE).length).toBe(1)
    second.unmount()
    expect(document.head.querySelectorAll(STYLE).length).toBe(0)
  })

  it('scopes every stylesheet rule under .ov-assistant', async () => {
    await mount(<OfficeAssistant viewer={fakeViewer().ref} agent={says('a')} />)
    const sheet = (document.head.querySelector(STYLE) as HTMLStyleElement).sheet as CSSStyleSheet
    const selectors: string[] = []
    const walk = (rules: CSSRuleList) => {
      for (const rule of [...rules]) {
        if (rule instanceof CSSStyleRule) selectors.push(...rule.selectorText.split(','))
        else if ('cssRules' in rule && !(rule instanceof CSSKeyframesRule)) walk((rule as CSSGroupingRule).cssRules)
      }
    }
    walk(sheet.cssRules)
    expect(selectors.length).toBeGreaterThan(5)
    for (const selector of selectors) expect(selector.trim()).toMatch(/^\.ov-assistant/)
  })

  it('carries data-ov-theme from the nearest themed ancestor when no theme is given', async () => {
    const { container } = await mount(
      <div data-ov-theme="dark">
        <OfficeAssistant viewer={fakeViewer().ref} agent={says('a')} />
      </div>,
    )
    const root = container.querySelector('.ov-assistant') as HTMLElement
    expect(root.hasAttribute('data-ov-theme-root')).toBe(true)
    expect(root.getAttribute('data-ov-theme')).toBe('dark')
  })

  it('carries the accent of the nearest ancestor that has one, a custom accent’s inline tiers included, and none otherwise', async () => {
    const { container } = await mount(
      <div>
        <div data-ov-theme="dark" data-ov-accent="custom" style={{ ['--ov-accent' as string]: '#336699', ['--ov-accent-signal' as string]: '#88aacc' }}>
          <OfficeAssistant className="inside" viewer={fakeViewer().ref} agent={says('a')} />
        </div>
        <OfficeAssistant className="outside" viewer={fakeViewer().ref} agent={says('a')} />
      </div>,
    )
    const inside = container.querySelector('.ov-assistant.inside') as HTMLElement
    expect(inside.getAttribute('data-ov-accent')).toBe('custom')
    expect([inside.style.getPropertyValue('--ov-accent'), inside.style.getPropertyValue('--ov-accent-signal')]).toEqual(['#336699', '#88aacc'])
    const outside = container.querySelector('.ov-assistant.outside') as HTMLElement
    expect(outside.hasAttribute('data-ov-accent')).toBe(false)
    expect(outside.style.getPropertyValue('--ov-accent')).toBe('')
  })

  it('beside a viewer (no themed ancestor) it follows that viewer’s theme and accent, and what the reader changes there', async () => {
    const { container } = await mount(
      <div className="layout">
        <div className="viewer" data-ov-theme-root="" data-ov-instance="v1" data-ov-theme="system" data-ov-accent="red" />
        <aside><OfficeAssistant viewer={fakeViewer().ref} agent={says('a')} /></aside>
      </div>,
    )
    const root = container.querySelector('.ov-assistant') as HTMLElement
    const viewer = container.querySelector('.viewer') as HTMLElement
    expect([root.getAttribute('data-ov-theme'), root.getAttribute('data-ov-accent')]).toEqual(['system', 'red'])
    // the reader picks Dark and a custom colour in the viewer's Appearance popover
    await act(async () => {
      viewer.setAttribute('data-ov-theme', 'dark')
      viewer.setAttribute('data-ov-accent', 'custom')
      viewer.style.setProperty('--ov-accent', '#336699')
      await Promise.resolve()
    })
    expect([root.getAttribute('data-ov-theme'), root.getAttribute('data-ov-accent'), root.style.getPropertyValue('--ov-accent')]).toEqual(['dark', 'custom', '#336699'])
    await act(async () => { viewer.setAttribute('data-ov-accent', 'blue'); viewer.style.removeProperty('--ov-accent'); await Promise.resolve() })
    expect([root.getAttribute('data-ov-accent'), root.style.getPropertyValue('--ov-accent')]).toEqual(['blue', ''])
  })

  it('a viewer that mounts after the assistant is followed once it is there', async () => {
    const { container } = await mount(<div className="layout"><aside><OfficeAssistant viewer={fakeViewer().ref} agent={says('a')} /></aside></div>)
    const root = container.querySelector('.ov-assistant') as HTMLElement
    expect(root.hasAttribute('data-ov-accent')).toBe(false)
    await act(async () => {
      const viewer = document.createElement('div')
      for (const [k, v] of Object.entries({ 'data-ov-theme-root': '', 'data-ov-instance': 'v2', 'data-ov-theme': 'dark', 'data-ov-accent': 'teal' })) viewer.setAttribute(k, v)
      container.querySelector('.layout')!.prepend(viewer)
      await Promise.resolve()
    })
    expect([root.getAttribute('data-ov-theme'), root.getAttribute('data-ov-accent')]).toEqual(['dark', 'teal'])
  })

  it('the accent prop wins over the viewer beside it and an ancestor; custom takes customAccent', async () => {
    const { container } = await mount(
      <div data-ov-accent="teal">
        <div data-ov-theme-root="" data-ov-instance="v1" data-ov-theme="dark" data-ov-accent="red" />
        <OfficeAssistant className="named" accent="blue" viewer={fakeViewer().ref} agent={says('a')} />
        <OfficeAssistant className="own" accent="custom" customAccent="#224466" viewer={fakeViewer().ref} agent={says('a')} />
      </div>,
    )
    const named = container.querySelector('.ov-assistant.named') as HTMLElement
    expect([named.getAttribute('data-ov-accent'), named.style.getPropertyValue('--ov-accent')]).toEqual(['blue', ''])
    const own = container.querySelector('.ov-assistant.own') as HTMLElement
    expect([own.getAttribute('data-ov-accent'), own.style.getPropertyValue('--ov-accent')]).toEqual(['custom', '#224466'])
  })

  it('defaults to system and lets the theme prop win over an ancestor', async () => {
    const { container } = await mount(
      <>
        <OfficeAssistant viewer={fakeViewer().ref} agent={says('a')} className="plain" />
        <div data-ov-theme="dark">
          <OfficeAssistant viewer={fakeViewer().ref} agent={says('a')} theme="light" className="light" />
        </div>
      </>,
    )
    expect(container.querySelector('.ov-assistant.plain')?.getAttribute('data-ov-theme')).toBe('system')
    expect(container.querySelector('.ov-assistant.light')?.getAttribute('data-ov-theme')).toBe('light')
  })

  it('beside a dark viewer, theme="dark" makes the assistant its own dark theme root', async () => {
    const { container } = await mount(
      <div style={{ position: 'relative' }}>
        <div data-ov-theme-root="" data-ov-theme="dark" className="viewer" />
        <OfficeAssistant viewer={fakeViewer().ref} agent={says('a')} theme="dark" />
      </div>,
    )
    const root = container.querySelector('.ov-assistant') as HTMLElement
    expect(root.hasAttribute('data-ov-theme-root')).toBe(true)
    expect(root.getAttribute('data-ov-theme')).toBe('dark')
    expect(root.contains(pencilButton())).toBe(true)
  })
})

describe('lifetime', () => {
  it('unmount disposes the session', async () => {
    const v = fakeViewer()
    const { unmount } = await mount(<OfficeAssistant viewer={v.ref} agent={says('a')} />)
    expect(v.listening()).toBe(1)
    unmount()
    expect(v.listening()).toBe(0)
  })

  it('changing viewer recreates the tools and disposes the old ones', async () => {
    const a = fakeViewer()
    const b = fakeViewer()
    const agent: Agent = async ({ tools }) => {
      await tools.run('get_outline', {})
      return 'read'
    }
    const { rerender } = await mount(<OfficeAssistant viewer={a.ref} agent={agent} />)
    await openPopover()
    await send('outline please')
    expect(a.calls.outline.length).toBe(1)
    expect(a.listening()).toBeGreaterThan(0)
    rerender(<OfficeAssistant viewer={b.ref} agent={agent} />)
    await act(async () => {
      await flush()
    })
    expect(a.listening()).toBe(0)
    expect(b.listening()).toBeGreaterThan(0)
    await send('again')
    expect(b.calls.outline.length).toBe(1)
    expect(a.calls.outline.length).toBe(1)
  })

  it('a new agent prop is used for the next turn without resetting the conversation', async () => {
    const v = fakeViewer()
    const { rerender } = await mount(<OfficeAssistant viewer={v.ref} agent={says('first reply')} />)
    const dialog = await openPopover()
    await send('one')
    rerender(<OfficeAssistant viewer={v.ref} agent={says('second reply')} />)
    await send('two')
    expect(within(dialog).getByText('first reply')).toBeTruthy()
    expect(within(dialog).getByText('second reply')).toBeTruthy()
    expect(v.acquired()).toBe(3)
  })

  it('a new but equal inline limits object does not recreate the session', async () => {
    const v = fakeViewer()
    const { rerender } = await mount(<OfficeAssistant viewer={v.ref} agent={says('a')} limits={{ textChars: 500, cells: 20 }} />)
    const before = v.acquired()
    expect(before).toBe(1)
    rerender(<OfficeAssistant viewer={v.ref} agent={says('a')} limits={{ cells: 20, textChars: 500 }} />)
    await act(async () => {
      await flush()
    })
    expect(v.acquired()).toBe(before)
    rerender(<OfficeAssistant viewer={v.ref} agent={says('a')} limits={{ cells: 21, textChars: 500 }} />)
    await act(async () => {
      await flush()
    })
    expect(v.acquired()).toBe(before + 1)
  })
})

describe('reduced motion', () => {
  it('every animation and transition in the injected stylesheet sits inside the no-preference media block', async () => {
    const search = deferred<unknown>()
    const v = fakeViewer({ search: () => search.promise as ReturnType<ViewerController['search']> })
    const agent: Agent = async ({ tools }) => {
      await tools.run('search', { query: 'x' })
      return 'ok'
    }
    await mount(<OfficeAssistant viewer={v.ref} agent={agent} />)
    await openPopover()
    await send('find x')
    expect(screen.getByRole('img', { name: 'Assistant is working' })).toBeTruthy()
    const injected = [...document.head.querySelectorAll(STYLE)].map((style) => style.textContent ?? '').join('\n')
    const { still, motion } = motionSplit(injected)
    expect(still).not.toMatch(/\banimation(-[a-z-]+)?\s*:/)
    expect(still).not.toMatch(/\btransition(-[a-z-]+)?\s*:/)
    expect(motion).toMatch(/\[data-state=working\] \.pencil-core \{[^}]*animation:/)
  })
})

describe('errors', () => {
  it('shows the generic notice, passes the error to onError, and never shows the thrown text', async () => {
    const onError = vi.fn()
    const agent: Agent = async () => {
      throw new Error('provider said: key sk-secret-123 is invalid')
    }
    const { container } = await mount(<OfficeAssistant viewer={fakeViewer().ref} agent={agent} onError={onError} />)
    const dialog = await openPopover()
    await send('hello')
    expect(within(dialog).getByText(FAILED_NOTICE)).toBeTruthy()
    expect(onError).toHaveBeenCalledTimes(1)
    expect(String(onError.mock.calls[0][0])).toContain('sk-secret-123')
    expect(container.textContent).not.toContain('sk-secret')
    expect(document.body.textContent).not.toContain('sk-secret')
  })
})

describe('controlled open', () => {
  it('follows the open prop and reports changes through onOpenChange', async () => {
    const onOpenChange = vi.fn()
    const { rerender } = await mount(<OfficeAssistant viewer={fakeViewer().ref} agent={says('a')} open={false} onOpenChange={onOpenChange} />)
    fireEvent.click(pencilButton())
    expect(onOpenChange).toHaveBeenLastCalledWith(true)
    expect(screen.queryByRole('dialog')).toBeNull()
    rerender(<OfficeAssistant viewer={fakeViewer().ref} agent={says('a')} open onOpenChange={onOpenChange} />)
    expect(screen.getByRole('dialog')).toBeTruthy()
    fireEvent.keyDown(screen.getByRole('dialog'), { key: 'Escape' })
    expect(onOpenChange).toHaveBeenLastCalledWith(false)
    expect(screen.getByRole('dialog')).toBeTruthy()
  })

  it('works with a parent that owns the state', async () => {
    function Host() {
      const [open, setOpen] = useState(false)
      return (
        <>
          <span data-testid="state">{open ? 'open' : 'closed'}</span>
          <OfficeAssistant viewer={fakeViewer().ref} agent={says('a')} open={open} onOpenChange={setOpen} />
        </>
      )
    }
    await mount(<Host />)
    fireEvent.click(pencilButton())
    expect(screen.getByTestId('state').textContent).toBe('open')
    expect(document.activeElement).toBe(textbox())
    fireEvent.keyDown(textbox(), { key: 'Escape' })
    expect(screen.getByTestId('state').textContent).toBe('closed')
    expect(document.activeElement).toBe(pencilButton())
  })
})

describe('plain text', () => {
  it('renders markup and URLs in a reply as text', async () => {
    const reply = 'Look <img src=x onerror="alert(1)"> at https://example.com/x and **bold**'
    const { container } = await mount(<OfficeAssistant viewer={fakeViewer().ref} agent={says(reply)} />)
    const dialog = await openPopover()
    await send('hi')
    const log = within(dialog).getByRole('log')
    expect(log.textContent).toContain(reply)
    expect(container.querySelector('img')).toBeNull()
    expect(container.querySelector('a')).toBeNull()
    expect(container.querySelector('strong, b')).toBeNull()
  })
})

describe('StrictMode', () => {
  it('the mount, unmount, mount cycle leaves a working session', async () => {
    const v = fakeViewer()
    const turns: AgentTurn[] = []
    const agent: Agent = async (turn) => {
      turns.push(turn)
      return 'strict ok'
    }
    await mount(
      <StrictMode>
        <OfficeAssistant viewer={v.ref} agent={agent} />
      </StrictMode>,
    )
    expect(document.head.querySelectorAll(STYLE).length).toBe(1)
    const dialog = await openPopover()
    await send('hello')
    expect(turns.length).toBe(1)
    expect(within(dialog).getByText('strict ok')).toBeTruthy()
    expect(v.listening()).toBe(1)
  })
})

describe('server rendering markup', () => {
  it('renderToString adds no stylesheet; mounting adds it', async () => {
    const html = renderToString(<OfficeAssistant viewer={{ current: null }} agent={says('a')} />)
    expect(html).toContain('data-ov-theme-root')
    expect(document.head.querySelector(STYLE)).toBeNull()
    await mount(<OfficeAssistant viewer={{ current: null }} agent={says('a')} />)
    expect(document.head.querySelector(STYLE)).not.toBeNull()
  })
})

describe('review follow-ups', () => {
  it('the pencil stops listening when the popover closes with text in the textarea', async () => {
    await mount(<OfficeAssistant viewer={fakeViewer().ref} agent={says('a')} />)
    await openPopover()
    fireEvent.change(textbox(), { target: { value: 'half a question' } })
    expect(screen.getByRole('img', { name: 'Assistant is listening' })).toBeTruthy()
    fireEvent.keyDown(textbox(), { key: 'Escape' })
    expect(screen.getByRole('button', { name: 'Assistant' })).toBe(pencilButton())
  })

  it('a host closing the popover while focus is inside it returns focus to the pencil', async () => {
    const { rerender } = await mount(<OfficeAssistant viewer={fakeViewer().ref} agent={says('a')} open />)
    textbox().focus()
    rerender(<OfficeAssistant viewer={fakeViewer().ref} agent={says('a')} open={false} />)
    expect(screen.queryByRole('dialog')).toBeNull()
    expect(document.activeElement).toBe(pencilButton())
  })

  it('a later host close does not pull focus after an ignored Esc', async () => {
    const outside = document.createElement('button')
    outside.textContent = 'elsewhere'
    document.body.appendChild(outside)
    try {
      const onOpenChange = vi.fn()
      const { rerender } = await mount(<OfficeAssistant viewer={fakeViewer().ref} agent={says('a')} open onOpenChange={onOpenChange} />)
      textbox().focus()
      fireEvent.keyDown(textbox(), { key: 'Escape' })
      expect(onOpenChange).toHaveBeenLastCalledWith(false)
      expect(screen.getByRole('dialog')).toBeTruthy()
      outside.focus()
      rerender(<OfficeAssistant viewer={fakeViewer().ref} agent={says('a')} open={false} onOpenChange={onOpenChange} />)
      expect(screen.queryByRole('dialog')).toBeNull()
      expect(document.activeElement).toBe(outside)
    } finally {
      outside.remove()
    }
  })

  function fakeScroll(log: HTMLElement, height: number, client: number, top: number) {
    let scrollTop = top
    Object.defineProperty(log, 'scrollHeight', { configurable: true, get: () => height })
    Object.defineProperty(log, 'clientHeight', { configurable: true, get: () => client })
    Object.defineProperty(log, 'scrollTop', { configurable: true, get: () => scrollTop, set: (value: number) => (scrollTop = value) })
    fireEvent.scroll(log)
  }

  it('keeps a scrolled-up log where it is when new content arrives', async () => {
    const gate = deferred<void>()
    await mount(<OfficeAssistant viewer={fakeViewer().ref} agent={async function* () {
      yield 'first'
      await gate.promise
      yield ' more'
    }} />)
    const dialog = await openPopover()
    await send('hello')
    const log = within(dialog).getByRole('log')
    fakeScroll(log, 1000, 200, 100)
    await act(async () => {
      gate.resolve()
      await flush()
    })
    expect(within(dialog).getByText('first more')).toBeTruthy()
    expect(log.scrollTop).toBe(100)
  })

  it('sending a message brings a scrolled-up log back to the bottom', async () => {
    await mount(<OfficeAssistant viewer={fakeViewer().ref} agent={says('reply')} />)
    const dialog = await openPopover()
    const log = within(dialog).getByRole('log')
    fakeScroll(log, 1000, 200, 100)
    await send('hello')
    expect(log.scrollTop).toBe(1000)
  })

  it('the Start slideshow prompt is scrolled into view even when the log is scrolled up', async () => {
    const gate = deferred<void>()
    const v = deckViewer()
    await mount(<OfficeAssistant viewer={v.ref} agent={async ({ tools }) => {
      await gate.promise
      await tools.run('slideshow', { action: 'start' })
      return ''
    }} />)
    const dialog = await openPopover()
    await send('present')
    const log = within(dialog).getByRole('log')
    fakeScroll(log, 1000, 200, 100)
    await act(async () => {
      gate.resolve()
      await flush()
    })
    expect(within(dialog).getByRole('button', { name: 'Start slideshow' })).toBeTruthy()
    expect(log.scrollTop).toBe(1000)
  })

  it('follows new content when the log is at the bottom', async () => {
    await mount(<OfficeAssistant viewer={fakeViewer().ref} agent={says('reply')} />)
    const dialog = await openPopover()
    const log = within(dialog).getByRole('log')
    fakeScroll(log, 1000, 200, 798)
    await send('hello')
    expect(log.scrollTop).toBe(1000)
  })

  it('two copies of the package share one stylesheet count', async () => {
    const first = await import('../../src/ui/styles')
    vi.resetModules()
    const second = await import('../../src/ui/styles')
    expect(second.retainStyles).not.toBe(first.retainStyles)
    first.retainStyles(document)
    second.retainStyles(document)
    expect(document.head.querySelectorAll(STYLE).length).toBe(1)
    second.releaseStyles(document)
    expect(document.head.querySelectorAll(STYLE).length).toBe(1)
    first.releaseStyles(document)
    expect(document.head.querySelectorAll(STYLE).length).toBe(0)
  })

  it('puts the pencil before the popover in tab order', async () => {
    const { container } = await mount(<OfficeAssistant viewer={fakeViewer().ref} agent={says('a')} />)
    const dialog = await openPopover()
    const focusable = [...container.querySelectorAll<HTMLElement>('button, textarea, [tabindex]')]
    expect(focusable[0]).toBe(pencilButton())
    expect(dialog.contains(focusable[1])).toBe(true)
    expect(pencilButton().compareDocumentPosition(dialog) & Node.DOCUMENT_POSITION_FOLLOWING).toBeTruthy()
  })
})

describe('fix round 1', () => {
  it('a placement flip floating → docked → floating does not pull focus to the pencil later', async () => {
    const outside = document.createElement('button')
    outside.textContent = 'elsewhere'
    document.body.appendChild(outside)
    try {
      const viewer = fakeViewer().ref
      const agent = says('a')
      const { rerender } = await mount(<OfficeAssistant viewer={viewer} agent={agent} open />)
      textbox().focus()
      rerender(<OfficeAssistant viewer={viewer} agent={agent} open placement="docked" />)
      await act(async () => {
        await flush()
      })
      outside.focus()
      rerender(<OfficeAssistant viewer={viewer} agent={agent} open={false} placement="docked" />)
      rerender(<OfficeAssistant viewer={viewer} agent={agent} open={false} />)
      await act(async () => {
        await flush()
      })
      expect(screen.queryByRole('dialog')).toBeNull()
      expect(document.activeElement).toBe(outside)
    } finally {
      outside.remove()
    }
  })

  it('a host that removed the stylesheet while assistants were mounted does not lose it under a newer one', async () => {
    const styles = await import('../../src/ui/styles')
    styles.retainStyles(document)
    document.head.querySelector(STYLE)!.remove()
    styles.retainStyles(document)
    expect(document.head.querySelectorAll(STYLE).length).toBe(1)
    styles.releaseStyles(document)
    expect(document.head.querySelectorAll(STYLE).length).toBe(1)
    styles.releaseStyles(document)
    expect(document.head.querySelectorAll(STYLE).length).toBe(0)
  })

  it('a prompt that appears while the popover is closed leaves it closed, with the pencil pointing', async () => {
    const v = deckViewer()
    const gate = deferred<void>()
    await mount(<OfficeAssistant viewer={v.ref} agent={async ({ tools }) => {
      await gate.promise
      await tools.run('slideshow', { action: 'start' })
      return ''
    }} />)
    await openPopover()
    await send('present')
    fireEvent.keyDown(textbox(), { key: 'Escape' })
    expect(screen.queryByRole('dialog')).toBeNull()
    await act(async () => {
      gate.resolve()
      await flush()
    })
    expect(screen.queryByRole('dialog')).toBeNull()
    expect(screen.getByRole('img', { name: 'Assistant is pointing at something' })).toBeTruthy()
  })

  for (const placement of ['floating', 'docked'] as const) {
    it(`a Start whose present() rejects returns focus to the input (${placement})`, async () => {
      const v = deckViewer()
      await mount(<OfficeAssistant viewer={v.ref} placement={placement} agent={async ({ tools }) => {
        await tools.run('slideshow', { action: 'start' })
        return ''
      }} />)
      if (placement === 'floating') await openPopover()
      await send('present')
      const start = screen.getByRole('button', { name: 'Start slideshow' })
      start.focus()
      fireEvent.click(start)
      expect(v.presents).toHaveLength(1)
      await act(async () => {
        v.present.reject(Object.assign(new Error('off'), { code: 'not-presentable' }))
        await flush()
      })
      expect(screen.queryByRole('button', { name: 'Start slideshow' })).toBeNull()
      expect(document.activeElement).toBe(textbox())
      fireEvent.keyDown(textbox(), { key: 'Escape' })
      if (placement === 'floating') expect(screen.queryByRole('dialog')).toBeNull()
    })
  }

  it('a declined "Not now" step reads as done, not as an error', async () => {
    const v = deckViewer()
    await mount(<OfficeAssistant viewer={v.ref} agent={async ({ tools }) => {
      await tools.run('slideshow', { action: 'start' })
      return ''
    }} />)
    const dialog = await openPopover()
    await send('present')
    fireEvent.click(within(dialog).getByRole('button', { name: 'Not now' }))
    await act(async () => {
      await flush()
    })
    const line = within(dialog).getByText('You chose not to start the slideshow').closest('.ov-assistant-step') as HTMLElement
    expect(line.getAttribute('data-outcome')).toBe('done')
    expect(line.querySelector('.ov-assistant-glyph')?.textContent).toBe('✓')
  })
})

describe('clear of the viewer\'s controls', () => {
  /** jsdom lays nothing out: elements get the box their `data-box` names, and the button follows its lift. */
  function layout() {
    vi.stubGlobal('ResizeObserver', class { observe() {} unobserve() {} disconnect() {} })
    vi.spyOn(Element.prototype, 'getBoundingClientRect').mockImplementation(function (this: Element) {
      if (this.classList.contains('ov-assistant-floating')) return new DOMRect(0, 0, 1300, 800)
      if (this.classList.contains('ov-assistant-launcher')) return new DOMRect(1220, 720 - liftOf(this.closest('.ov-assistant-floating')!), 64, 64)
      const [x = 0, y = 0, w = 0, h = 0] = (this.getAttribute('data-box') ?? '').split(' ').map(Number)
      return new DOMRect(x, y, w, h)
    })
  }
  const liftOf = (root: Element) => parseFloat((root as HTMLElement).style.getPropertyValue('--ov-assistant-lift')) || 0
  const root = () => document.querySelector<HTMLElement>('.ov-assistant-floating')!
  const pill = <div data-testid="officeview-zoom-controls" data-box="1003 748 285 40" />
  function Host({ chrome }: { chrome: React.ReactNode }) {
    return (
      <div>
        <div data-ov-theme-root="" data-ov-instance="v" data-ov-theme="light">{chrome}</div>
        <OfficeAssistant viewer={VIEWER.ref} agent={says('a')} />
      </div>
    )
  }
  const VIEWER = fakeViewer()

  it('rises when the viewer\'s lazy chrome arrives and returns to the corner when it goes', async () => {
    layout()
    const { rerender } = await mount(<Host chrome={null} />)
    expect(liftOf(root())).toBe(0)
    rerender(<Host chrome={pill} />)
    await waitFor(() => expect(liftOf(root())).toBe(44))
    rerender(<Host chrome={null} />)
    await waitFor(() => expect(liftOf(root())).toBe(0))
  })

  it('clears the controls of the viewer it is mounted in, not those of another one', async () => {
    layout()
    await mount(
      <div>
        <div data-ov-theme-root="" data-ov-instance="other"><div data-testid="officeview-zoom-controls" data-box="1003 700 285 40" /></div>
        <div data-ov-theme-root="" data-ov-instance="mine">
          {pill}
          <OfficeAssistant viewer={VIEWER.ref} agent={says('a')} />
        </div>
      </div>,
    )
    expect(liftOf(root())).toBe(44)
  })

  it('does not measure again when the viewer changes something else', async () => {
    layout()
    const { rerender } = await mount(<Host chrome={<>{pill}<div /></>} />)
    await waitFor(() => expect(liftOf(root())).toBe(44))
    const measured = vi.mocked(Element.prototype.getBoundingClientRect).mock.calls.length
    rerender(<Host chrome={<>{pill}<div><p>a cell</p></div></>} />)
    await new Promise((resolve) => setTimeout(resolve, 60))
    expect(vi.mocked(Element.prototype.getBoundingClientRect).mock.calls.length).toBe(measured)
  })

  it('keeps the lift when the accent changes, and works without ResizeObserver', async () => {
    layout()
    vi.stubGlobal('ResizeObserver', undefined)
    const ui = (accent: string) => (
      <div>
        <div data-ov-theme-root="" data-ov-instance="v">{pill}</div>
        <OfficeAssistant viewer={VIEWER.ref} agent={says('a')} accent="custom" customAccent={accent} />
      </div>
    )
    const { rerender } = await mount(ui('#112233'))
    expect(liftOf(root())).toBe(44)
    rerender(ui('#445566'))
    expect(root().style.getPropertyValue('--ov-accent')).toBe('#445566')
    expect(liftOf(root())).toBe(44)
  })
})
