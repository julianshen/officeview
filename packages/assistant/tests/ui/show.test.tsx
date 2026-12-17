/**
 * The in-show assistant: the session's view of a running show (summon listener, layer, summoned flag) and the callout
 * <OfficeAssistant> portals into the show's layer. Runs in jsdom under the root vitest config, with a fake show that has
 * a real host element and layer (helpers.ts fakeShow).
 */
import { afterEach, describe, expect, it, vi } from 'vitest'
import { act, cleanup, fireEvent, render, screen, waitFor, within } from '@testing-library/react'
import { StrictMode } from 'react'
import { runInNewContext } from 'node:vm'
import { setFlagsFromString } from 'node:v8'
import type { ViewerController } from 'officeview'
import { createAssistantSession, DOCUMENT_CHANGED_TEXT, OfficeAssistant, STOPPED_TEXT } from '../../src/ui/index'
import { ASSISTANT_CSS } from '../../src/ui/styles'
import type { Agent } from '../../src/ui/index'
import { fakeViewer } from '../fake'
import { deckViewer, deferred, fakeShow, flush, motionSplit, type DeckViewer, type FakeShow } from './helpers'

afterEach(() => {
  cleanup()
  document.body.replaceChildren()
  vi.restoreAllMocks()
  vi.unstubAllGlobals()
})

function says(...chunks: string[]): Agent {
  return async function* () {
    for (const chunk of chunks) yield chunk
  }
}

async function settle() {
  await act(async () => {
    await flush()
  })
}

async function mount(ui: React.ReactElement) {
  const result = render(ui)
  await settle()
  return result
}

/** Starts `show` on the deck viewer as the person would from the toolbar: the controller reports `started`. */
async function startShow(v: DeckViewer, show: FakeShow) {
  await act(async () => {
    v.show.current = show
    v.emit({ type: 'slideshow', state: 'started' })
    await flush()
  })
}

async function endShow(v: DeckViewer, show: FakeShow) {
  await act(async () => {
    show.end()
    v.show.current = null
    v.emit({ type: 'slideshow', state: 'ended' })
    await flush()
  })
}

async function summon(show: FakeShow) {
  await act(async () => {
    show.summon()
    await flush()
  })
}

function layerOf(show: FakeShow): HTMLElement {
  const layer = show.host.querySelector('[data-officeview-show-layer]')
  if (!layer) throw new Error('no layer')
  return layer as HTMLElement
}

function callout(show: FakeShow): HTMLElement {
  return within(layerOf(show)).getByRole('dialog')
}

function calloutInput(show: FakeShow): HTMLTextAreaElement {
  return within(callout(show)).getByRole('textbox') as HTMLTextAreaElement
}

describe('session: the running show', () => {
  it('registers one summon listener while a show runs and drops it when the show ends', async () => {
    const v = deckViewer()
    const session = createAssistantSession({ viewer: v.ref, agent: says('a') })
    await flush()
    expect(session.show()).toBeNull()
    const show = fakeShow()
    v.show.current = show
    v.emit({ type: 'slideshow', state: 'started' })
    expect(show.summoners()).toBe(1)
    expect(session.show()).toEqual({ layer: null, summoned: false })
    show.end()
    v.show.current = null
    v.emit({ type: 'slideshow', state: 'ended' })
    expect(show.summoners()).toBe(0)
    expect(session.show()).toBeNull()
    session.dispose()
  })

  it('notices a show already running when the session starts, and dispose unregisters', async () => {
    const v = deckViewer()
    const show = fakeShow()
    v.show.current = show
    const session = createAssistantSession({ viewer: v.ref, agent: says('a') })
    await flush()
    expect(show.summoners()).toBe(1)
    session.dispose()
    expect(show.summoners()).toBe(0)
  })

  it('a summon gets the layer and toggles; the view object is the same until something changes', async () => {
    const v = deckViewer()
    const show = fakeShow()
    v.show.current = show
    const session = createAssistantSession({ viewer: v.ref, agent: says('a') })
    await flush()
    const seen: unknown[] = []
    session.subscribe(() => seen.push(session.show()))
    const before = session.show()
    expect(session.show()).toBe(before)
    expect(show.layerCalls()).toBe(0)
    show.summon()
    const summoned = session.show()
    expect(summoned?.summoned).toBe(true)
    expect(summoned?.layer).toBe(layerOf(show))
    expect(session.show()).toBe(summoned)
    show.summon()
    expect(session.show()).toEqual({ layer: null, summoned: false })
    session.setSummoned(true)
    expect(session.show()?.summoned).toBe(true)
    session.setSummoned(false)
    expect(session.show()?.summoned).toBe(false)
    expect(seen.length).toBe(4)
    session.dispose()
  })

  it('a show without a layer is not offered: no summon listener', async () => {
    const v = deckViewer()
    const show = fakeShow(0, { layer: false })
    v.show.current = show
    const session = createAssistantSession({ viewer: v.ref, agent: says('a') })
    await flush()
    expect(show.summoners()).toBe(0)
    expect(session.show()).toBeNull()
    session.setSummoned(true)
    expect(session.show()).toBeNull()
    session.dispose()
  })

  it('a document change drops the show of the old document', async () => {
    const a = deckViewer()
    const b = deckViewer()
    const show = fakeShow()
    a.show.current = show
    const session = createAssistantSession({ viewer: a.ref, agent: says('a') })
    await flush()
    expect(show.summoners()).toBe(1)
    a.swapTo(b)
    await flush()
    expect(show.summoners()).toBe(0)
    expect(session.show()).toBeNull()
    session.dispose()
  })

  it('dispose tells subscribers the show is gone', async () => {
    const v = deckViewer()
    const show = fakeShow()
    v.show.current = show
    const session = createAssistantSession({ viewer: v.ref, agent: says('a') })
    await flush()
    const seen: unknown[] = []
    session.subscribe(() => seen.push(session.show()))
    session.dispose()
    expect(session.show()).toBeNull()
    expect(seen).toEqual([null])
  })

  it('the show keeps no reference to a disposed session: its ended callback is a no-op and the session can be collected', async () => {
    setFlagsFromString('--expose-gc')
    const collect = runInNewContext('gc') as () => void
    const v = deckViewer()
    const show = fakeShow()
    v.show.current = show
    const handlers: Array<() => void> = []
    const realThen = show.ended.then.bind(show.ended)
    vi.spyOn(show.ended, 'then').mockImplementation(((onFulfilled: () => void, onRejected?: () => void) => {
      handlers.push(onFulfilled)
      return realThen(onFulfilled, onRejected)
    }) as typeof show.ended.then)
    const seen = vi.fn()
    let agent: WeakRef<Agent> | undefined
    await (async () => {
      const own: Agent = says('a')
      agent = new WeakRef(own)
      const session = createAssistantSession({ viewer: v.ref, agent: own })
      await flush()
      expect(handlers.length).toBe(1)
      session.subscribe(seen)
      session.dispose()
      seen.mockClear()
    })()
    handlers[0]()
    expect(seen).not.toHaveBeenCalled()
    for (let round = 0; round < 5 && agent?.deref() !== undefined; round += 1) {
      await new Promise((resolve) => setTimeout(resolve, 0))
      collect()
    }
    expect(agent?.deref()).toBeUndefined()
  })

  it('a show that ends while the session lives still ends the offer', async () => {
    const v = deckViewer()
    const show = fakeShow()
    v.show.current = show
    const session = createAssistantSession({ viewer: v.ref, agent: says('a') })
    await flush()
    expect(session.show()).not.toBeNull()
    show.end()
    await flush()
    expect(session.show()).toBeNull()
    session.dispose()
  })

  it('disposing from the prompt-close notification leaves no summon listener behind', async () => {
    const v = deckViewer()
    const agent: Agent = async function* ({ tools }) {
      await tools.run('slideshow', { action: 'start' })
      yield 'on'
    }
    const session = createAssistantSession({ viewer: v.ref, agent })
    await flush()
    session.send('present')
    await flush()
    expect(session.slideshowPrompt()).not.toBeNull()
    session.subscribe(() => {
      if (session.slideshowPrompt() === null) session.dispose()
    })
    const show = fakeShow()
    v.show.current = show
    v.emit({ type: 'slideshow', state: 'started' })
    await flush()
    expect(show.summoners()).toBe(0)
    expect(session.show()).toBeNull()
  })

  it('a show that calls the summon listener before onSummon returns, with a subscriber that disposes, leaves nothing installed', async () => {
    const v = deckViewer()
    const show = fakeShow()
    const unsubscribe = vi.fn()
    show.onSummon = (listener) => {
      listener()
      return unsubscribe
    }
    const endedThen = vi.spyOn(show.ended, 'then')
    v.show.current = show
    const session = createAssistantSession({ viewer: v.ref, agent: says('a') })
    session.subscribe(() => {
      if (session.show()?.summoned) session.dispose()
    })
    await flush()
    expect(unsubscribe).toHaveBeenCalledTimes(1)
    expect(endedThen).not.toHaveBeenCalled()
    expect(session.show()).toBeNull()
  })

  it('an unsubscribe that triggers a nested follow of the next show leaves one summon listener on it, and dispose removes it', async () => {
    const v = deckViewer()
    const first = fakeShow()
    const second = fakeShow()
    const base = first.onSummon!.bind(first)
    let nested = false
    first.onSummon = (listener) => {
      const off = base(listener)
      return () => {
        off()
        if (nested) return
        nested = true
        v.emit({ type: 'slideshow', state: 'started' })
      }
    }
    v.show.current = first
    const session = createAssistantSession({ viewer: v.ref, agent: says('a') })
    await flush()
    expect(first.summoners()).toBe(1)
    v.show.current = second
    v.emit({ type: 'slideshow', state: 'started' })
    await flush()
    expect(first.summoners()).toBe(0)
    expect(second.summoners()).toBe(1)
    session.dispose()
    expect(second.summoners()).toBe(0)
  })

  it('an unsubscribe that triggers a nested "no show" event still tells subscribers the show is gone', async () => {
    const v = deckViewer()
    const show = fakeShow()
    const base = show.onSummon!.bind(show)
    show.onSummon = (listener) => {
      const off = base(listener)
      return () => {
        off()
        v.show.current = null
        v.emit({ type: 'slideshow', state: 'ended' })
      }
    }
    v.show.current = show
    const session = createAssistantSession({ viewer: v.ref, agent: says('a') })
    await flush()
    session.setSummoned(true)
    expect(session.show()?.summoned).toBe(true)
    const seen = vi.fn()
    session.subscribe(seen)
    v.show.current = null
    v.emit({ type: 'slideshow', state: 'ended' })
    await flush()
    expect(session.show()).toBeNull()
    expect(seen).toHaveBeenCalled()
    session.dispose()
  })

  it('a slideshow() re-check that reports another show from inside the host call leaves that show its listener', async () => {
    const v = deckViewer()
    const agent: Agent = async function* ({ tools }) {
      await tools.run('slideshow', { action: 'start' })
      yield 'on'
    }
    const first = fakeShow()
    const second = fakeShow()
    let armed = false
    let calls = 0
    Object.defineProperty(v.show, 'current', {
      configurable: true,
      get() {
        if (!armed) return null
        calls += 1
        if (calls === 1) return first
        if (calls === 2) {
          v.emit({ type: 'slideshow', state: 'started' })
          return first
        }
        return second
      },
      set() {},
    })
    const session = createAssistantSession({ viewer: v.ref, agent })
    await flush()
    session.send('present')
    await flush()
    expect(session.slideshowPrompt()).not.toBeNull()
    armed = true
    v.emit({ type: 'slideshow', state: 'started' })
    await flush()
    expect(second.summoners()).toBe(1)
    expect(first.summoners()).toBe(0)
    session.dispose()
    expect(second.summoners()).toBe(0)
  })

  it('keeps one controller listener for the document and the show', async () => {
    const v = deckViewer()
    const session = createAssistantSession({ viewer: v.ref, agent: says('a') })
    await flush()
    expect(v.listening()).toBe(1)
    session.dispose()
    expect(v.listening()).toBe(0)
  })
})

describe('in-show callout', () => {
  it('while a show runs OfficeAssistant registers one summon listener, also under StrictMode, and unmount unregisters', async () => {
    const v = deckViewer()
    const show = fakeShow()
    v.show.current = show
    const { unmount } = await mount(
      <StrictMode>
        <OfficeAssistant viewer={v.ref} agent={says('a')} />
      </StrictMode>,
    )
    expect(show.summoners()).toBe(1)
    unmount()
    expect(show.summoners()).toBe(0)
  })

  it('a summon renders the pencil and one labelled callout in the layer and focuses its input', async () => {
    const v = deckViewer()
    await mount(<OfficeAssistant viewer={v.ref} agent={says('a')} title="Helper" />)
    const show = fakeShow()
    await startShow(v, show)
    expect(show.summoners()).toBe(1)
    expect(show.host.querySelector('.ov-assistant-callout')).toBeNull()
    await summon(show)
    const layer = layerOf(show)
    const dialog = callout(show)
    expect(dialog.getAttribute('aria-modal')).toBeNull()
    expect(dialog.getAttribute('aria-labelledby') ?? dialog.getAttribute('aria-label')).toBeTruthy()
    expect(within(dialog).getByText('Helper')).toBeTruthy()
    expect(within(layer).getByRole('img', { name: 'Assistant' })).toBeTruthy()
    const input = calloutInput(show)
    expect(input.getAttribute('aria-label')).toBe('Message to Helper')
    expect(document.activeElement).toBe(input)
    expect(within(layer).getAllByRole('dialog').length).toBe(1)
  })

  it('the portal root carries the assistant classes and the theme, and keeps the stylesheet', async () => {
    const v = deckViewer()
    const { unmount } = await mount(<OfficeAssistant viewer={v.ref} agent={says('a')} theme="dark" />)
    const show = fakeShow()
    await startShow(v, show)
    await summon(show)
    const root = layerOf(show).firstElementChild as HTMLElement
    expect(root.classList.contains('ov-assistant')).toBe(true)
    expect(root.classList.contains('ov-assistant-root')).toBe(true)
    expect(root.hasAttribute('data-ov-theme-root')).toBe(true)
    expect(root.getAttribute('data-ov-theme')).toBe('dark')
    expect(document.head.querySelectorAll('style[data-ov-assistant]').length).toBe(1)
    unmount()
    expect(document.head.querySelectorAll('style[data-ov-assistant]').length).toBe(0)
    expect(layerOf(show).childElementCount).toBe(0)
  })

  it('sending from the callout runs a turn; the callout shows the latest step line, then the latest text', async () => {
    const search = deferred<unknown>()
    const v = deckViewer()
    ;(v.controller as { search: ViewerController['search'] }).search = () => search.promise as ReturnType<ViewerController['search']>
    const turns: string[] = []
    const agent: Agent = async function* ({ message, tools }) {
      turns.push(message)
      yield 'Let me look.'
      await tools.run('search', { query: 'fox' })
      yield 'It is on slide 2.'
    }
    await mount(<OfficeAssistant viewer={v.ref} agent={agent} />)
    const show = fakeShow()
    await startShow(v, show)
    await summon(show)
    const input = calloutInput(show)
    fireEvent.change(input, { target: { value: 'where is the fox?' } })
    fireEvent.keyDown(input, { key: 'Enter' })
    await settle()
    expect(turns).toEqual(['where is the fox?'])
    const dialog = callout(show)
    const live = dialog.querySelector('[aria-live="polite"]') as HTMLElement
    expect(live).toBeTruthy()
    expect(live.textContent).toContain("Searching for 'fox'…")
    expect(live.textContent).not.toContain('Let me look.')
    expect(within(layerOf(show)).getByRole('img', { name: 'Assistant is working' })).toBeTruthy()
    expect(within(dialog).getByRole('button', { name: 'Stop' })).toBeTruthy()
    await act(async () => {
      search.resolve({ query: 'fox', total: 1, matches: [{ page: 1, snippet: 'fox' }] })
      await flush()
    })
    expect(live.textContent).toBe('It is on slide 2.')
    expect(dialog.querySelector('[aria-live="polite"]')).toBe(live)
    expect(within(dialog).getByRole('button', { name: 'Send' })).toBeTruthy()
    expect(within(dialog).queryByText('where is the fox?')).toBeNull()
  })

  it('Stop in the callout ends the turn and shows Stopped.', async () => {
    const never = deferred<void>()
    const agent: Agent = async function* () {
      yield 'Working on it'
      await never.promise
    }
    const v = deckViewer()
    await mount(<OfficeAssistant viewer={v.ref} agent={agent} />)
    const show = fakeShow()
    await startShow(v, show)
    await summon(show)
    fireEvent.change(calloutInput(show), { target: { value: 'go' } })
    fireEvent.keyDown(calloutInput(show), { key: 'Enter' })
    await settle()
    fireEvent.click(within(callout(show)).getByRole('button', { name: 'Stop' }))
    await settle()
    expect(within(callout(show)).getByText(STOPPED_TEXT)).toBeTruthy()
  })

  it('a turn started in the callout is in the chat after the show', async () => {
    const v = deckViewer()
    await mount(<OfficeAssistant viewer={v.ref} agent={says('Slide 3 has the chart.')} />)
    const show = fakeShow()
    await startShow(v, show)
    await summon(show)
    fireEvent.change(calloutInput(show), { target: { value: 'which slide has the chart?' } })
    fireEvent.keyDown(calloutInput(show), { key: 'Enter' })
    await settle()
    await endShow(v, show)
    fireEvent.click(screen.getByRole('button', { name: /^Assistant/ }))
    const log = within(screen.getByRole('dialog')).getByRole('log')
    expect(within(log).getByText('which slide has the chart?')).toBeTruthy()
    expect(within(log).getByText('Slide 3 has the chart.')).toBeTruthy()
  })

  it('the Start slideshow prompt is not shown in the callout', async () => {
    const v = deckViewer()
    const agent: Agent = async ({ tools }) => {
      await tools.run('slideshow', { action: 'start' })
      return 'ok'
    }
    await mount(<OfficeAssistant viewer={v.ref} agent={agent} />)
    fireEvent.click(screen.getByRole('button', { name: /^Assistant/ }))
    const input = screen.getByRole('textbox')
    fireEvent.change(input, { target: { value: 'present' } })
    fireEvent.keyDown(input, { key: 'Enter' })
    await settle()
    expect(screen.getByRole('button', { name: 'Start slideshow' })).toBeTruthy()
    const show = fakeShow()
    await startShow(v, show)
    await summon(show)
    expect(within(callout(show)).queryByRole('button', { name: 'Start slideshow' })).toBeNull()
    expect(within(callout(show)).queryByRole('button', { name: 'Not now' })).toBeNull()
  })

  it('Esc in an empty input hides the callout, stops at the layer and returns focus to the show host', async () => {
    const v = deckViewer()
    await mount(<OfficeAssistant viewer={v.ref} agent={says('a')} />)
    const show = fakeShow()
    await startShow(v, show)
    await summon(show)
    fireEvent.keyDown(calloutInput(show), { key: 'Escape' })
    await settle()
    expect(show.hostKeys).toEqual([])
    expect(layerOf(show).childElementCount).toBe(0)
    expect(document.activeElement).toBe(show.host)
    expect(show.summoners()).toBe(1)
  })

  it('Esc in a non-empty input clears it first; a second Esc hides', async () => {
    const v = deckViewer()
    await mount(<OfficeAssistant viewer={v.ref} agent={says('a')} />)
    const show = fakeShow()
    await startShow(v, show)
    await summon(show)
    fireEvent.change(calloutInput(show), { target: { value: 'half a question' } })
    fireEvent.keyDown(calloutInput(show), { key: 'Escape' })
    await settle()
    expect(calloutInput(show).value).toBe('')
    expect(show.hostKeys).toEqual([])
    fireEvent.keyDown(calloutInput(show), { key: 'Escape' })
    await settle()
    expect(show.hostKeys).toEqual([])
    expect(layerOf(show).childElementCount).toBe(0)
  })

  it('Esc during an IME composition is left to the input', async () => {
    const v = deckViewer()
    await mount(<OfficeAssistant viewer={v.ref} agent={says('a')} />)
    const show = fakeShow()
    await startShow(v, show)
    await summon(show)
    fireEvent.change(calloutInput(show), { target: { value: 'にほ' } })
    fireEvent.keyDown(calloutInput(show), { key: 'Escape', isComposing: true })
    await settle()
    expect(calloutInput(show).value).toBe('にほ')
    expect(show.hostKeys).toEqual([])
  })

  it('keys typed in the input, A among them, stay in the input and never reach the show', async () => {
    const v = deckViewer()
    await mount(<OfficeAssistant viewer={v.ref} agent={says('a')} />)
    const show = fakeShow()
    await startShow(v, show)
    await summon(show)
    for (const key of ['a', 'A', ' ', 'n', 'ArrowRight', '3']) fireEvent.keyDown(calloutInput(show), { key })
    await settle()
    expect(show.hostKeys).toEqual([])
    expect(callout(show)).toBeTruthy()
  })

  it('Esc on a callout button hides the callout too, without reaching the show', async () => {
    const v = deckViewer()
    await mount(<OfficeAssistant viewer={v.ref} agent={says('a')} />)
    const show = fakeShow()
    await startShow(v, show)
    await summon(show)
    const close = within(callout(show)).getByRole('button', { name: 'Hide assistant' })
    close.focus()
    fireEvent.keyDown(close, { key: 'Escape' })
    await settle()
    expect(show.hostKeys).toEqual([])
    expect(layerOf(show).childElementCount).toBe(0)
    expect(document.activeElement).toBe(show.host)
  })

  it('the Hide assistant button hides the callout and returns focus to the show host', async () => {
    const v = deckViewer()
    await mount(<OfficeAssistant viewer={v.ref} agent={says('a')} />)
    const show = fakeShow()
    await startShow(v, show)
    await summon(show)
    fireEvent.click(within(callout(show)).getByRole('button', { name: 'Hide assistant' }))
    await settle()
    expect(layerOf(show).childElementCount).toBe(0)
    expect(document.activeElement).toBe(show.host)
  })

  it('A from the show toggles the callout', async () => {
    const v = deckViewer()
    await mount(<OfficeAssistant viewer={v.ref} agent={says('a')} />)
    const show = fakeShow()
    await startShow(v, show)
    await summon(show)
    expect(callout(show)).toBeTruthy()
    await summon(show)
    expect(within(layerOf(show)).queryByRole('dialog')).toBeNull()
    expect(document.activeElement).toBe(show.host)
    await summon(show)
    expect(callout(show)).toBeTruthy()
    expect(document.activeElement).toBe(calloutInput(show))
  })

  it('a turn keeps running across hide and summon', async () => {
    const resume = deferred<void>()
    const agent: Agent = async function* () {
      yield 'First part.'
      await resume.promise
      yield ' Second part.'
    }
    const v = deckViewer()
    await mount(<OfficeAssistant viewer={v.ref} agent={agent} />)
    const show = fakeShow()
    await startShow(v, show)
    await summon(show)
    fireEvent.change(calloutInput(show), { target: { value: 'go' } })
    fireEvent.keyDown(calloutInput(show), { key: 'Enter' })
    await settle()
    await summon(show)
    await act(async () => {
      resume.resolve()
      await flush()
    })
    await summon(show)
    const live = callout(show).querySelector('[aria-live="polite"]') as HTMLElement
    expect(live.textContent).toBe('First part. Second part.')
  })

  it('A on the callout buttons hides it; a repeated or modified A does not', async () => {
    const v = deckViewer()
    const never = deferred<void>()
    const agent: Agent = async function* () {
      yield 'on it'
      await never.promise
    }
    await mount(<OfficeAssistant viewer={v.ref} agent={agent} />)
    const show = fakeShow()
    await startShow(v, show)
    await summon(show)
    const close = within(callout(show)).getByRole('button', { name: 'Hide assistant' })
    fireEvent.keyDown(close, { key: 'a', repeat: true })
    fireEvent.keyDown(close, { key: 'a', ctrlKey: true })
    fireEvent.keyDown(close, { key: 'A', metaKey: true })
    await settle()
    expect(callout(show)).toBeTruthy()
    fireEvent.keyDown(close, { key: 'A' })
    await settle()
    expect(within(layerOf(show)).queryByRole('dialog')).toBeNull()
    expect(show.hostKeys).toEqual([])
    await summon(show)
    const sendButton = within(callout(show)).getByRole('button', { name: 'Send' })
    fireEvent.keyDown(sendButton, { key: 'a' })
    await settle()
    expect(within(layerOf(show)).queryByRole('dialog')).toBeNull()
    await summon(show)
    fireEvent.change(calloutInput(show), { target: { value: 'go' } })
    fireEvent.keyDown(calloutInput(show), { key: 'Enter' })
    await settle()
    const stop = within(callout(show)).getByRole('button', { name: 'Stop' })
    fireEvent.keyDown(stop, { key: 'a' })
    await settle()
    expect(within(layerOf(show)).queryByRole('dialog')).toBeNull()
    expect(show.hostKeys).toEqual([])
  })

  it('the in-show pencil takes clicks and hides the callout', async () => {
    const v = deckViewer()
    await mount(<OfficeAssistant viewer={v.ref} agent={says('a')} />)
    const show = fakeShow()
    await startShow(v, show)
    await summon(show)
    const pencil = within(layerOf(show)).getByRole('button', { name: 'Hide assistant (idle)' })
    fireEvent.click(pencil)
    await settle()
    expect(within(layerOf(show)).queryByRole('dialog')).toBeNull()
    expect(ASSISTANT_CSS).toMatch(/\.ov-assistant \.ov-assistant-inshow-pencil \{[^}]*pointer-events: auto/)
  })

  it('after a document change the callout shows the divider, not the old reply', async () => {
    const a = deckViewer()
    const b = deckViewer()
    await mount(<OfficeAssistant viewer={a.ref} agent={says('Old deck answer.')} />)
    fireEvent.click(screen.getByRole('button', { name: /^Assistant/ }))
    const input = screen.getByRole('textbox')
    fireEvent.change(input, { target: { value: 'q' } })
    fireEvent.keyDown(input, { key: 'Enter' })
    await settle()
    await act(async () => {
      a.swapTo(b)
      await flush()
    })
    const show = fakeShow()
    await startShow(b, show)
    await summon(show)
    const live = callout(show).querySelector('[aria-live="polite"]') as HTMLElement
    expect(live.textContent).toBe(DOCUMENT_CHANGED_TEXT)
  })

  it('docked: the panel stays beside the show while summoned, with the same conversation', async () => {
    const turns: string[] = []
    const never = deferred<void>()
    const agent: Agent = async function* ({ message }) {
      turns.push(message)
      yield 'Thinking about it.'
      await never.promise
    }
    const v = deckViewer()
    const { container } = await mount(<OfficeAssistant viewer={v.ref} agent={agent} placement="docked" />)
    const show = fakeShow()
    await startShow(v, show)
    await summon(show)
    const panel = container.querySelector('section.ov-assistant-panel') as HTMLElement
    expect(panel).toBeTruthy()
    fireEvent.change(calloutInput(show), { target: { value: 'from the show' } })
    fireEvent.keyDown(calloutInput(show), { key: 'Enter' })
    await settle()
    const log = within(panel).getByRole('log')
    expect(within(log).getByText('from the show')).toBeTruthy()
    expect(within(log).getByText('Thinking about it.')).toBeTruthy()
    const docked = within(panel).getByRole('textbox')
    fireEvent.change(docked, { target: { value: 'second' } })
    fireEvent.keyDown(docked, { key: 'Enter' })
    await settle()
    expect(turns).toEqual(['from the show'])
    expect(callout(show)).toBeTruthy()
  })

  it('a start prompt pending when the show starts by other means clears, and the turn goes on in the callout', async () => {
    const v = deckViewer()
    const results: unknown[] = []
    const agent: Agent = async function* ({ tools }) {
      results.push(await tools.run('slideshow', { action: 'start' }))
      yield 'The show is on.'
    }
    await mount(<OfficeAssistant viewer={v.ref} agent={agent} />)
    fireEvent.click(screen.getByRole('button', { name: /^Assistant/ }))
    const input = screen.getByRole('textbox')
    fireEvent.change(input, { target: { value: 'present' } })
    fireEvent.keyDown(input, { key: 'Enter' })
    await settle()
    expect(screen.getByRole('button', { name: 'Start slideshow' })).toBeTruthy()
    const show = fakeShow(2)
    await startShow(v, show)
    await summon(show)
    await waitFor(() => expect(results.length).toBe(1), { timeout: 2000 })
    await settle()
    expect(results[0]).toEqual({ slide: 3, presenting: true })
    const live = callout(show).querySelector('[aria-live="polite"]') as HTMLElement
    expect(live.textContent).toBe('The show is on.')
    await endShow(v, show)
    fireEvent.click(screen.getByRole('button', { name: /^Assistant/ }))
    expect(screen.queryByRole('button', { name: 'Start slideshow' })).toBeNull()
  })

  it('docked: a pending Start prompt settles as started the moment a show starts another way, before any poll', async () => {
    const v = deckViewer()
    const results: unknown[] = []
    const agent: Agent = async function* ({ tools }) {
      results.push(await tools.run('slideshow', { action: 'start' }))
      yield 'The show is on.'
    }
    await mount(<OfficeAssistant viewer={v.ref} agent={agent} placement="docked" />)
    const input = screen.getByRole('textbox')
    fireEvent.change(input, { target: { value: 'present' } })
    fireEvent.keyDown(input, { key: 'Enter' })
    await settle()
    const start = screen.getByRole('button', { name: 'Start slideshow' })
    const show = fakeShow(2)
    await startShow(v, show)
    expect(screen.queryByRole('button', { name: 'Start slideshow' })).toBeNull()
    expect(screen.queryByRole('button', { name: 'Not now' })).toBeNull()
    fireEvent.click(start)
    await settle()
    expect(v.presents).toEqual([])
    expect(results).toEqual([{ slide: 3, presenting: true }])
  })

  it('the floating pencil hides while the callout is up; leaving the show removes the portal and the pencil returns', async () => {
    const v = deckViewer()
    await mount(<OfficeAssistant viewer={v.ref} agent={says('a')} />)
    const show = fakeShow()
    await startShow(v, show)
    expect(document.querySelector('.ov-assistant-launcher')).toBeTruthy()
    await summon(show)
    expect(document.querySelector('.ov-assistant-launcher')).toBeNull()
    const layer = layerOf(show)
    await endShow(v, show)
    expect(layer.isConnected).toBe(false)
    expect(layer.childElementCount).toBe(0)
    expect(show.summoners()).toBe(0)
    expect(document.querySelector('.ov-assistant-callout')).toBeNull()
    expect(document.querySelector('.ov-assistant-launcher')).toBeTruthy()
  })

  it('a new show after the last one ended registers again and starts hidden', async () => {
    const v = deckViewer()
    await mount(<OfficeAssistant viewer={v.ref} agent={says('a')} />)
    const first = fakeShow()
    await startShow(v, first)
    await summon(first)
    await endShow(v, first)
    const second = fakeShow()
    await startShow(v, second)
    expect(second.summoners()).toBe(1)
    expect(second.host.querySelector('.ov-assistant-callout')).toBeNull()
  })

  it('a show with no layer is left alone', async () => {
    const v = deckViewer()
    await mount(<OfficeAssistant viewer={v.ref} agent={says('a')} />)
    const show = fakeShow(0, { layer: false })
    await startShow(v, show)
    expect(show.summoners()).toBe(0)
    expect(screen.getByRole('button', { name: /^Assistant/ })).toBeTruthy()
  })

  it('a viewer without a deck still mounts without a show', async () => {
    const v = fakeViewer()
    await mount(<OfficeAssistant viewer={v.ref} agent={says('a')} />)
    expect(document.querySelector('.ov-assistant-callout')).toBeNull()
  })
})

describe('in-show callout: a held Esc', () => {
  async function summoned() {
    const v = deckViewer()
    await mount(<OfficeAssistant viewer={v.ref} agent={says('a')} />)
    const show = fakeShow()
    await startShow(v, show)
    await summon(show)
    return { v, show }
  }

  it('the repeats of the Esc that hid the callout never reach the show; a fresh Esc after the keyup does', async () => {
    const { show } = await summoned()
    fireEvent.keyDown(calloutInput(show), { key: 'Escape' })
    await settle()
    expect(document.activeElement).toBe(show.host)
    expect(fireEvent.keyDown(show.host, { key: 'Escape', repeat: true })).toBe(false)
    expect(fireEvent.keyDown(show.host, { key: 'Escape', repeat: true })).toBe(false)
    expect(show.hostKeys).toEqual([])
    expect(show.running()).toBe(true)
    fireEvent.keyUp(show.host, { key: 'Escape' })
    fireEvent.keyDown(show.host, { key: 'Escape' })
    expect(show.hostKeys).toEqual(['Escape'])
    expect(show.running()).toBe(false)
  })

  it('other keys pass while Esc is held', async () => {
    const { show } = await summoned()
    fireEvent.keyDown(calloutInput(show), { key: 'Escape' })
    await settle()
    fireEvent.keyDown(show.host, { key: 'ArrowRight' })
    expect(show.hostKeys).toEqual(['ArrowRight'])
  })

  it('an Esc on a callout button holds the same way', async () => {
    const { show } = await summoned()
    const close = within(callout(show)).getByRole('button', { name: 'Hide assistant' })
    close.focus()
    fireEvent.keyDown(close, { key: 'Escape' })
    await settle()
    fireEvent.keyDown(show.host, { key: 'Escape', repeat: true })
    expect(show.running()).toBe(true)
  })

  it('a fresh Esc keydown ends the hold even when the keyup was missed', async () => {
    const { show } = await summoned()
    fireEvent.keyDown(calloutInput(show), { key: 'Escape' })
    await settle()
    fireEvent.keyDown(show.host, { key: 'Escape' })
    expect(show.running()).toBe(false)
  })

  it('the window losing focus ends the hold', async () => {
    const { show } = await summoned()
    fireEvent.keyDown(calloutInput(show), { key: 'Escape' })
    await settle()
    fireEvent.blur(window)
    fireEvent.keyDown(show.host, { key: 'Escape', repeat: true })
    expect(show.running()).toBe(false)
  })

  it('a show that ends mid-hold releases the hold: later Escape repeats are not swallowed', async () => {
    const { v, show } = await summoned()
    fireEvent.keyDown(calloutInput(show), { key: 'Escape' })
    await settle()
    await endShow(v, show)
    const seen: boolean[] = []
    const listener = (event: KeyboardEvent) => seen.push(event.defaultPrevented)
    document.body.addEventListener('keydown', listener)
    try {
      expect(fireEvent.keyDown(document.body, { key: 'Escape', repeat: true })).toBe(true)
      expect(seen).toEqual([false])
    } finally {
      document.body.removeEventListener('keydown', listener)
    }
  })

  it('disposing the assistant mid-hold releases the hold', async () => {
    const v = deckViewer()
    const { unmount } = await mount(<OfficeAssistant viewer={v.ref} agent={says('a')} />)
    const show = fakeShow()
    await startShow(v, show)
    await summon(show)
    fireEvent.keyDown(calloutInput(show), { key: 'Escape' })
    await settle()
    unmount()
    expect(fireEvent.keyDown(show.host, { key: 'Escape', repeat: true })).toBe(true)
  })

  it('a missed keyup ends the hold once the repeats stop for 1.5 s', async () => {
    const { show } = await summoned()
    fireEvent.keyDown(calloutInput(show), { key: 'Escape' })
    await settle()
    vi.useFakeTimers({ toFake: ['setTimeout', 'clearTimeout'] })
    try {
      expect(fireEvent.keyDown(show.host, { key: 'Escape', repeat: true })).toBe(false)
      vi.advanceTimersByTime(1000)
      expect(fireEvent.keyDown(show.host, { key: 'Escape', repeat: true })).toBe(false)
      vi.advanceTimersByTime(1000)
      expect(fireEvent.keyDown(show.host, { key: 'Escape', repeat: true })).toBe(false)
      vi.advanceTimersByTime(1500)
      expect(show.running()).toBe(true)
    } finally {
      vi.useRealTimers()
    }
    expect(fireEvent.keyDown(show.host, { key: 'Escape', repeat: true })).toBe(true)
    expect(show.running()).toBe(false)
  })

  it('hiding without Esc leaves the next Esc alone', async () => {
    const { show } = await summoned()
    fireEvent.click(within(callout(show)).getByRole('button', { name: 'Hide assistant' }))
    await settle()
    fireEvent.keyDown(show.host, { key: 'Escape', repeat: true })
    expect(show.hostKeys).toEqual(['Escape'])
  })

  it('an Esc that only clears the input holds nothing', async () => {
    const { show } = await summoned()
    fireEvent.change(calloutInput(show), { target: { value: 'half' } })
    fireEvent.keyDown(calloutInput(show), { key: 'Escape' })
    await settle()
    expect(calloutInput(show).value).toBe('')
    fireEvent.keyDown(calloutInput(show), { key: 'Escape', repeat: true })
    await settle()
    expect(within(layerOf(show)).queryByRole('dialog')).toBeNull()
  })
})

describe('in-show callout: focus, composition and names', () => {
  it('returns focus to a show host that lives in another document', async () => {
    const frame = document.createElement('iframe')
    document.body.appendChild(frame)
    const inner = frame.contentDocument as Document
    expect(inner.defaultView?.HTMLElement).not.toBe(HTMLElement)
    const v = deckViewer()
    await mount(<OfficeAssistant viewer={v.ref} agent={says('a')} />)
    const show = fakeShow(0, { doc: inner })
    await startShow(v, show)
    await summon(show)
    fireEvent.keyDown(calloutInput(show), { key: 'Escape' })
    await settle()
    expect(inner.activeElement).toBe(show.host)
  })

  it('A during an IME composition does not hide the callout', async () => {
    const v = deckViewer()
    await mount(<OfficeAssistant viewer={v.ref} agent={says('a')} />)
    const show = fakeShow()
    await startShow(v, show)
    await summon(show)
    const close = within(callout(show)).getByRole('button', { name: 'Hide assistant' })
    fireEvent.keyDown(close, { key: 'a', isComposing: true })
    fireEvent.keyDown(close, { key: 'a', keyCode: 229 })
    fireEvent.keyDown(close, { key: 'Process', keyCode: 229 })
    await settle()
    expect(callout(show)).toBeTruthy()
    expect(show.hostKeys).toEqual([])
  })

  it('the in-show pencil button is named for its action, then its state, and its image keeps the state name', async () => {
    const never = deferred<void>()
    const agent: Agent = async function* () {
      await never.promise
      yield 'x'
    }
    const v = deckViewer()
    await mount(<OfficeAssistant viewer={v.ref} agent={agent} />)
    const show = fakeShow()
    await startShow(v, show)
    await summon(show)
    const layer = layerOf(show)
    expect(within(layer).getByRole('button', { name: 'Hide assistant (idle)' })).toBeTruthy()
    fireEvent.change(calloutInput(show), { target: { value: 'go' } })
    fireEvent.keyDown(calloutInput(show), { key: 'Enter' })
    await settle()
    const button = within(layer).getByRole('button', { name: 'Hide assistant (thinking)' })
    expect(button.querySelector('svg')?.getAttribute('aria-label')).toBe('Assistant is thinking')
    fireEvent.click(button)
    await settle()
    expect(within(layer).queryByRole('dialog')).toBeNull()
  })
})

describe('in-show Esc under full screen', () => {
  function stubKeyboard() {
    const calls: string[] = []
    const keyboard = {
      lock: vi.fn(async (keys?: string[]) => {
        calls.push(`lock ${(keys ?? []).join(',')}`)
      }),
      unlock: vi.fn(() => {
        calls.push('unlock')
      }),
    }
    Object.defineProperty(navigator, 'keyboard', { value: keyboard, configurable: true })
    return calls
  }

  function fullScreen(element: Element | null) {
    Object.defineProperty(document, 'fullscreenElement', { value: element, configurable: true })
    document.dispatchEvent(new Event('fullscreenchange'))
  }

  afterEach(() => {
    delete (navigator as { keyboard?: unknown }).keyboard
    delete (document as { fullscreenElement?: unknown }).fullscreenElement
  })

  it('locks Esc while summoned in a full-screen show and releases it on hide', async () => {
    const calls = stubKeyboard()
    const v = deckViewer()
    await mount(<OfficeAssistant viewer={v.ref} agent={says('a')} />)
    const show = fakeShow()
    fullScreen(show.host)
    await startShow(v, show)
    expect(calls).toEqual([])
    await summon(show)
    expect(calls).toEqual(['lock Escape'])
    fireEvent.click(within(callout(show)).getByRole('button', { name: 'Hide assistant' }))
    await settle()
    expect(calls).toEqual(['lock Escape', 'unlock'])
  })

  it('keeps the lock after an Esc hide until the Esc is released', async () => {
    const calls = stubKeyboard()
    const v = deckViewer()
    await mount(<OfficeAssistant viewer={v.ref} agent={says('a')} />)
    const show = fakeShow()
    fullScreen(show.host)
    await startShow(v, show)
    await summon(show)
    fireEvent.keyDown(calloutInput(show), { key: 'Escape' })
    await settle()
    expect(calls).toEqual(['lock Escape'])
    fireEvent.keyDown(show.host, { key: 'Escape', repeat: true })
    expect(show.running()).toBe(true)
    expect(calls).toEqual(['lock Escape'])
    fireEvent.keyUp(show.host, { key: 'Escape' })
    expect(calls).toEqual(['lock Escape', 'unlock'])
  })

  it('an old Esc hold does not release the lock of a callout reopened meanwhile', async () => {
    const calls = stubKeyboard()
    const v = deckViewer()
    await mount(<OfficeAssistant viewer={v.ref} agent={says('a')} />)
    const show = fakeShow()
    fullScreen(show.host)
    await startShow(v, show)
    await summon(show)
    fireEvent.keyDown(calloutInput(show), { key: 'Escape' })
    await settle()
    await summon(show)
    expect(callout(show)).toBeTruthy()
    fireEvent.keyUp(show.host, { key: 'Escape' })
    expect(calls).toEqual(['lock Escape'])
    fireEvent.click(within(callout(show)).getByRole('button', { name: 'Hide assistant' }))
    await settle()
    expect(calls).toEqual(['lock Escape', 'unlock'])
  })

  it('a show that ends mid-hold releases the lock', async () => {
    const calls = stubKeyboard()
    const v = deckViewer()
    await mount(<OfficeAssistant viewer={v.ref} agent={says('a')} />)
    const show = fakeShow()
    fullScreen(show.host)
    await startShow(v, show)
    await summon(show)
    fireEvent.keyDown(calloutInput(show), { key: 'Escape' })
    await settle()
    await endShow(v, show)
    expect(calls).toEqual(['lock Escape', 'unlock'])
  })

  it('releases the lock when the show ends with the callout open, and when full screen ends', async () => {
    const calls = stubKeyboard()
    const v = deckViewer()
    await mount(<OfficeAssistant viewer={v.ref} agent={says('a')} />)
    const show = fakeShow()
    fullScreen(show.host)
    await startShow(v, show)
    await summon(show)
    await act(async () => {
      fullScreen(null)
      await flush()
    })
    expect(calls).toEqual(['lock Escape', 'unlock'])
    await act(async () => {
      fullScreen(show.host)
      await flush()
    })
    expect(calls).toEqual(['lock Escape', 'unlock', 'lock Escape'])
    await endShow(v, show)
    expect(calls).toEqual(['lock Escape', 'unlock', 'lock Escape', 'unlock'])
  })

  it('does not lock in an in-window show', async () => {
    const calls = stubKeyboard()
    const v = deckViewer()
    await mount(<OfficeAssistant viewer={v.ref} agent={says('a')} />)
    const show = fakeShow()
    await startShow(v, show)
    await summon(show)
    fireEvent.keyDown(calloutInput(show), { key: 'Escape' })
    await settle()
    expect(calls).toEqual([])
  })

  it('a refused lock is not remembered as held: the next owner asks again', async () => {
    const calls: string[] = []
    let first = true
    Object.defineProperty(navigator, 'keyboard', {
      value: {
        lock: vi.fn(async () => {
          calls.push('lock')
          if (first) {
            first = false
            throw new Error('no')
          }
        }),
        unlock: vi.fn(() => {
          calls.push('unlock')
        }),
      },
      configurable: true,
    })
    const v = deckViewer()
    await mount(<OfficeAssistant viewer={v.ref} agent={says('a')} />)
    const show = fakeShow()
    fullScreen(show.host)
    await startShow(v, show)
    await summon(show)
    fireEvent.keyDown(calloutInput(show), { key: 'Escape' })
    await settle()
    await summon(show)
    expect(callout(show)).toBeTruthy()
    expect(calls).toEqual(['lock', 'lock'])
  })

  it('a refused lock is ignored', async () => {
    Object.defineProperty(navigator, 'keyboard', { value: { lock: () => Promise.reject(new Error('no')), unlock: () => undefined }, configurable: true })
    const v = deckViewer()
    await mount(<OfficeAssistant viewer={v.ref} agent={says('a')} />)
    const show = fakeShow()
    fullScreen(show.host)
    await startShow(v, show)
    await summon(show)
    expect(callout(show)).toBeTruthy()
  })
})

describe('in-show reduced motion', () => {
  it('every animation and transition the callout and its pencil bring sits inside the no-preference media block', async () => {
    const search = deferred<unknown>()
    const v = deckViewer()
    ;(v.controller as { search: ViewerController['search'] }).search = () => search.promise as ReturnType<ViewerController['search']>
    const agent: Agent = async ({ tools }) => {
      await tools.run('search', { query: 'x' })
      return 'ok'
    }
    await mount(<OfficeAssistant viewer={v.ref} agent={agent} />)
    const show = fakeShow()
    await startShow(v, show)
    await summon(show)
    fireEvent.change(calloutInput(show), { target: { value: 'find x' } })
    fireEvent.keyDown(calloutInput(show), { key: 'Enter' })
    await settle()
    expect(within(layerOf(show)).getAllByRole('img', { name: 'Assistant is working' }).length).toBeGreaterThan(0)
    const injected = [...document.head.querySelectorAll('style[data-ov-assistant]')].map((style) => style.textContent ?? '').join('\n')
    const { still, motion } = motionSplit(injected)
    expect(still).not.toMatch(/\banimation(-[a-z-]+)?\s*:/)
    expect(still).not.toMatch(/\btransition(-[a-z-]+)?\s*:/)
    expect(motion).toMatch(/\[data-state=working\] \.scribble \{[^}]*animation:/)
  })
})

describe('in-show stylesheet', () => {
  /** The declarations of the first rule whose selector is exactly `selector`. */
  function rule(selector: string): string {
    const at = ASSISTANT_CSS.indexOf(`${selector} {`)
    expect(at, selector).toBeGreaterThanOrEqual(0)
    return ASSISTANT_CSS.slice(at, ASSISTANT_CSS.indexOf('}', at))
  }

  it('the portal root lets pointer events through to the slide; the callout takes them', () => {
    expect(rule('.ov-assistant.ov-assistant-inshow')).toMatch(/pointer-events: none/)
    expect(rule('.ov-assistant .ov-assistant-callout')).toMatch(/pointer-events: auto/)
  })

  it('places the callout above the pencil, at most min(360px, 100% - 32px) wide', () => {
    const callout = rule('.ov-assistant .ov-assistant-callout')
    expect(callout).toMatch(/width: min\(360px, calc\(100% - 32px\)\)/)
    expect(callout).toMatch(/bottom: calc\(.*\+ 72px\)/)
    expect(rule('.ov-assistant .ov-assistant-inshow-pencil')).toMatch(/right: max\(16px/)
  })

  it('the in-show pencil sits on a disc in the theme surface colour with a border token, with the focus ring on the disc', () => {
    const disc = rule('.ov-assistant .ov-assistant-inshow-pencil')
    expect(disc).toMatch(/background: var\(--ov-color-surface, #ffffff\)/)
    expect(disc).toMatch(/border: 1px solid var\(--ov-color-border, #e4e4e7\)/)
    expect(disc).toMatch(/border-radius: 50%/)
    expect(disc).toMatch(/width: 64px/)
    expect(disc).toMatch(/height: 64px/)
    expect(disc).not.toMatch(/background: transparent/)
    expect(ASSISTANT_CSS.indexOf('.ov-assistant .ov-assistant-inshow-pencil:focus-visible {')).toBeGreaterThan(-1)
  })

  it('no in-show rule animates', () => {
    const inShow = ASSISTANT_CSS.split('}').filter((block) => /ov-assistant-(inshow|callout)/.test(block))
    expect(inShow.length).toBeGreaterThan(0)
    for (const block of inShow) expect(block).not.toMatch(/animation|transition/)
  })
})
