/** The assistant in another language: its tables, the languages it takes from its props and its viewer, and what stays English. */
import { act, cleanup, fireEvent, render, screen } from '@testing-library/react'
import { renderToString } from 'react-dom/server'
import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest'
import { resolveLocale as viewerLocale } from '../../../../src/i18n/resolve'
import { english } from '../../src/ui/i18n/english'
import { fmt, loadLanguage, resolveLocale } from '../../src/ui/i18n/load'
import de from '../../src/ui/i18n/locales/de'
import es from '../../src/ui/i18n/locales/es'
import ja from '../../src/ui/i18n/locales/ja'
import ko from '../../src/ui/i18n/locales/ko'
import zhCN from '../../src/ui/i18n/locales/zh-CN'
import zhTW from '../../src/ui/i18n/locales/zh-TW'
import { language, LANGUAGE_WAIT_MS } from '../../src/ui/i18n/react'
import type { AssistantMessages } from '../../src/ui/i18n/types'
import { OfficeAssistant, type Agent } from '../../src/ui/index'
import { fakeViewer } from '../fake'
import { flush } from './helpers'

const VALUES: Record<string, string | number> = { n: 4, m: 7, c: 1234, name: 'Budget', range: 'A1:D20', query: 'Q3', title: 'Helfer', why: 'WHY' }
function text(table: AssistantMessages, tag: string, key: string, values = VALUES): string {
  const message = table[key as keyof AssistantMessages] as string | ((args: unknown, f: ReturnType<typeof fmt>) => string)
  return typeof message === 'string' ? message : message(values, fmt(tag))
}
/** Every message with each value marked, as the interface would show it if it were a language. */
const marked = Object.fromEntries(Object.keys(english).map((key) => [key, (args: Record<string, unknown> | undefined) => `⟦${key}${args ? ` ${Object.values(args).join(' ')}` : ''}⟧`])) as unknown as AssistantMessages

describe('the tables', () => {
  it.each(Object.entries({ 'zh-CN': zhCN, 'zh-TW': zhTW, ja, ko, de, es }))('%s translates every message with its values', (tag, table) => {
    expect(Object.keys(table)).toEqual(Object.keys(english))
    for (const key of Object.keys(english)) {
      const own = text(table, tag, key), from = text(english, 'en-US', key)
      expect(own, key).not.toBe(from)
      expect(own, key).toBe(own.trim())
      expect(own, key).toMatch(/\S/)
      expect(own, key).not.toMatch(/undefined|NaN|\[object| {2}/)
      for (const [name, value] of Object.entries(VALUES)) if (from.includes(String(value)) && name !== 'n' && name !== 'm') expect(own, key).toContain(name === 'c' ? fmt(tag).num(1234) : value)
      for (const name of ['n', 'm']) if (new RegExp(`\\b${VALUES[name]}\\b`).test(from)) expect(own, key).toContain(String(VALUES[name]))
    }
  })
  it('uses the singular', () => {
    expect(text(de, 'de', 'step.cellsDoneSheet', { n: 2, c: 1 })).toBe('1 Zelle auf Blatt 2 gelesen')
    expect(text(es, 'es', 'step.cellsDoneRange', { range: 'B2', c: 1 })).toBe('Se leyó 1 celda de B2')
  })
  it('finds the language of a tag as the viewer does', () => {
    for (const tag of ['en', 'en-AU', 'en-US-u-ca-gregory', 'zh', 'zh-Hans-HK', 'zh-MO', 'zh_TW', 'zh-Hant', 'zh-TW-x-hk', 'ja-JP', 'ko', 'de-AT', 'es-419', 'fr', 'nonsense', '', 'toString'])
      expect(resolveLocale(tag), tag).toBe(viewerLocale(tag))
  })
})

const replies: Agent = async ({ tools }) => {
  await tools.run('go_to', { page: 2 })
  await tools.run('nope', {})
  return 'The answer'
}
const settle = () => act(async () => { await flush() })
/** Puts the assistant beside an element that looks like a viewer, inside a themed container. */
function beside(viewer: string | null | undefined, props: Partial<Parameters<typeof OfficeAssistant>[0]> = {}) {
  const attrs = viewer === null ? {} : { 'data-ov-locale': viewer }
  const ref = fakeViewer().ref
  const ui = (p = props) => (
    <div data-ov-theme="dark">
      {viewer === undefined ? null : <div data-testid="viewer" data-ov-theme-root="" data-ov-theme="light" data-ov-instance="a" {...attrs} />}
      <OfficeAssistant viewer={ref} agent={replies} placement="docked" {...p} />
    </div>
  )
  const view = render(ui())
  return { ...view, again: (p: typeof props) => view.rerender(ui(p)), root: () => document.querySelector<HTMLElement>('.ov-assistant-root')! }
}
const heading = () => screen.getByRole('heading').textContent
async function ask(message = 'Hi') {
  fireEvent.change(screen.getByRole('textbox'), { target: { value: message } })
  fireEvent.keyDown(screen.getByRole('textbox'), { key: 'Enter' })
  await settle()
}

describe('the panel', () => {
  const load = language.load
  beforeEach(() => { vi.spyOn(console, 'warn').mockImplementation(() => undefined) })
  afterEach(() => { cleanup(); language.load = load; vi.useRealTimers(); vi.restoreAllMocks() })

  it('stays English, with no language named, without a locale', async () => {
    const { root } = beside(undefined)
    await settle()
    expect(heading()).toBe('Assistant')
    expect(root().hasAttribute('lang')).toBe(false)
    expect(root().hasAttribute('data-ov-locale')).toBe(false)
    await ask()
    expect(document.querySelector('.ov-assistant-user')!.hasAttribute('lang')).toBe(false)
  })
  it('is translated in full', async () => {
    language.load = async () => ({ tag: 'qps', table: marked })
    beside(undefined, { locale: 'qps' })
    await settle()
    await ask('⟦question⟧')
    const spoken = [...document.querySelectorAll('.ov-assistant-root, .ov-assistant-root *')].flatMap((el) => ['aria-label', 'title', 'placeholder'].map((name) => el.getAttribute(name)).filter((value): value is string => Boolean(value)))
    expect(spoken.length).toBeGreaterThan(3)
    for (const value of spoken) expect(value).toMatch(/^⟦/)
    const words = document.querySelector('.ov-assistant-root')!.textContent!.replace('The answer', '').replace(/⟦[^⟧]*⟧/g, '')
    expect(words).not.toMatch(/\p{L}/u)
  })
  it('shows its own language, and marks what others wrote', async () => {
    const { root } = beside(undefined, { locale: 'de-AT' })
    await settle()
    expect([heading(), root().lang, root().dataset.ovLocale]).toEqual(['Assistent', 'de', 'de'])
    expect(screen.getByRole('textbox').getAttribute('aria-label')).toBe('Nachricht an Assistent')
    await ask()
    expect(screen.getByText('The answer').getAttribute('lang')).toBe('')
    expect(screen.getByText('Ein Werkzeug konnte nicht verwendet werden: die Anforderung war ungültig')).toBeTruthy()
  })
  it("takes the viewer's language, not that of a themed container, and follows a change", async () => {
    const { getByTestId } = beside('ja')
    // Before the language arrives the panel is blank, so nobody sees it change from English.
    expect(heading()).toBe('')
    await settle()
    expect(heading()).toBe('アシスタント')
    await act(async () => { getByTestId('viewer').setAttribute('data-ov-locale', 'zh-HK'); await flush() })
    expect(heading()).toBe('助理')
    await act(async () => { getByTestId('viewer').removeAttribute('data-ov-locale'); await flush() })
    expect(heading()).toBe('Assistant')
  })
  it('is English beside a viewer without a language, until it has one', async () => {
    const { getByTestId } = beside(null)
    expect(heading()).toBe('Assistant')
    await act(async () => { getByTestId('viewer').setAttribute('data-ov-locale', 'ko'); await flush() })
    expect(heading()).toBe('어시스턴트')
  })
  it("prefers its own locale to the viewer's, and the host's words to both", async () => {
    const { again } = beside('ja', { locale: 'es' })
    await settle()
    expect(heading()).toBe('Asistente')
    again({ locale: 'es', messages: { 'ui.send': 'Vamos' }, title: 'Clippy' })
    expect(heading()).toBe('Clippy')
    expect(screen.getByRole('heading').getAttribute('lang')).toBe('')
    expect(screen.getByRole('button').textContent).toBe('Vamos')
    expect(screen.getByRole('textbox').getAttribute('aria-label')).toBe('Mensaje para Clippy')
    again({})
    await settle()
    expect(heading()).toBe('アシスタント')
  })
  it('keeps the conversation and the draft when the language changes', async () => {
    const { again } = beside(undefined, { locale: 'de' })
    await settle()
    await ask('Frage')
    fireEvent.change(screen.getByRole('textbox'), { target: { value: 'Entwurf' } })
    again({ locale: 'es' })
    expect(heading()).toBe('Assistent')
    await settle()
    expect(heading()).toBe('Asistente')
    expect(screen.getByText('Frage')).toBeTruthy()
    expect((screen.getByRole('textbox') as HTMLTextAreaElement).value).toBe('Entwurf')
  })
  it('goes on in English when the language fails or is late', async () => {
    language.load = async () => undefined
    beside(undefined, { locale: 'de' })
    await settle()
    expect(heading()).toBe('Assistant')
    cleanup()
    vi.useFakeTimers()
    let arrive: (source: Awaited<ReturnType<typeof load>>) => void = () => undefined
    language.load = () => new Promise((done) => { arrive = done })
    beside(undefined, { locale: 'de' })
    expect(heading()).toBe('')
    act(() => { vi.advanceTimersByTime(LANGUAGE_WAIT_MS) })
    expect(heading()).toBe('Assistant')
    await act(async () => { arrive({ tag: 'de', table: de }) })
    expect(heading()).toBe('Assistent')
  })
  it('warns once about a language it does not have', async () => {
    expect(await loadLanguage('fr')).toEqual({ tag: 'en-US', table: {} })
    await loadLanguage('fr')
    expect(console.warn).toHaveBeenCalledTimes(1)
  })
  it('words a failed turn', async () => {
    beside(undefined, { locale: 'de', agent: async () => { throw new Error('x') }, onError: () => undefined })
    await settle()
    await ask()
    expect(screen.getByText('Beim Assistenten ist ein Problem aufgetreten.')).toBeTruthy()
  })
  it('renders on a server in English', () => {
    expect(renderToString(<OfficeAssistant viewer={{ current: null }} agent={replies} />)).toContain('aria-label="Assistant"')
  })
})
