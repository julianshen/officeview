import { act, cleanup, render, renderHook, waitFor } from '@testing-library/react'
import { useState, type ComponentProps } from 'react'
import { flushSync } from 'react-dom'
import { afterEach, describe, expect, it, vi } from 'vitest'
import { OfficeFile } from '../src/components/OfficeFile'
import de from '../src/i18n/locales/de'
import ja from '../src/i18n/locales/ja'
import { textLoader, useLanguage } from '../src/i18n/react'
import { buildDocx } from '../src/testdata/ooxml-builders'
import { xlsxEntries } from './helpers/xlsx-package'
import { buildZip } from './helpers/zip-builder'

const realLoad = textLoader.load
afterEach(() => { cleanup(); vi.restoreAllMocks(); vi.useRealTimers(); textLoader.load = realLoad })

const junk = new Uint8Array([1, 2, 3, 4, 5])
const JUNK_ENGLISH = /^Can't find end of central directory/
const junkText = (table: typeof de) => (table['errors.notOffice'] as () => string)()
/** Opens with the "may be damaged" notice: two content types parts. */
const damaged = () => buildZip([{ name: '[Content_Types].xml', data: '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"/>' }, ...xlsxEntries({})]).bytes
const DAMAGED = 'This file may be damaged; some content may be wrong'

/** Holds the language code until the test lets it through. */
function held(): () => Promise<void> {
  let go!: () => void
  const gate = new Promise<void>((ok) => { go = ok })
  textLoader.load = async () => { await gate; return realLoad() }
  return () => act(async () => { go(); await realLoad() })
}
/** Languages that arrive one at a time, when the test says so; `now` leaves the rendering to React. */
function gated(): Record<string, (() => Promise<void>) & { now: () => void }> {
  const arrive: ReturnType<typeof gated> = {}
  textLoader.load = async () => ({
    load: async (locale?: string) => {
      const loaded = await (await realLoad()).load(locale)
      await new Promise<void>((ok) => { arrive[locale!] = Object.assign(() => act(async () => { ok() }), { now: ok }) })
      return loaded
    },
  }) as Awaited<ReturnType<typeof realLoad>>
  return arrive
}
/** Time passing with fake timers, in steps, so React renders in between as it does in a browser. */
async function pass(ms: number): Promise<void> {
  for (let i = 0; i < ms; i += 100) await act(async () => { await vi.advanceTimersByTimeAsync(100) })
}
const settled = () => act(async () => { await new Promise((ok) => setTimeout(ok, 50)) })

describe('a file that does not open', () => {
  it('says so in the language, marked with it, and hands the same text to the host', async () => {
    const ui = render(<OfficeFile data={junk} locale="de" />)
    const alert = await ui.findByRole('alert')
    expect(alert.textContent).toBe(junkText(de))
    expect(alert.getAttribute('lang')).toBe('de')
    cleanup()
    const error = vi.fn((message: string) => <p>{message}</p>)
    const own = render(<OfficeFile data={junk} locale="de" error={error} />)
    await own.findByText(junkText(de))
    expect(error.mock.calls.every(([message]) => message === junkText(de))).toBe(true)
  })

  it('stays loading until the text is ready, and never shows English first', async () => {
    const release = held()
    const ui = render(<OfficeFile data={junk} locale="de" loading={<p>loading</p>} />)
    await settled()
    expect(ui.queryByRole('alert')).toBeNull()
    expect(ui.getByText('loading')).toBeTruthy()
    await release()
    expect((await ui.findByRole('alert')).textContent).toBe(junkText(de))
  })

  it('says so in English after 3 seconds when the language file stalls, then in the language when it arrives', async () => {
    const release = held()
    vi.useFakeTimers({ shouldAdvanceTime: true })
    const ui = render(<OfficeFile data={junk} locale="de" />)
    await pass(3500)
    const alert = await ui.findByRole('alert')
    expect(alert.textContent).toMatch(JUNK_ENGLISH)
    expect(alert.hasAttribute('lang')).toBe(false)
    await release()
    await waitFor(() => expect(ui.getByRole('alert').textContent).toBe(junkText(de)))
  })

  it('uses the language set while it was opening', async () => {
    let fail!: (bytes: Uint8Array) => void
    const data = new Promise<Uint8Array>((ok) => { fail = ok })
    const ui = render(<OfficeFile data={data} locale="ja" />)
    ui.rerender(<OfficeFile data={data} locale="de" />)
    await act(async () => { fail(junk) })
    expect((await ui.findByRole('alert')).textContent).toBe(junkText(de))
    expect(junkText(de)).not.toBe(junkText(ja))
  })

  it('uses the language set while its text was loading, and keeps it once shown', async () => {
    const arrive = gated()
    const ui = render(<OfficeFile data={junk} locale="ja" />)
    await waitFor(() => expect(arrive.ja).toBeDefined())
    await settled()
    ui.rerender(<OfficeFile data={junk} locale="de" />)
    await waitFor(() => expect(arrive.de).toBeDefined())
    await arrive.ja!()
    expect(ui.queryByRole('alert')).toBeNull()
    await arrive.de!()
    expect((await ui.findByRole('alert')).textContent).toBe(junkText(de))
    ui.rerender(<OfficeFile data={junk} locale="es" />)
    await settled()
    expect(ui.getByRole('alert').textContent).toBe(junkText(de))
  })

  it('waits 3 seconds in all, however often the language changes', async () => {
    textLoader.load = () => new Promise(() => {})
    vi.useFakeTimers({ shouldAdvanceTime: true })
    const ui = render(<OfficeFile data={junk} locale="ja" />)
    await pass(2000)
    ui.rerender(<OfficeFile data={junk} locale="de" />)
    await pass(1500)
    expect(ui.getByRole('alert').textContent).toMatch(JUNK_ENGLISH)
  })

  it('gives the next file its own 3 seconds', async () => {
    textLoader.load = () => new Promise(() => {})
    vi.spyOn(console, 'warn').mockImplementation(() => {})
    vi.useFakeTimers({ shouldAdvanceTime: true })
    const ui = render(<OfficeFile data={junk} locale="de" />)
    await pass(1000)
    ui.rerender(<OfficeFile data={Promise.reject(new Error('the next file'))} locale="de" />)
    await pass(3500)
    expect(ui.getByRole('alert').textContent).toBe('the next file')
  })

  // A host may reject with anything: a Response has a text() of its own.
  it.each([
    ['a Response', () => new Response('gone', { status: 404 }), '[object Response]'],
    ['an unknown message', () => Object.assign(new Error('lost'), { text: { id: 'mine' } }), 'lost'],
    ['a message without its values', () => Object.assign(new Error('lost'), { text: { id: 'errors.open' } }), 'lost'],
  ])('says so when the failure is %s', async (_, thrown, detail) => {
    vi.spyOn(console, 'warn').mockImplementation(() => {})
    const ui = render(<OfficeFile data={Promise.reject(thrown())} locale="de" />)
    expect((await ui.findByRole('alert')).textContent).toContain(detail)
  })

  it.each([[undefined], ['de']])('says so when the failure is nothing at all, with the language %s', async (locale) => {
    const ui = render(<OfficeFile data={Promise.reject(undefined)} locale={locale} />)
    expect((await ui.findByRole('alert')).textContent).toContain('undefined')
  })

  it('says so when it fails just as the language arrives for the file before it', async () => {
    const arrive = gated()
    let open!: (data: ComponentProps<typeof OfficeFile>['data']) => void
    function Host() {
      const [data, set] = useState<ComponentProps<typeof OfficeFile>['data']>(junk)
      open = set
      return <OfficeFile data={data} locale="de" />
    }
    const ui = render(<Host />)
    await waitFor(() => expect(arrive.de).toBeDefined())
    const next = Promise.reject(new Error('gone'))
    next.catch(() => {})
    // Outside act, React leaves an effect's updates to the next task, as in a browser. Everything here happens before it.
    vi.stubGlobal('IS_REACT_ACT_ENVIRONMENT', false)
    try {
      flushSync(() => open(next))
      for (let i = 0; i < 20; i++) await null
      const answer = arrive.de
      delete arrive.de
      answer.now()
      await vi.waitFor(() => expect(arrive.de).toBeDefined())
      arrive.de.now()
      expect((await ui.findByRole('alert')).textContent).toBe((de['errors.open'] as (args: { detail: string }) => string)({ detail: 'gone' }))
    } finally { vi.unstubAllGlobals() }
  })

  it('says that the document server cannot be reached, and tells the host the code', async () => {
    const data = { kind: 'stream', url: 'ws://localhost/none' } as const
    const streamClient = () => { throw new Error('refused') }
    const ui = render(<OfficeFile data={data} streamClient={streamClient} locale="de" />)
    const alert = await ui.findByRole('alert')
    expect([alert.textContent, alert.getAttribute('lang')]).toEqual(['Der Dokumentserver ist nicht erreichbar.', 'de'])
    cleanup()
    expect((await render(<OfficeFile data={data} streamClient={streamClient} />).findByRole('alert')).textContent).toBe('connect-failed')
  })

  it('says so when the host text itself fails', async () => {
    vi.spyOn(console, 'warn').mockImplementation(() => {})
    const ui = render(<OfficeFile data={junk} locale="de" messages={{ 'errors.notOffice': () => { throw new Error('host') } }} />)
    expect((await ui.findByRole('alert')).textContent).toMatch(JUNK_ENGLISH)
  })

  it('uses the host text, with or without a language', async () => {
    const messages: ComponentProps<typeof OfficeFile>['messages'] = { 'errors.notOffice': () => 'Not one of ours' }
    const ui = render(<OfficeFile data={junk} messages={messages} />)
    expect((await ui.findByRole('alert')).textContent).toBe('Not one of ours')
    cleanup()
    const both = render(<OfficeFile data={junk} locale="de" messages={messages} />)
    expect((await both.findByRole('alert')).textContent).toBe('Not one of ours')
  })
})

describe('the host text without the language', () => {
  const messages: ComponentProps<typeof OfficeFile>['messages'] = { 'errors.notOffice': () => 'Not one of ours', 'errors.maybeDamaged': 'Ask for a new copy' }
  /** The language code is here, but the language itself is not. */
  const without = (load: () => Promise<never>) => { textLoader.load = async () => ({ ...await realLoad(), load }) }

  it('is used when the language cannot be loaded', async () => {
    vi.spyOn(console, 'warn').mockImplementation(() => {})
    without(() => Promise.reject(new Error('404')))
    const ui = render(<OfficeFile data={junk} locale="de" messages={messages} />)
    const alert = await ui.findByRole('alert')
    expect(alert.textContent).toBe('Not one of ours')
    expect(alert.hasAttribute('lang')).toBe(false)
    cleanup()
    const opened = render(<OfficeFile data={damaged()} locale="de" messages={messages} />)
    expect(await opened.findByText('Ask for a new copy')).toBeTruthy()
  })

  it('is used after 3 seconds when the language stalls', async () => {
    vi.spyOn(console, 'warn').mockImplementation(() => {})
    without(() => new Promise(() => {}))
    vi.useFakeTimers({ shouldAdvanceTime: true })
    const ui = render(<OfficeFile data={junk} locale="de" messages={messages} />)
    await pass(3500)
    expect((await ui.findByRole('alert')).textContent).toBe('Not one of ours')
  })
})

describe('load notices', () => {
  it('arrive in the language after the document, without mounting the viewer again', async () => {
    const release = held()
    const data = damaged()
    const ui = render(<OfficeFile data={data} locale="de" />)
    const canvas = await waitFor(() => { const c = ui.container.querySelector('canvas'); expect(c).toBeTruthy(); return c }, { timeout: 15_000 })
    expect(ui.container.textContent).not.toContain(DAMAGED)
    await release()
    const notice = await ui.findByText(de['errors.maybeDamaged'])
    expect(notice.getAttribute('lang')).toBe('de')
    expect(ui.container.querySelector('canvas')).toBe(canvas)
  }, 20_000)

  it('arrive in the language set while their text was loading', async () => {
    const arrive = gated()
    const data = damaged()
    const ui = render(<OfficeFile data={data} locale="ja" />)
    await waitFor(() => expect(ui.container.querySelector('canvas')).toBeTruthy(), { timeout: 15_000 })
    ui.rerender(<OfficeFile data={data} locale="de" />)
    await waitFor(() => expect(arrive.de).toBeDefined())
    await arrive.ja!()
    await arrive.de!()
    expect((await ui.findByText(de['errors.maybeDamaged'])).getAttribute('lang')).toBe('de')
    expect(ui.queryByText(ja['errors.maybeDamaged'])).toBeNull()
  }, 20_000)

  it('are the same as before without a language', async () => {
    const ui = render(<OfficeFile data={damaged()} />)
    const notice = await ui.findByText(DAMAGED, undefined, { timeout: 15_000 })
    expect(notice.hasAttribute('lang')).toBe(false)
  }, 20_000)
})

it('each thing waited for has its own 3 seconds', async () => {
  textLoader.load = () => new Promise(() => {})
  vi.spyOn(console, 'warn').mockImplementation(() => {})
  vi.useFakeTimers()
  const late: string[] = []
  const hook = renderHook(({ item }) => useLanguage(item, item, 'de', () => late.push(item)), { initialProps: { item: 'first' } })
  await pass(1000)
  hook.rerender({ item: 'second' })
  await pass(2500)
  expect(late).toEqual([])
  await pass(600)
  expect(late).toEqual(['second'])
})

it('changing the language does not open the file again', async () => {
  const bytes = await buildDocx([{ runs: [{ text: 'x' }] }])
  const read = vi.spyOn(Blob.prototype, 'arrayBuffer')
  const data = new Blob([bytes as BlobPart])
  const ui = render(<OfficeFile data={data} locale="ja" />)
  const region = await ui.findByRole('region', { name: ja['core.viewer'] })
  const reads = read.mock.calls.length
  ui.rerender(<OfficeFile data={data} locale="de" />)
  await waitFor(() => expect(region.getAttribute('aria-label')).toBe(de['core.viewer']))
  expect(read.mock.calls.length).toBe(reads)
  expect(ui.container.contains(region)).toBe(true)
})

it('without a locale or messages, the language code is never asked for', async () => {
  const load = vi.fn(realLoad)
  textLoader.load = load
  const ui = render(<OfficeFile data={junk} />)
  expect((await ui.findByRole('alert')).textContent).toMatch(JUNK_ENGLISH)
  cleanup()
  const ok = render(<OfficeFile data={damaged()} />)
  await ok.findByText(DAMAGED, undefined, { timeout: 15_000 })
  expect(load).not.toHaveBeenCalled()
}, 20_000)
