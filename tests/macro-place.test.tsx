/**
 * The macro button loads on demand and the macro line waits for its language. Both keep their place from the first
 * paint, so the viewer below never moves when they arrive. Rendering to a string shows that first paint. The panel's
 * chunk is cached once loaded, so that test comes first.
 */
import { afterEach, expect, it, vi } from 'vitest'
import { act, cleanup, render, waitFor } from '@testing-library/react'
import { renderToString } from 'react-dom/server'
import { detectAndParse } from '../src/components/loadOfficeSource'
import { OfficeDoc } from '../src/components/OfficeDoc'
import { MACRO_NOTICE } from '../src/core/macros'
import { OfficePackage } from '../src/core/zip'
import { textLoader } from '../src/i18n/react'
import { asVariant } from '../src/testdata/macro-fixtures'
import { buildDocx } from '../src/testdata/ooxml-builders'
import { fixture } from './helpers/vba-fixture'

afterEach(() => { cleanup(); vi.restoreAllMocks() })
const open = async () => detectAndParse(await OfficePackage.load(await asVariant(await buildDocx([{ runs: [{ text: 'x' }] }]), 'docm', { parts: { 'word/vbaProject.bin': fixture() } })))
/** The first button of a page with macros is the panel's. */
const button = (page: Element) => page.querySelector('button')

it('the macro line and button have their place before they load', async () => {
  const doc = await open()
  const first = (locale?: string) => {
    const page = document.createElement('div')
    page.innerHTML = renderToString(<OfficeDoc document={doc} locale={locale} />)
    return { line: page.querySelector('[data-officeview-macro-notice]')!.textContent, button: button(page) }
  }
  for (const [locale, line] of [[undefined, MACRO_NOTICE], ['de', '\u00a0']] as const) {
    const shown = first(locale)
    expect(shown.line).toBe(line)
    // Hidden, so it takes room but is neither seen, focused nor announced.
    expect(shown.button?.style.visibility).toBe('hidden')
    expect(shown.button?.textContent).not.toBe('')
  }
})

it('the button keeps its place while the language loads', async () => {
  const load = textLoader.load
  let ready = () => {}
  vi.spyOn(textLoader, 'load').mockImplementation(() => new Promise((ok) => { ready = () => ok(load()) }))
  const ui = render(<OfficeDoc document={await open()} locale="de" />)
  // The panel's own button has come in place of the one that waited for its code.
  await waitFor(() => expect(button(ui.container)?.hasAttribute('aria-expanded')).toBe(true))
  const shown = button(ui.container)!
  expect(shown.style.visibility).toBe('hidden')
  expect(shown.textContent).not.toBe('')
  await act(async () => ready())
  await waitFor(() => expect(shown.textContent).toBe('Makros'))
  expect(shown.style.visibility).toBe('')
  expect(button(ui.container)).toBe(shown)
})
