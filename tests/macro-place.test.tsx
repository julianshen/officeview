/**
 * The macro button loads on demand and the macro line waits for its language. Both keep their place from the first
 * paint, so the viewer below never moves when they arrive. Rendering to a string shows that first paint; the panel's
 * chunk is cached once loaded, so this file holds one test.
 */
import { expect, it } from 'vitest'
import { renderToString } from 'react-dom/server'
import { detectAndParse } from '../src/components/loadOfficeSource'
import { OfficeDoc } from '../src/components/OfficeDoc'
import { MACRO_NOTICE } from '../src/core/macros'
import { OfficePackage } from '../src/core/zip'
import { asVariant } from '../src/testdata/macro-fixtures'
import { buildDocx } from '../src/testdata/ooxml-builders'
import { fixture } from './helpers/vba-fixture'

it('the macro line and button have their place before they load', async () => {
  const doc = await detectAndParse(await OfficePackage.load(await asVariant(await buildDocx([{ runs: [{ text: 'x' }] }]), 'docm', { parts: { 'word/vbaProject.bin': fixture() } })))
  const first = (locale?: string) => {
    const page = document.createElement('div')
    page.innerHTML = renderToString(<OfficeDoc document={doc} locale={locale} />)
    return { line: page.querySelector('[data-officeview-macro-notice]')!.textContent, button: page.querySelector('button') }
  }
  for (const [locale, line] of [[undefined, MACRO_NOTICE], ['de', '\u00a0']] as const) {
    const shown = first(locale)
    expect(shown.line).toBe(line)
    // Hidden, so it takes room but is neither seen, focused nor announced.
    expect(shown.button?.style.visibility).toBe('hidden')
    expect(shown.button?.textContent).not.toBe('')
  }
})
