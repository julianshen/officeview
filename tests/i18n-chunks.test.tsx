/** What a viewer shows when a part of its code cannot load. Every part below fails in this file. */
import { act, cleanup, fireEvent, render, waitFor } from '@testing-library/react'
import type { ReactElement } from 'react'
import { afterEach, beforeEach, expect, it, vi } from 'vitest'
import { detectAndParse } from '../src/components/loadOfficeSource'
import { OfficeFile } from '../src/components/OfficeFile'
import { OfficeDoc } from '../src/components/OfficeDoc'
import RemoteDocView from '../src/components/remote/RemoteDocView'
import { OfficePackage } from '../src/core/zip'
import { fmt } from '../src/i18n/fmt'
import de from '../src/i18n/locales/de'
import { TextContext } from '../src/i18n/react'
import { asVariant } from '../src/testdata/macro-fixtures'
import { buildDocx } from '../src/testdata/ooxml-builders'
import { fixture } from './helpers/vba-fixture'
import { xlsxEntries } from './helpers/xlsx-package'
import { buildZip } from './helpers/zip-builder'

const broken = vi.hoisted(() => () => { throw new Error('network') })
vi.mock('../src/components/MacroPanel', broken)
vi.mock('../src/components/MacroSource', broken)
vi.mock('../src/components/remote/RemoteSheetView', broken)
vi.mock('../src/i18n/locales/ko', broken)

let warn: ReturnType<typeof vi.spyOn>
beforeEach(() => { warn = vi.spyOn(console, 'warn').mockImplementation(() => {}) })
afterEach(() => { cleanup(); vi.restoreAllMocks() })
const german = (ui: ReactElement) => render(<TextContext.Provider value={{ tag: 'de', table: de, f: fmt('de') }}>{ui}</TextContext.Provider>)

it('a sheet viewer that cannot load says so in the language', async () => {
  const alert = await german(<RemoteDocView document={{ sheets: {} } as never} />).findByRole('alert')
  expect([alert.textContent, alert.getAttribute('lang')]).toEqual([de['core.sheetFailed'], 'de'])
})

it('a macro source viewer that cannot load says so in the language', async () => {
  const { default: MacroPanel } = await vi.importActual<typeof import('../src/components/MacroPanel')>('../src/components/MacroPanel')
  const ui = german(<MacroPanel read={(async () => new Uint8Array()) as never} copy />)
  fireEvent.click(ui.getByRole('button'))
  expect(ui.getByRole('status').textContent).toBe(de['macros.loading'])
  await waitFor(() => expect(ui.getByRole('status').textContent).toBe(de['macros.unavailable']))
  expect(ui.getByRole('status').closest('[lang]')!.getAttribute('lang')).toBe('de')
})

it('the macro button keeps its place when its code cannot load', async () => {
  const file = await asVariant(await buildDocx([{ runs: [{ text: 'x' }] }]), 'docm', { parts: { 'word/vbaProject.bin': fixture() } })
  const ui = render(<OfficeDoc document={await detectAndParse(await OfficePackage.load(file))} />)
  await waitFor(() => expect(warn).toHaveBeenCalledWith('[officeview] chunk not loaded', expect.anything()))
  await act(async () => {})
  // Hidden, so it takes room but is neither seen, focused nor announced.
  const button = ui.container.querySelector('button')
  expect(button?.style.visibility).toBe('hidden')
  expect(button?.textContent).not.toBe('')
})

it('a language that cannot load is reported once, for the file and its viewer together', async () => {
  // Two content types parts: it opens with a notice, so the file asks for the language and so does its viewer.
  const data = buildZip([{ name: '[Content_Types].xml', data: '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"/>' }, ...xlsxEntries({})]).bytes
  const ui = render(<OfficeFile data={data} locale="ko" />)
  await ui.findByText('This file may be damaged; some content may be wrong', undefined, { timeout: 15_000 })
  await ui.findByRole('region', { name: 'Document viewer' })
  await act(async () => {})
  expect(warn.mock.calls.map((call: unknown[]) => call[0])).toEqual([expect.stringContaining('"ko"')])
}, 20_000)
