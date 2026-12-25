/** A stream session whose manifest says the upload carries macros shows the macro line in the remote viewer. */
import { afterEach, expect, it, vi } from 'vitest'
import { cleanup, render, waitFor } from '@testing-library/react'
import { OfficeFile } from '../src/components/OfficeFile'
import { MACRO_NOTICE, MACROS_NOTICE_CODE } from '../src/core/macros'
import { StreamSessionError } from '../src/stream/remote/errors'
import type { RemoteOfficeDoc } from '../src/stream/remote/remote-doc'

const h = vi.hoisted(() => ({ open: vi.fn() }))
vi.mock('../src/stream/remote/open', () => ({ openRemoteDocument: (...a: unknown[]) => h.open(...a) }))
afterEach(() => { cleanup(); vi.restoreAllMocks() })

function fakeDoc(notices: string[], textOff: boolean): RemoteOfficeDoc {
  const manifest = {
    name: 'report.docm', kind: 'docx', units: { count: 1, list: [{ w: 100, h: 50 }] },
    can: { search: true, copy: !textOff, print: true, textA11y: false, present: false, notes: false, links: false },
    caps: { copy: textOff ? null : { maxChars: 1000 }, a11y: 'off', print: { maxPages: null, maxSessionPages: null } },
    recorder: { scalesBuckets: [1, 2] }, notices,
  }
  return {
    kind: 'remote', manifest: manifest as never,
    units: async () => manifest.units.list.map((u) => ({ widthPx: u.w, heightPx: u.h })),
    paint: vi.fn(async () => {}),
    search: () => Promise.reject(new StreamSessionError('policy-refused')),
    copy: () => Promise.reject(new StreamSessionError('policy-refused')),
    close: vi.fn(),
    ended: new Promise(() => {}),
  } as unknown as RemoteOfficeDoc
}
const open = async (doc: RemoteOfficeDoc, props: { macroNotice?: boolean } = {}) => {
  h.open.mockReset(); h.open.mockResolvedValueOnce(doc)
  const view = render(<OfficeFile data={{ kind: 'stream', url: 'wss://x/stream' }} {...props} />)
  await waitFor(() => expect(view.container.querySelectorAll('canvas').length).toBe(1))
  return view.container.querySelector('[role="status"][data-officeview-notice]')?.textContent
}

it('shows the macro line beside the text notice', async () => {
  expect(await open(fakeDoc([MACROS_NOTICE_CODE], true))).toBe(`Text selection and search aren't available in this view. · ${MACRO_NOTICE}`)
})
it('shows the macro line alone when text is available', async () => {
  expect(await open(fakeDoc([MACROS_NOTICE_CODE], false))).toBe(MACRO_NOTICE)
})
it('shows nothing extra without the notice, or with macroNotice={false}', async () => {
  expect(await open(fakeDoc([], false))).toBe('')
  cleanup()
  expect(await open(fakeDoc([MACROS_NOTICE_CODE], false), { macroNotice: false })).toBe('')
})
