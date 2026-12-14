import { describe, test, expect, vi, beforeEach, afterEach } from 'vitest'
import { render, waitFor, act } from '@testing-library/react'
import { docxModel, mockViewerLayout, type FakePage } from './helpers/paged-viewer'
import { pageOffsets } from '../src/components/scrollPan'

const h = vi.hoisted(() => ({ pages: null as FakePage[] | null }))
vi.mock('../src/render/paint', async (importOriginal) => {
  const m = await importOriginal<typeof import('../src/render/paint')>()
  const { fakePaintables: fake } = await import('./helpers/paged-viewer')
  return { ...m, getPaintables: (doc: never, opts: never) => (h.pages ? Promise.resolve(fake(h.pages)) : m.getPaintables(doc, opts)) }
})

const size = { width: 1000, height: 800 }
let restoreLayout: () => void
beforeEach(() => {
  h.pages = Array.from({ length: 3 }, () => ({ w: 600, h: 800 }))
  restoreLayout = mockViewerLayout(size)
})
afterEach(() => { restoreLayout() })

describe('page tracking without the toolbar', () => {
  test('page tracking survives hiding the toolbar', async () => {
    const { OfficeDoc } = await import('../src/components/OfficeDoc')
    const document3 = docxModel(['x'])
    const ui = render(<OfficeDoc document={document3} />)
    const position = () => ui.queryByTestId('officeview-status-position')?.textContent
    await waitFor(() => expect(position()).toBe('Page 1 of 3'))

    ui.rerender(<OfficeDoc document={document3} showToolbar={false} />)
    await waitFor(() => expect(ui.queryByTestId('officeview-status-position')).toBeNull())

    const region = ui.getByRole('region', { name: 'Document viewer' })
    const specs = h.pages!.map((p) => ({ widthPx: p.w, heightPx: p.h }))
    const offsets = pageOffsets(specs, 600, 16)
    await act(async () => {
      region.scrollTop = offsets.top[2]
      region.dispatchEvent(new Event('scroll'))
      await new Promise((resolve) => requestAnimationFrame(() => resolve(null)))
    })

    ui.rerender(<OfficeDoc document={document3} showToolbar />)
    await waitFor(() => expect(position()).toBe('Page 3 of 3'))
  })

  test('the scroll tracker stays attached to the viewer while the toolbar toggles', async () => {
    const { OfficeDoc } = await import('../src/components/OfficeDoc')
    const doc = docxModel(['x'])
    const ui = render(<OfficeDoc document={doc} />)
    await waitFor(() => expect(ui.queryByTestId('officeview-status-position')?.textContent).toBe('Page 1 of 3'))
    const region = ui.getByRole('region', { name: 'Document viewer' })
    const detach = vi.spyOn(region, 'removeEventListener')
    ui.rerender(<OfficeDoc document={doc} showToolbar={false} />)
    await waitFor(() => expect(ui.queryByTestId('officeview-status-position')).toBeNull())
    ui.rerender(<OfficeDoc document={doc} showToolbar />)
    await waitFor(() => expect(ui.queryByTestId('officeview-status-position')?.textContent).toBe('Page 1 of 3'))
    expect(detach.mock.calls.filter(([type]) => type === 'scroll')).toEqual([])
  })
})
