import { fireEvent, render, waitFor } from '@testing-library/react'
import { afterEach, expect, test, vi } from 'vitest'
import type { PptxDocument } from '../src/pptx/types'

// Each load is told whether its shaper comes up; the calls are kept, with whether `shaping` was asked for.
const loads = vi.hoisted(() => ({ outcomes: [] as boolean[], asked: [] as boolean[] }))
vi.mock('../src/render/paint', async importOriginal => {
  const original = await importOriginal<typeof import('../src/render/paint')>()
  return {
    ...original,
    getPaintables: async (...args: Parameters<typeof original.getPaintables>) => {
      const asked = !!args[1]?.shaping
      loads.asked.push(asked)
      const up = loads.outcomes.shift() ?? true
      const pages = await original.getPaintables(args[0], { ...args[1], shaping: undefined })
      return asked && !up ? Object.assign(pages, { shapingDiagnostics: [{ kind: 'shaping-unavailable' as const, message: 'no engine' }] }) : pages
    },
  }
})
import { OfficeDoc } from '../src/components/OfficeDoc'

const doc: PptxDocument = { slideWidthEmu: 100000, slideHeightEmu: 100000, images: [], slides: [{ index: 0, widthEmu: 100000, heightEmu: 100000, shapes: [] }] }
const shaping = { fonts: [] }
const search = async (outcomes: boolean[]) => {
  loads.outcomes = outcomes
  loads.asked = []
  const view = render(<OfficeDoc document={doc} shaping={shaping} />)
  await waitFor(() => expect(view.container.querySelectorAll('canvas')).toHaveLength(1))
  fireEvent.change(await view.findByRole('searchbox'), { target: { value: 'x' } })
  await waitFor(() => expect(view.container.querySelector('[aria-busy="true"]')).toBeNull())
  return view
}
afterEach(() => { loads.outcomes = []; loads.asked = [] })

test('the index is built without the shaper when the displayed pages did not get one', async () => {
  const view = await search([false])
  await waitFor(() => expect(loads.asked).toEqual([true, false]))
  view.unmount()
})

test('the index asks for the shaper again when the displayed pages have one and its own load did not', async () => {
  const view = await search([true, false, true])
  await waitFor(() => expect(loads.asked).toEqual([true, true, true]))
  view.unmount()
})

test('the index loads once when both get the shaper', async () => {
  const view = await search([true, true])
  await waitFor(() => expect(loads.asked).toEqual([true, true]))
  await new Promise(r => setTimeout(r, 50))
  expect(loads.asked).toEqual([true, true])
  view.unmount()
})
