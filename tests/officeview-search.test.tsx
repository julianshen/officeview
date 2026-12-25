import { describe, test, expect } from 'vitest'
import { render, waitFor, fireEvent, act } from '@testing-library/react'
import { OfficeDoc } from '../src/components/OfficeDoc'
import { OfficePackage } from '../src/core/zip'
import { parseDocx } from '../src/docx/parse'
import { createMeasurer, layoutDocx } from '../src/docx/layout'
import { buildDocx, type DocxParaSpec } from '../src/testdata/ooxml-builders'

async function docFor(paras: DocxParaSpec[]) {
  return parseDocx(await OfficePackage.load(await buildDocx(paras)))
}

async function mount(paras: DocxParaSpec[] = [{ runs: [{ text: 'alpha beta' }] }, { runs: [{ text: 'beta gamma' }] }]) {
  const doc = await docFor(paras)
  const utils = render(<OfficeDoc document={doc} />)
  await waitFor(() => expect(utils.container.querySelectorAll('canvas').length).toBeGreaterThan(0))
  // the floating controls are a lazy chunk (Task 0): wait for it, not for a race with first paint
  await waitFor(() => expect(utils.container.querySelector('[data-testid="officeview-search"]')).toBeTruthy())
  return utils
}

const input = (c: HTMLElement) => c.querySelector('[aria-label="Search document"]') as HTMLInputElement
const status = (c: HTMLElement) => c.querySelector('[data-testid="officeview-search-status"]') as HTMLElement

describe('<OfficeDoc> search', () => {
  test('renders a search bar and reports match counts', async () => {
    const utils = await mount()
    const box = utils.container.querySelector('[data-testid="officeview-search"]')
    expect(box).toBeTruthy()
    expect(status(utils.container).textContent).toBe('')

    fireEvent.change(input(utils.container), { target: { value: 'beta' } })
    await waitFor(() => expect(status(utils.container).textContent).toBe('1 of 2'))
  })

  test('navigates matches with the buttons, wrapping around', async () => {
    const utils = await mount()
    fireEvent.change(input(utils.container), { target: { value: 'beta' } })
    await waitFor(() => expect(status(utils.container).textContent).toBe('1 of 2'))

    fireEvent.click(utils.container.querySelector('[aria-label="Next match"]') as HTMLButtonElement)
    await waitFor(() => expect(status(utils.container).textContent).toBe('2 of 2'))

    fireEvent.click(utils.container.querySelector('[aria-label="Next match"]') as HTMLButtonElement)
    await waitFor(() => expect(status(utils.container).textContent).toBe('1 of 2'))

    fireEvent.click(utils.container.querySelector('[aria-label="Previous match"]') as HTMLButtonElement)
    await waitFor(() => expect(status(utils.container).textContent).toBe('2 of 2'))
  })

  test('Enter and Shift+Enter step through matches', async () => {
    const utils = await mount()
    const el = input(utils.container)
    fireEvent.change(el, { target: { value: 'beta' } })
    await waitFor(() => expect(status(utils.container).textContent).toBe('1 of 2'))
    fireEvent.keyDown(el, { key: 'Enter' })
    await waitFor(() => expect(status(utils.container).textContent).toBe('2 of 2'))
    fireEvent.keyDown(el, { key: 'Enter', shiftKey: true })
    await waitFor(() => expect(status(utils.container).textContent).toBe('1 of 2'))
  })

  test('reports no matches and disables navigation', async () => {
    const utils = await mount()
    fireEvent.change(input(utils.container), { target: { value: 'zzzz' } })
    await waitFor(() => expect(status(utils.container).textContent).toBe('no matches'))
    expect((utils.container.querySelector('[aria-label="Next match"]') as HTMLButtonElement).disabled).toBe(true)
  })

  test('Escape clears the query and highlights', async () => {
    const utils = await mount()
    const el = input(utils.container)
    fireEvent.change(el, { target: { value: 'beta' } })
    await waitFor(() => expect(status(utils.container).textContent).toBe('1 of 2'))
    fireEvent.keyDown(el, { key: 'Escape' })
    await waitFor(() => expect(el.value).toBe(''))
    expect(status(utils.container).textContent).toBe('')
  })

  test('highlights matches onto the canvas pixels', async () => {
    const utils = await mount()
    fireEvent.change(input(utils.container), { target: { value: 'alpha' } })
    await waitFor(() => expect(status(utils.container).textContent).toBe('1 of 1'))
    // the page canvas should now contain accent-wash pixels. The status
    // text and the highlight request land in the same React commit, but the
    // wash is painted in the post-commit paint effect, so under load the
    // canvas may not be repainted yet: poll for the pixels, re-querying the
    // canvas each attempt in case the element was replaced.
    const yellowIn = (canvas: HTMLCanvasElement | null): number => {
      if (!canvas) return 0
      const ctx = canvas.getContext('2d')!
      const img = ctx.getImageData(0, 0, canvas.width, canvas.height).data
      let yellow = 0
      for (let i = 0; i < img.length; i += 4) {
        // the find wash, rgba(179,42,42,.14) over white, lands around (244, 225, 225)
        if (img[i] > 236 && img[i] < 250 && img[i + 1] > 215 && img[i + 1] < 235 && img[i + 2] > 215 && img[i + 2] < 235) yellow++
      }
      return yellow
    }
    await waitFor(() => expect(yellowIn(utils.container.querySelector('canvas') as HTMLCanvasElement)).toBeGreaterThan(20), { timeout: 4000 })
  })

  test('cmd/ctrl+F focuses the search input', async () => {
    const utils = await mount()
    const el = input(utils.container)
    const region = utils.container.querySelector('[role="region"]') as HTMLElement
    el.blur()
    fireEvent.keyDown(region, { key: 'f', metaKey: true })
    await waitFor(() => expect(document.activeElement).toBe(el))
  })

  test('search can be hidden', async () => {
    const doc = await docFor([{ runs: [{ text: 'x' }] }])
    const utils = render(<OfficeDoc document={doc} showSearch={false} />)
    await waitFor(() => expect(utils.container.querySelectorAll('canvas').length).toBeGreaterThan(0))
    expect(utils.container.querySelector('[data-testid="officeview-search"]')).toBeNull()
    void act
  })

  test('a match across pages highlights both pages', async () => {
    const words = Array.from({ length: 1200 }, (_, i) => `w${String(i + 1).padStart(4, '0')}`)
    const doc = await docFor([{ runs: [{ text: words.join(' ') }] }])
    const pages = layoutDocx(doc, createMeasurer(document.createElement('canvas').getContext('2d')!))
    // the page count depends on the platform's fonts (Linux CI lays this out on 3 pages); the match is across 1 → 2
    expect(pages.length).toBeGreaterThanOrEqual(2)
    const wordsOf = (line: { segs: Array<{ text: string }> }) => line.segs.map(seg => seg.text).filter(text => text.trim())
    const last = wordsOf(pages[0].lines[pages[0].lines.length - 1]).pop()!
    const first = wordsOf(pages[1].lines[0])[0]
    expect(Number(first.slice(1))).toBe(Number(last.slice(1)) + 1)

    const utils = render(<OfficeDoc document={doc} />)
    await waitFor(() => expect(utils.container.querySelectorAll('canvas').length).toBe(pages.length))
    await waitFor(() => expect(utils.container.querySelector('[data-testid="officeview-search"]')).toBeTruthy())
    fireEvent.change(input(utils.container), { target: { value: `${last} ${first}` } })
    await waitFor(() => expect(status(utils.container).textContent).toBe('1 of 1'))

    const count = (canvas: HTMLCanvasElement, hit: (r: number, g: number, b: number) => boolean): number => {
      const data = canvas.getContext('2d')!.getImageData(0, 0, canvas.width, canvas.height).data
      let n = 0
      for (let i = 0; i < data.length; i += 4) if (hit(data[i], data[i + 1], data[i + 2])) n++
      return n
    }
    // rgba(179,42,42,.14) over white lands around (244, 225, 225); the active outline is the accent (179, 42, 42), anti-aliased
    const wash = (r: number, g: number, b: number) => r > 236 && r < 250 && g > 215 && g < 235 && b > 215 && b < 235
    const outline = (r: number, g: number, b: number) => r > 150 && r - g > 80 && r - b > 80
    const canvases = () => Array.from(utils.container.querySelectorAll('canvas')) as HTMLCanvasElement[]
    for (const page of [0, 1]) {
      await waitFor(() => expect(count(canvases()[page], wash)).toBeGreaterThan(20), { timeout: 4000 })
      await waitFor(() => expect(count(canvases()[page], outline)).toBeGreaterThan(5), { timeout: 4000 })
    }
  })
})
