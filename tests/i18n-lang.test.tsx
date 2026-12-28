import { cleanup, render, waitFor } from '@testing-library/react'
import { afterEach, describe, expect, it } from 'vitest'
import { detectAndParse } from '../src/components/loadOfficeSource'
import { OfficeDoc } from '../src/components/OfficeDoc'
import { OfficePackage } from '../src/core/zip'
import { asVariant } from '../src/testdata/macro-fixtures'
import { buildDocx, buildPptx, buildXlsx } from '../src/testdata/ooxml-builders'
import { mockViewerLayout } from './helpers/paged-viewer'
import { fixture } from './helpers/vba-fixture'

afterEach(cleanup)

describe('interface fonts', () => {
  const DEFAULT = 'Roboto, "Noto Sans TC", system-ui, sans-serif'
  const fontOf = (locale?: string) => {
    const { container } = render(<div data-ov-theme-root="" data-ov-locale={locale} />)
    return getComputedStyle(container.firstElementChild!).getPropertyValue('--ov-font-family').trim().replace(/,\s*/g, ', ')
  }

  it('put the faces of a Chinese, Japanese or Korean interface first', () => {
    expect(fontOf('zh-CN')).toBe('"Noto Sans SC", Roboto, system-ui, sans-serif')
    expect(fontOf('zh-TW')).toBe('"Noto Sans TC", Roboto, system-ui, sans-serif')
    expect(fontOf('zh-HK')).toBe('"Noto Sans HK", "Noto Sans TC", Roboto, system-ui, sans-serif')
    expect(fontOf('ja')).toBe('"Noto Sans JP", Roboto, system-ui, sans-serif')
    expect(fontOf('ko')).toBe('"Noto Sans KR", Roboto, system-ui, sans-serif')
  })

  it('stay as they were for every other language, and with none', () => {
    for (const locale of [undefined, 'en-GB', 'de', 'es']) expect(fontOf(locale), String(locale)).toBe(DEFAULT)
  })

  it('give way to a host rule, even one that comes earlier in the page', () => {
    const host = document.createElement('style')
    host.textContent = '[data-ov-theme-root]{--ov-font-family:HostFont}'
    document.head.prepend(host)
    try { expect(fontOf('ja')).toBe('HostFont') } finally { host.remove() }
  })
})

describe('the document', () => {
  const cell = [{ name: 'S', rows: [{ r: 1, cells: [{ ref: 'A1', v: 1 }] }] }]
  const files: [string, () => Promise<Uint8Array>, boolean][] = [
    ['a Word file', () => buildDocx([{ runs: [{ text: 'x' }] }]), false],
    ['a Word file with a macro notice', async () => asVariant(await buildDocx([{ runs: [{ text: 'x' }] }]), 'docm', { parts: { 'word/vbaProject.bin': fixture() } }), false],
    ['a slide deck', () => buildPptx([{ paragraphs: [] }]), false],
    ['a workbook as pages', () => buildXlsx(cell), false],
    ['a workbook as a sheet', () => buildXlsx(cell), true],
  ]
  it.each(files)('of %s keeps the language around it, whatever the interface language', async (_, build, interactive) => {
    const doc = await detectAndParse(await OfficePackage.load(await build()))
    const languages = async (locale?: string) => {
      const ui = render(<div lang="fr"><OfficeDoc document={doc} interactiveSheets={interactive} locale={locale} /></div>)
      const canvases = await waitFor(() => {
        const found = [...ui.container.querySelectorAll('canvas')]
        expect(found.length).toBeGreaterThan(0)
        expect(ui.container.querySelector('[data-ov-theme-root]')!.getAttribute('data-ov-locale')).toBe(locale ?? null)
        return found
      }, { timeout: 15_000 })
      // The print canvas takes its language from the theme root.
      const around = [...canvases, ui.container.querySelector('[data-ov-theme-root]')!].map((c) => c.closest('[lang]')!.getAttribute('lang'))
      cleanup()
      return around
    }
    const without = await languages()
    expect(new Set(without)).toEqual(new Set(['fr']))
    expect(await languages('ja')).toEqual(without)
  }, 40_000)

  it('of a deck keeps the language around it in its thumbnails too', async () => {
    const restore = mockViewerLayout({ width: 1400, height: 800 })
    try {
      const doc = await detectAndParse(await OfficePackage.load(await buildPptx([{ paragraphs: [] }])))
      const ui = render(<div lang="fr"><OfficeDoc document={doc} locale="ja" /></div>)
      const thumbnails = await waitFor(() => {
        const found = [...ui.container.querySelectorAll('canvas[data-spine-index]')]
        expect(found.length).toBe(1)
        return found
      }, { timeout: 15_000 })
      expect(thumbnails.map((c) => c.closest('[lang]')!.getAttribute('lang'))).toEqual(['fr'])
    } finally { restore() }
  }, 40_000)
})
