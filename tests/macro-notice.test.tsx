import { afterEach, describe, it, expect, vi } from 'vitest'
import { cleanup, render, waitFor } from '@testing-library/react'
import { buildDocx, buildPptx, buildXlsx } from '../src/testdata/ooxml-builders'
import { asVariant } from '../src/testdata/macro-fixtures'
import { MACRO_NOTICE, type MacroInfo } from '../src/core/macros'
import { OfficePackage } from '../src/core/zip'
import { OfficeFile } from '../src/components/OfficeFile'
import { OfficeDoc } from '../src/components/OfficeDoc'
import { detectAndParse } from '../src/components/loadOfficeSource'

afterEach(() => { cleanup() })

const docx = () => buildDocx([{ runs: [{ text: 'hello' }] }])
const ready = (c: HTMLElement) => waitFor(() => expect(c.querySelector('[data-officeview-root], canvas')).toBeTruthy(), { timeout: 10_000 })
const lines = (c: HTMLElement) => [...c.querySelectorAll('[role="status"][data-officeview-notice]')].map(n => n.textContent).filter(t => t === MACRO_NOTICE)
const parse = async (bytes: Uint8Array) => detectAndParse(await OfficePackage.load(bytes))

describe('macro notice', { timeout: 20_000 }, () => {
  it('OfficeFile shows one line for a file that carries macros, and reports them', async () => {
    const onMacros = vi.fn<(macros: readonly MacroInfo[]) => void>()
    const data = await asVariant(await docx(), 'docm')
    const { container, rerender } = render(<OfficeFile data={data} onMacros={onMacros} />)
    await ready(container)
    expect(lines(container)).toHaveLength(1)
    expect(onMacros).toHaveBeenCalledTimes(1)
    expect(onMacros.mock.calls[0][0]).toEqual([{ kind: 'vba', part: 'word/vbaProject.bin', bytes: expect.any(Number), signed: false, bindings: [] }])
    rerender(<OfficeFile data={data} onMacros={onMacros} title="again" />)
    expect(onMacros).toHaveBeenCalledTimes(1)
    expect(lines(container)).toHaveLength(1)
  })

  it('macroNotice={false} hides the line and still reports', async () => {
    const onMacros = vi.fn()
    const { container } = render(<OfficeFile data={await asVariant(await buildPptx([{ paragraphs: [{ runs: [{ text: 'Hi' }] }] }]), 'pptm')} macroNotice={false} onMacros={onMacros} />)
    await ready(container)
    expect(lines(container)).toHaveLength(0)
    expect(onMacros).toHaveBeenCalledTimes(1)
  })

  it('a file without macros shows no line and reports nothing', async () => {
    const onMacros = vi.fn()
    const { container } = render(<OfficeFile data={await asVariant(await docx(), 'dotx')} onMacros={onMacros} />)
    await ready(container)
    expect(lines(container)).toHaveLength(0)
    expect(onMacros).not.toHaveBeenCalled()
  })

  it('a macro-enabled workbook shows the line in the page viewer', async () => {
    const data = await asVariant(await buildXlsx([{ name: 'Data', rows: [{ r: 1, cells: [{ ref: 'A1', v: 7 }] }] }]), 'xlsm')
    const { container } = render(<OfficeFile data={data} />)
    await ready(container)
    expect(lines(container)).toHaveLength(1)
  })
})

describe('macro notice on an already parsed document (<OfficeDoc> without <OfficeFile>)', { timeout: 20_000 }, () => {
  const cases = {
    docm: async () => asVariant(await docx(), 'docm'),
    pptm: async () => asVariant(await buildPptx([{ paragraphs: [{ runs: [{ text: 'Hi' }] }] }]), 'pptm'),
    xlsm: async () => asVariant(await buildXlsx([{ name: 'Data', rows: [{ r: 1, cells: [{ ref: 'A1', v: 7 }] }] }]), 'xlsm'),
  }
  for (const [name, build] of Object.entries(cases)) {
    it(`${name}: shows the line once; macroNotice={false} hides it`, async () => {
      const document = await parse(await build())
      const shown = render(<OfficeDoc document={document} />)
      await ready(shown.container)
      expect(lines(shown.container)).toHaveLength(1)
      cleanup()
      const hidden = render(<OfficeDoc document={document} macroNotice={false} />)
      await ready(hidden.container)
      expect(lines(hidden.container)).toHaveLength(0)
    })
  }
  it('a document without macros shows no line', async () => {
    const { container } = render(<OfficeDoc document={await parse(await docx())} />)
    await ready(container)
    expect(lines(container)).toHaveLength(0)
  })
})
