import { describe, it, expect, vi } from 'vitest'
import { render, waitFor } from '@testing-library/react'
import { buildDocx, buildPptx, buildXlsx } from '../src/testdata/ooxml-builders'
import { asVariant } from '../src/testdata/macro-fixtures'
import { MACRO_NOTICE, type MacroInfo } from '../src/core/macros'

// The loader and its notice are under test, not the viewer: OfficeDoc is a probe that shows the prop it was handed.
vi.mock('../src/components/OfficeDoc', () => ({
  OfficeDoc: (props: { macroNotice?: boolean }) => <div data-testid="doc" data-macro-notice={String(props.macroNotice)} />,
}))

const { OfficeFile } = await import('../src/components/OfficeFile')

const docx = () => buildDocx([{ runs: [{ text: 'hello' }] }])
const ready = (c: HTMLElement) => waitFor(() => expect(c.querySelector('[data-testid=doc]')).toBeTruthy(), { timeout: 5000 })
const noticeOf = (c: HTMLElement) => c.querySelector('[role="status"][data-officeview-notice]')?.textContent ?? null

describe('macro notice', () => {
  it('shows one line for a file that carries macros, and reports them', async () => {
    const onMacros = vi.fn<(macros: readonly MacroInfo[]) => void>()
    const data = await asVariant(await docx(), 'docm')
    const { container, rerender } = render(<OfficeFile data={data} onMacros={onMacros} />)
    await ready(container)
    expect(noticeOf(container)).toBe(MACRO_NOTICE)
    expect(onMacros).toHaveBeenCalledTimes(1)
    expect(onMacros.mock.calls[0][0]).toEqual([{ kind: 'vba', part: 'word/vbaProject.bin', bytes: expect.any(Number), signed: false, bindings: [] }])
    rerender(<OfficeFile data={data} onMacros={onMacros} title="again" />)
    expect(onMacros).toHaveBeenCalledTimes(1)
  })

  it('macroNotice={false} hides the line and still reports', async () => {
    const onMacros = vi.fn()
    const { container } = render(<OfficeFile data={await asVariant(await buildPptx([{ paragraphs: [{ runs: [{ text: 'Hi' }] }] }]), 'pptm')} macroNotice={false} onMacros={onMacros} />)
    await ready(container)
    expect(noticeOf(container)).toBeNull()
    expect(container.querySelector('[data-testid=doc]')!.getAttribute('data-macro-notice')).toBe('false')
    expect(onMacros).toHaveBeenCalledTimes(1)
  })

  it('a file without macros shows no line and reports nothing', async () => {
    const onMacros = vi.fn()
    const { container } = render(<OfficeFile data={await asVariant(await docx(), 'dotx')} onMacros={onMacros} />)
    await ready(container)
    expect(noticeOf(container)).toBeNull()
    expect(onMacros).not.toHaveBeenCalled()
  })

  it('a macro-enabled workbook shows the line in the page viewer', async () => {
    const data = await asVariant(await buildXlsx([{ name: 'Data', rows: [{ r: 1, cells: [{ ref: 'A1', v: 7 }] }] }]), 'xlsm')
    const { container } = render(<OfficeFile data={data} />)
    await ready(container)
    expect(noticeOf(container)).toBe(MACRO_NOTICE)
  })
})
