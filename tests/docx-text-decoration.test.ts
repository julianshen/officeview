import { expect, it } from 'vitest'
import { renderPages, type LineBox, type PageLayout } from '../src/docx/layout'
import { readRunProperties } from '../src/docx/styles'
import { parseXmlOrdered } from '../src/core/xml'
import type { DocxTextRun } from '../src/docx/types'

const page = (run: DocxTextRun): PageLayout => {
  const style = { fontFamily: 'Arial', fontSizePt: 20, bold: false, italic: false }
  const line = { xPx: 10, yPx: 10, heightPx: 30, baselinePx: 32, contentWidthPx: 200, widthPx: 40, align: 'left', segs: [{ text: run.text, widthPx: 40, style, run }] } as unknown as LineBox
  return { widthPx: 300, heightPx: 100, lines: [line], tables: [], images: [] } as unknown as PageLayout
}
/** The heights at which lines were drawn. */
function drawn(run: DocxTextRun): number[] {
  const at: number[] = [], ctx = new Proxy({} as Record<string, unknown>, {
    get: (t, k) => k in t ? t[k as string] : k === 'lineTo' ? (_x: number, y: number) => at.push(y) : k === 'measureText' ? (s: string) => ({ width: s.length * 10 }) : () => undefined,
    set: (t, k, v) => { t[k as string] = v; return true },
  })
  renderPages([page(run)], ctx as never, [])
  return at
}

it('text that is both underlined and struck gets both lines', () => {
  expect(drawn({ text: 'abcd', underline: true })).toEqual([35])
  expect(drawn({ text: 'abcd', strike: true })).toEqual([26])
  expect(drawn({ text: 'abcd', underline: true, strike: true })).toEqual([35, 26])
})

it('a highlight of none is no highlight, and takes away one from a style', () => {
  const rPr = parseXmlOrdered('<w:rPr xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:highlight w:val="none"/></w:rPr>')
  const read = readRunProperties(rPr)
  expect('highlight' in read).toBe(true)
  expect(read.highlight).toBeUndefined()
})
