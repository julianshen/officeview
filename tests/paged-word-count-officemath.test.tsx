/**
 * The viewer's word count follows the `officeMath` flag: with it on, a Word equation counts as drawn (a hidden n-ary
 * limit is left out); with it off, as Word's linear text. Paint is synthetic here; only the status line is checked.
 */
import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest'
import { act, render, waitFor } from '@testing-library/react'
import JSZip from 'jszip'
import { mockViewerLayout } from './helpers/paged-viewer'
import { OfficePackage } from '../src/core/zip'
import { parseDocx } from '../src/docx/parse'
import type { DocxDocument } from '../src/docx/types'

vi.mock('../src/render/paint', async (importOriginal) => {
  const m = await importOriginal<typeof import('../src/render/paint')>()
  const { fakePaintables: fake } = await import('./helpers/paged-viewer')
  return { ...m, getPaintables: () => Promise.resolve(fake([{ w: 800, h: 1000, text: 'page' }])) }
})

const NS = 'xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math" xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"'
const TYPES = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>`
const ROOT_RELS = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>`
const mr = (t: string) => `<m:r><m:t>${t}</m:t></m:r>`
/** "one two" then ∑ with a hidden three-word lower limit: linear ∑_(HID LIM MORE)^n VISK is 4 words, drawn ∑^n VISK is 2. */
const BODY = `<w:p><w:r><w:t xml:space="preserve">one two </w:t></w:r><m:oMath><m:nary><m:naryPr><m:chr m:val="∑"/><m:subHide m:val="1"/></m:naryPr><m:sub>${mr('HID LIM MORE')}</m:sub><m:sup>${mr('n')}</m:sup><m:e>${mr('VISK')}</m:e></m:nary></m:oMath></w:p>`

async function load(): Promise<DocxDocument> {
  const zip = new JSZip()
  zip.file('[Content_Types].xml', TYPES)
  zip.file('_rels/.rels', ROOT_RELS)
  zip.file('word/document.xml', `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:document ${NS}><w:body>${BODY}<w:sectPr/></w:body></w:document>`)
  return parseDocx(await OfficePackage.load(await zip.generateAsync({ type: 'uint8array' })))
}

let restoreLayout: () => void
let idle: (() => void)[] = []
beforeEach(() => {
  restoreLayout = mockViewerLayout({ width: 1000, height: 800 })
  idle = []
  ;(window as unknown as { requestIdleCallback: (cb: () => void) => number }).requestIdleCallback = (cb) => { idle.push(cb); return idle.length }
  ;(window as unknown as { cancelIdleCallback: (id: number) => void }).cancelIdleCallback = () => {}
})
afterEach(() => {
  restoreLayout()
  delete (window as unknown as Record<string, unknown>).requestIdleCallback
  delete (window as unknown as Record<string, unknown>).cancelIdleCallback
})
async function flushIdle() {
  for (let i = 0; i < 1000 && idle.length > 0; i++) {
    const batch = idle
    idle = []
    await act(async () => { for (const cb of batch) cb() })
  }
}

async function wordsShown(officeMath: boolean): Promise<string> {
  const { OfficeDoc } = await import('../src/components/OfficeDoc')
  const ui = render(<OfficeDoc document={await load()} officeMath={officeMath} />)
  const status = () => ui.container.querySelector('[data-testid="officeview-status"]')?.textContent ?? ''
  await waitFor(async () => { await flushIdle(); expect(status()).toMatch(/\d+ words$/) }, { timeout: 3000 })
  const text = status()
  ui.unmount()
  return text
}

describe('viewer word count with officeMath', () => {
  it('without the flag counts the linear text, hidden limit included', async () => {
    expect(await wordsShown(false)).toBe('Page 1 of 1 · 6 words')
  })
  it('with the flag leaves the hidden limit out', async () => {
    expect(await wordsShown(true)).toBe('Page 1 of 1 · 4 words')
  })
})
