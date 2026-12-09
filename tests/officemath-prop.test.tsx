import { afterEach, describe, expect, it, vi } from 'vitest'
import { cleanup, render, waitFor } from '@testing-library/react'
import JSZip from 'jszip'
import { createCanvas } from 'canvas'
import { OfficeDoc } from '../src/components/OfficeDoc'
import { OfficeFile } from '../src/components/OfficeFile'
import * as paint from '../src/render/paint'
import { handleWorkerRequest, type WorkerRenderRequest } from '../src/worker/office-worker'
import { createWorkerMessageHandler } from '../src/worker/workerMessages'
import { OfficePackage } from '../src/core/zip'
import { parseDocx } from '../src/docx/parse'
import { CT_TYPES, ROOT_RELS } from '../src/testdata/ooxml-builders'
import { docxModel, fakePaintables, mockViewerLayout } from './helpers/paged-viewer'

afterEach(() => { cleanup(); vi.restoreAllMocks() })

const callsOf = (spy: { mock: { calls: unknown[][] } }) => spy.mock.calls.map(c => c[1] as paint.PaintOptions | undefined)

describe('OfficeDoc officeMath', () => {
  it('passes officeMath: true to getPaintables, and omits the option when turned off', async () => {
    const restore = mockViewerLayout({ width: 800, height: 600 })
    const spy = vi.spyOn(paint, 'getPaintables').mockImplementation(async () => fakePaintables([{ w: 800, h: 1000, text: 'x' }]))
    try {
      const on = render(<OfficeDoc document={docxModel(['x'])} officeMath />)
      await waitFor(() => expect(spy).toHaveBeenCalled())
      expect(callsOf(spy).every(o => o?.officeMath === true)).toBe(true)
      on.unmount()
      spy.mockClear()
      const off = render(<OfficeDoc document={docxModel(['x'])} officeMath={false} />)
      await waitFor(() => expect(spy).toHaveBeenCalled())
      expect(callsOf(spy).every(o => o !== undefined && !('officeMath' in o))).toBe(true)
      off.unmount()
    } finally { restore() }
  })

  it('changing officeMath re-runs getPaintables for the same document', async () => {
    const restore = mockViewerLayout({ width: 800, height: 600 })
    const spy = vi.spyOn(paint, 'getPaintables').mockImplementation(async () => fakePaintables([{ w: 800, h: 1000, text: 'x' }]))
    try {
      const doc = docxModel(['x'])
      const ui = render(<OfficeDoc document={doc} officeMath={false} />)
      await waitFor(() => expect(spy).toHaveBeenCalledTimes(1))
      ui.rerender(<OfficeDoc document={doc} officeMath />)
      await waitFor(() => expect(callsOf(spy).some(o => o?.officeMath === true)).toBe(true))
      expect(spy.mock.calls.length).toBeGreaterThanOrEqual(2)
    } finally { restore() }
  })

  it('OfficeFile forwards officeMath to the OfficeDoc it renders', async () => {
    const restore = mockViewerLayout({ width: 800, height: 600 })
    const spy = vi.spyOn(paint, 'getPaintables').mockImplementation(async () => fakePaintables([{ w: 800, h: 1000, text: 'x' }]))
    try {
      const zip = new JSZip()
      zip.file('[Content_Types].xml', CT_TYPES)
      zip.file('_rels/.rels', ROOT_RELS)
      zip.file('word/document.xml', '<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body><w:p><w:r><w:t>x</w:t></w:r></w:p><w:sectPr><w:pgSz w:w="12240" w:h="15840"/></w:sectPr></w:body></w:document>')
      zip.file('word/_rels/document.xml.rels', '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"></Relationships>')
      const bytes = await zip.generateAsync({ type: 'uint8array' })
      render(<OfficeFile data={bytes} officeMath />)
      await waitFor(() => expect(callsOf(spy).some(o => o?.officeMath === true)).toBe(true))
    } finally { restore() }
  })
})

describe('worker officeMath', () => {
  async function tinyDocx(): Promise<Uint8Array> {
    const zip = new JSZip()
    zip.file('[Content_Types].xml', CT_TYPES)
    zip.file('_rels/.rels', ROOT_RELS)
    zip.file('word/document.xml', '<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body><w:p><w:r><w:t>Hi</w:t></w:r></w:p><w:sectPr><w:pgSz w:w="12240" w:h="15840"/></w:sectPr></w:body></w:document>')
    zip.file('word/_rels/document.xml.rels', '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"></Relationships>')
    return zip.generateAsync({ type: 'uint8array' })
  }
  const env = (seen: Array<paint.PaintOptions | undefined>) => ({
    async createCanvas(w: number, h: number) { return createCanvas(Math.max(1, Math.ceil(w)), Math.max(1, Math.ceil(h))) },
    async toBitmap(c: unknown) { return c as ImageBitmap },
    async parse(_f: 'docx', source: Uint8Array) { return parseDocx(await OfficePackage.load(source)) },
    async paintables(doc: never, options: never) { seen.push(options); return paint.getPaintables(doc, options) },
  })

  it('handleWorkerRequest hands options.officeMath to getPaintables', async () => {
    const seen: Array<paint.PaintOptions | undefined> = []
    const source = await tinyDocx()
    const req: WorkerRenderRequest = { id: 1, kind: 'render-page', format: 'docx', source: source.buffer as ArrayBuffer, index: 0, options: { officeMath: true } }
    const res = await handleWorkerRequest(req, env(seen) as never)
    expect(res.ok).toBe(true)
    expect(seen[0]?.officeMath).toBe(true)
  })

  it('the production worker env passes officeMath on to getPaintables (and nothing else changes)', async () => {
    const spy = vi.spyOn(paint, 'getPaintables').mockImplementation(async () => fakePaintables([{ w: 10, h: 10 }]))
    const posted: unknown[] = []
    const handle = createWorkerMessageHandler((m) => { posted.push(m) })
    const source = await tinyDocx()
    handle({ data: { id: 1, kind: 'render-page', format: 'docx', source: source.buffer, index: 0, options: { officeMath: true } } })
    await waitFor(() => expect(spy).toHaveBeenCalled())
    expect((spy.mock.calls[0]![1] as paint.PaintOptions).officeMath).toBe(true)
  })

  it('render options with officeMath survive structured clone', () => {
    const options = { officeMath: true, watermark: { text: 'draft' } }
    expect(structuredClone(options)).toEqual(options)
  })
})

describe('OfficeFile officeMath for a presentation', () => {
  it('forwards officeMath to getPaintables for a .pptx, and omits it when turned off', async () => {
    const restore = mockViewerLayout({ width: 800, height: 600 })
    const spy = vi.spyOn(paint, 'getPaintables').mockImplementation(async () => fakePaintables([{ w: 800, h: 600, text: 'x' }]))
    try {
      const bytes = await buildChartDocument('pptx', [{ name: 'eq', choice: 'omml' }])
      const on = render(<OfficeFile data={bytes} officeMath />)
      await waitFor(() => expect(callsOf(spy).some(o => o?.officeMath === true)).toBe(true))
      expect(callsOf(spy).every(o => o?.officeMath === true)).toBe(true)
      on.unmount()
      spy.mockClear()
      render(<OfficeFile data={bytes} officeMath={false} />)
      await waitFor(() => expect(spy).toHaveBeenCalled())
      expect(callsOf(spy).every(o => o !== undefined && !('officeMath' in o))).toBe(true)
    } finally { restore() }
  })
})

import { buildChartDocument } from '../src/testdata/chart-gallery'
import { parsePptx } from '../src/pptx/parse'

describe('worker officeMath for a presentation', () => {
  it('handleWorkerRequest hands options.officeMath to getPaintables for a .pptx', async () => {
    const seen: Array<paint.PaintOptions | undefined> = []
    const source = await buildChartDocument('pptx', [{ name: 'eq', choice: 'omml' }])
    const env = {
      async createCanvas(w: number, h: number) { return createCanvas(Math.max(1, Math.ceil(w)), Math.max(1, Math.ceil(h))) },
      async toBitmap(c: unknown) { return c as ImageBitmap },
      async parse(_f: 'pptx', bytes: Uint8Array) { return parsePptx(await OfficePackage.load(bytes)) },
      async paintables(_doc: never, options: never) { seen.push(options); return fakePaintables([{ w: 10, h: 10 }]) },
    }
    const req: WorkerRenderRequest = { id: 1, kind: 'render-page', format: 'pptx', source: source.buffer as ArrayBuffer, index: 0, options: { officeMath: true } }
    const res = await handleWorkerRequest(req, env as never)
    expect(res.ok).toBe(true)
    expect(seen[0]?.officeMath).toBe(true)
  })
})

describe('officeMath is on unless a host turns it off', () => {
  it('OfficeDoc asks for drawn equations by default, and omits the option with officeMath={false}', async () => {
    const restore = mockViewerLayout({ width: 800, height: 600 })
    const spy = vi.spyOn(paint, 'getPaintables').mockImplementation(async () => fakePaintables([{ w: 800, h: 1000, text: 'x' }]))
    try {
      const on = render(<OfficeDoc document={docxModel(['x'])} />)
      await waitFor(() => expect(spy).toHaveBeenCalled())
      expect(callsOf(spy).every(o => o?.officeMath === true)).toBe(true)
      on.unmount()
      spy.mockClear()
      const off = render(<OfficeDoc document={docxModel(['x'])} officeMath={false} />)
      await waitFor(() => expect(spy).toHaveBeenCalled())
      expect(callsOf(spy).every(o => o !== undefined && !('officeMath' in o))).toBe(true)
      off.unmount()
    } finally { restore() }
  })

  it('OfficeFile draws a presentation\'s equations by default, and not with officeMath={false}', async () => {
    const restore = mockViewerLayout({ width: 800, height: 600 })
    const spy = vi.spyOn(paint, 'getPaintables').mockImplementation(async () => fakePaintables([{ w: 800, h: 600, text: 'x' }]))
    try {
      const bytes = await buildChartDocument('pptx', [{ name: 'eq', choice: 'omml' }])
      const on = render(<OfficeFile data={bytes} />)
      await waitFor(() => expect(callsOf(spy).some(o => o?.officeMath === true)).toBe(true))
      expect(callsOf(spy).every(o => o?.officeMath === true)).toBe(true)
      on.unmount()
      spy.mockClear()
      render(<OfficeFile data={bytes} officeMath={false} />)
      await waitFor(() => expect(spy).toHaveBeenCalled())
      expect(callsOf(spy).every(o => o !== undefined && !('officeMath' in o))).toBe(true)
    } finally { restore() }
  })

  it('the paint option itself stays opt-in: no option, no math context', async () => {
    const zip = new JSZip()
    zip.file('[Content_Types].xml', CT_TYPES)
    zip.file('_rels/.rels', ROOT_RELS)
    zip.file('word/document.xml', '<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math"><w:body><w:p><m:oMath><m:r><m:t>x</m:t></m:r></m:oMath></w:p></w:body></w:document>')
    const doc = await parseDocx(await OfficePackage.load(await zip.generateAsync({ type: 'uint8array' })))
    expect(docHasMath(doc)).toBe(true)
    expect(await paint.mathLayoutOptions(doc)).toBeUndefined()
    expect(await paint.mathLayoutOptions(doc, {})).toBeUndefined()
  })
})

import { docHasMath } from '../src/docx/math-blocks'
