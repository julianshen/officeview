import { describe, test, expect } from 'vitest'
import { render, waitFor } from '@testing-library/react'
import { createRef } from 'react'
import { OfficeDoc } from '../src/components/OfficeDoc'
import type { OfficeViewerHandle } from '../src/components/present'
import { OfficePackage } from '../src/core/zip'
import { parseDocx } from '../src/docx/parse'
import { parseXlsx } from '../src/xlsx/parse'
import { buildDocx, buildXlsx } from '../src/testdata/ooxml-builders'

describe('the viewer handle controller()', () => {
  test('the handle exposes controller() resolving to a controller for a docx', async () => {
    const doc = await parseDocx(await OfficePackage.load(await buildDocx([{ runs: [{ text: 'alpha beta' }] }])))
    const ref = createRef<OfficeViewerHandle>()
    const utils = render(<OfficeDoc ref={ref} document={doc} />)
    await waitFor(() => expect(ref.current).toBeTruthy())
    const controller = await ref.current!.controller()
    expect(typeof controller.outline).toBe('function')
    utils.unmount()
  })

  test('controller() on an interactive sheet rejects not-supported until stage 2', async () => {
    const book = await parseXlsx(await OfficePackage.load(await buildXlsx([{ name: 'S1', rows: [{ r: 1, cells: [{ ref: 'A1', v: 'x' }] }] }])))
    const ref = createRef<OfficeViewerHandle>()
    const utils = render(<OfficeDoc ref={ref} document={book} interactiveSheets />)
    await waitFor(() => expect(ref.current).toBeTruthy())
    const failure = await ref.current!.controller().then(() => null, (e: unknown) => e)
    expect(failure).toBeInstanceOf(Error)
    expect((failure as Error).message.startsWith('not-supported')).toBe(true)
    utils.unmount()
  })
})
