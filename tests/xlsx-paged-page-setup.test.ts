import { describe, expect, it } from 'vitest'
import { newSheetMetadata, sheetRecordEvents } from '../src/xlsx/storage/sheetRecords'
import { tokenizeBytes } from '../src/core/xml-stream'
import { pageMarginsFrom, pageSetupFrom } from '../src/xlsx/pageSetup'

const NS = 'xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"'
async function read(body: string) {
  const meta = newSheetMetadata()
  const events = sheetRecordEvents(meta, { partId: 'xl/worksheets/sheet1.xml', sharedStringCount: 0, dynamicIndices: new Set(), maxTextChars: 1000, onCell() {}, onRowEnd() {} })
  const bytes = new TextEncoder().encode(`<?xml version="1.0"?><worksheet ${NS}>${body}</worksheet>`)
  await tokenizeBytes((async function* () { yield bytes })(), events)
  return meta
}

describe('the paged reader keeps a sheet\'s print setup', () => {
  it('reads pageSetup, the fit-to-page flag and pageMargins as the resident parser does', async () => {
    const meta = await read('<sheetPr><pageSetUpPr fitToPage="1"/></sheetPr><sheetData><row r="1"><c r="A1"><v>1</v></c></row></sheetData>'
      + '<pageMargins left="0.25" right="0.25" top="0.5" bottom="0.5" header="0.3" footer="0.3"/><pageSetup paperSize="9" orientation="landscape" scale="80" fitToWidth="1" fitToHeight="0"/>')
    expect(meta.page).toEqual({
      setup: { paperSizeId: 9, orientation: 'landscape', scale: 80, fitToWidth: 1, fitToHeight: 0, fitToPage: true },
      margins: { left: 0.25, right: 0.25, top: 0.5, bottom: 0.5, header: 0.3, footer: 0.3 },
    })
  })
  it('a sheet with only the flag has a setup, and one with neither has none', async () => {
    expect((await read('<sheetPr><pageSetUpPr fitToPage="0"/></sheetPr><sheetData/>')).page).toEqual({ setup: { fitToPage: false } })
    expect((await read('<sheetData/>')).page).toBeUndefined()
  })
})

describe('page setup attributes', () => {
  it('drops what is not a number or an orientation, and defaults bad margins', () => {
    expect(pageSetupFrom({ paperSize: 'x', orientation: 'sideways', scale: '55' }, undefined)).toEqual({ scale: 55 })
    expect(pageMarginsFrom({ left: '-1', top: '1.25' })).toEqual({ left: 0.7, right: 0.7, top: 1.25, bottom: 0.75, header: 0.3, footer: 0.3 })
  })
})
