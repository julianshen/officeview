import JSZip from 'jszip'
import { afterEach, describe, expect, it, vi } from 'vitest'
import { loadOfficeFile } from '../src/components/OfficeFile'
import { documentNotices, loadOfficeSource } from '../src/components/loadOfficeSource'
import { COMPAT_NOTICE, DAMAGED_NOTICE } from '../src/components/largeSource'
import { errors } from '../src/i18n/en/errors'
import { load } from '../src/i18n/load'
import de from '../src/i18n/locales/de'
import { mainErrorText } from '../src/i18n/mainErrors'
import { buildDocx } from '../src/testdata/ooxml-builders'
import { valueCells, xlsxBytes, xlsxEntries } from './helpers/xlsx-package'
import { buildZip } from './helpers/zip-builder'

const WORD_MAIN = 'application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml'
const typesNaming = (content: string) => `<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Override PartName="/word/document.xml" ContentType="${content}"/></Types>`
const junk = () => new Uint8Array([1, 2, 3, 4, 5])

function zip(files: Record<string, string>): Promise<Uint8Array<ArrayBuffer>> {
  const z = new JSZip()
  for (const [name, data] of Object.entries(files)) z.file(name, data, { compression: 'DEFLATE' })
  return z.generateAsync({ type: 'uint8array' }) as Promise<Uint8Array<ArrayBuffer>>
}
/** The start of every old .doc and every password-protected file. */
function compoundFile(): Uint8Array<ArrayBuffer> {
  const b = new Uint8Array(1024)
  b.set([0xd0, 0xcf, 0x11, 0xe0, 0xa1, 0xb1, 0x1a, 0xe1])
  return b
}
async function rejection(source: Parameters<typeof loadOfficeFile>[0]): Promise<Error> {
  try { await loadOfficeFile(source) } catch (e) { return e as Error }
  throw new Error('the file opened')
}

afterEach(() => { vi.restoreAllMocks() })

describe('an error raised while opening a file', () => {
  it.each<[string, () => Promise<Parameters<typeof loadOfficeFile>[0]> | Parameters<typeof loadOfficeFile>[0], string]>([
    ['random bytes', junk, 'errors.notOffice'],
    ['random bytes in a Blob', () => new Blob([junk()]), 'errors.notOffice'],
    ['random bytes in a download', () => new Response(junk()), 'errors.notOffice'],
    ['an empty file', () => new Uint8Array(), 'errors.notOffice'],
    ['half a docx', async () => { const b = await buildDocx([{ runs: [{ text: 'x' }] }]); return b.slice(0, b.length >> 1) }, 'errors.notOffice'],
    ['a password-protected file or an old .doc', compoundFile, 'errors.notOffice'],
    ['a docx without its main part', () => zip({ '[Content_Types].xml': typesNaming(WORD_MAIN) }), 'errors.damaged'],
    ['broken XML', () => zip({ '[Content_Types].xml': '<Types', 'word/document.xml': '<w:doc' }), 'errors.damaged'],
    ['a part with nothing in it', () => buildZip([...xlsxEntries({}), { name: 'xl/styles.xml', data: '<styleSheet/>' }]).bytes, 'errors.damaged'],
    ['a zip that is not an Office file', () => zip({ 'a.txt': 'a' }), 'errors.unknownFile'],
    ['an .ods', () => zip({ mimetype: 'application/vnd.oasis.opendocument.spreadsheet', 'content.xml': '<a/>' }), 'errors.openDocument'],
    ['content types over the size limit', () => zip({ '[Content_Types].xml': `<Types>${' '.repeat(4 * 1024 * 1024 + 1)}</Types>` }), 'errors.notOpened'],
    ['HTTP 404', () => new Response('', { status: 404, statusText: 'Not Found' }), 'errors.download'],
  ])('%s', async (_name, source, id) => {
    const e = await rejection(await source())
    expect(mainErrorText(e.message)?.id, e.message).toBe(id)
    expect((await load('en-US')).error(e)).toBe(e.message)
    const german = (await load('de')).error(e)
    expect(german).not.toBe(e.message)
    expect(german).not.toContain('Diese Datei konnte nicht geöffnet werden. (')
  })

  it('is shown with a general line when it is not a known one', async () => {
    expect((await load('de')).error(new Error('odd'))).toBe('Diese Datei konnte nicht geöffnet werden. (odd)')
    expect((await load('de')).error('odd')).toBe('Diese Datei konnte nicht geöffnet werden. (odd)')
    expect((await load('en-US')).error(new Error('odd'))).toBe('odd')
  })
  it('is worded from the id it carries, before its English message', async () => {
    const e = Object.assign(new Error('HTTP 404 while downloading the document'), { text: { id: 'errors.openDocument', args: { kind: 'chart' } } })
    expect((await load('de')).error(e)).toContain('OpenDocument-Typ (chart)')
  })
  it('uses the host text first', async () => {
    expect((await load('de')).error(new Error('odd'), { 'errors.open': ({ detail }) => `Mine: ${detail}` })).toBe('Mine: odd')
  })
})

describe('load notices', () => {
  /** Two content types parts: the strict reader refuses the package, the older one opens it. */
  const damaged = async () => loadOfficeFile(buildZip([{ name: '[Content_Types].xml', data: typesNaming(WORD_MAIN) }, ...xlsxEntries({})]).bytes)
  const large = async () => loadOfficeSource(new Blob([xlsxBytes({ sheetData: valueCells(500) }) as BlobPart]), { limits: { object: { compressedBytes: 1 }, paged: { compressedBytes: 1 } } } as never)

  it.each([['damaged', damaged, 'errors.maybeDamaged'], ['large', large, 'errors.compatibility']] as const)('a %s workbook', async (_name, open, id) => {
    const doc = await open()
    expect((await load('de')).notices(doc)).toContain(de[id])
    expect(documentNotices(doc)).toEqual((await load('en-US')).notices(doc))
    expect(documentNotices(doc)).not.toContain(de[id])
  })
  it('a notice without an id stays as it is', async () => {
    const doc = { diagnostics: [{ feature: 'cached-value-policy', message: 'Saved values' }] } as never
    expect((await load('de')).notices(doc)).toEqual(['Saved values'])
  })
})

describe('choosing the language', () => {
  it('without one, gives English and no tag', async () => {
    const t = await load()
    expect(t.tag).toBeUndefined()
    expect(t.table).toEqual({})
  })
  it('zh-HK uses its own entries, then zh-TW', async () => {
    const [hk, tw] = [await load('zh-HK'), await load('zh-TW')]
    expect(hk.tag).toBe('zh-HK')
    expect(hk.table['core.macros']).toBe(tw.table['core.macros'])
    expect(hk.table['core.tooLargeWhy']).not.toBe(tw.table['core.tooLargeWhy'])
  })
  it('an unsupported tag gives American English and one console warning', async () => {
    const warn = vi.spyOn(console, 'warn').mockImplementation(() => {})
    expect((await load('fr')).tag).toBe('en-US')
    await load('fr')
    expect(warn).toHaveBeenCalledTimes(1)
    expect(warn.mock.calls[0]![0]).toContain('"fr"')
  })
})

it('the notices written where a file is opened are the English of their messages', () => {
  expect([COMPAT_NOTICE, DAMAGED_NOTICE]).toEqual([errors['errors.compatibility'], errors['errors.maybeDamaged']])
})
