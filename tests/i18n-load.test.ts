import JSZip from 'jszip'
import { afterEach, describe, expect, it, vi } from 'vitest'
import { loadOfficeFile } from '../src/components/OfficeFile'
import { documentNotices, loadOfficeSource } from '../src/components/loadOfficeSource'
import { PackageError, type PackageErrorCode } from '../src/core/package-error'
import { errors } from '../src/i18n/en/errors'
import { load as loadText, type Loaded } from '../src/i18n/load'
import de from '../src/i18n/locales/de'
import { mainErrorText } from '../src/i18n/mainErrors'
import { StreamSessionError, type StreamErrorCode } from '../src/stream/remote/errors'
import { buildDocx } from '../src/testdata/ooxml-builders'
import { ImportRefusal } from '../src/xlsx/storage/importSession'
import { valueCells, xlsxBytes, xlsxEntries } from './helpers/xlsx-package'
import { buildZip } from './helpers/zip-builder'

const WORD_MAIN = 'application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml'
const typesNaming = (content: string) => `<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Override PartName="/word/document.xml" ContentType="${content}"/></Types>`
const junk = () => new Uint8Array([1, 2, 3, 4, 5])
async function load(locale?: string): Promise<Loaded> {
  const text = await loadText(locale)
  if (!text) throw new Error(`no text for ${locale}`)
  return text
}
type Id = keyof typeof errors
/** The German of a message that does not show its English. */
const german = (id: Id) => { const m = de[id] as string | (() => string) | undefined; return typeof m === 'function' ? m() : m ?? `no German for ${id}` }
/** A workbook whose sheet has damaged bytes. */
function damagedSheet(): Uint8Array<ArrayBuffer> {
  const b = xlsxBytes({ sheetData: valueCells(50) }).slice()
  const name = 'xl/worksheets/sheet1.xml'
  const at = new TextDecoder('latin1').decode(b).indexOf(name) + name.length
  b.fill(0xff, at + 2, at + 40)
  return b
}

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
    ['a character that XML does not allow', () => xlsxBytes({ sheetData: '<row r="1"><c r="A1" t="str"><v>&#0;</v></c></row>' }), 'errors.damaged'],
    ['a workbook with damaged bytes', damagedSheet, 'errors.damaged'],
    ['HTTP 404', () => new Response('', { status: 404, statusText: 'Not Found' }), 'errors.download'],
  ])('%s', async (_name, source, id) => {
    const e = await rejection(await source())
    expect(mainErrorText(e.message)?.id, e.message).toBe(id)
    expect((await load('en-US')).error(e)).toBe(e.message)
    const text = (await load('de')).error(e)
    expect(text).not.toBe(e.message)
    expect(text).not.toContain('Diese Datei konnte nicht geöffnet werden. (')
  })

  const refusal = (code: PackageErrorCode, message = 'odd') => new ImportRefusal(code, 'limit', message)
  it.each<[string, Error, Id]>([
    ...([['resource-limit', 'errors.tooLarge'], ['storage-error', 'errors.needsStorage'], ['quota', 'errors.storageFull']] as const)
      .flatMap(([code, id]): [string, Error, Id][] => [[`a refusal: ${code}`, refusal(code), id], [`a package: ${code}`, new PackageError(code, 'odd', 'xl/workbook.xml'), id]]),
    ...([
      ['session-expired', 'errors.sessionEnded'], ['revoked', 'errors.sessionEnded'], ['superseded', 'errors.sessionEnded'], ['closed', 'errors.sessionEnded'], ['session-rotated', 'errors.sessionEnded'],
      ['connect-failed', 'errors.connectFailed'], ['ready-timeout', 'errors.connectFailed'], ['auth-failed', 'errors.accessRefused'], ['policy-refused', 'errors.accessRefused'],
      ['rate-limited', 'errors.serverBusy'], ['unsupported-format', 'errors.streamFormat'],
    ] as const satisfies [StreamErrorCode, string][]).map(([code, id]): [string, Error, Id] => [`a stream: ${code}`, new StreamSessionError(code), id]),
  ])('%s is worded by its code, and in English says what it said', async (_name, e, id) => {
    expect((await load('de')).error(e)).toBe(german(id))
    expect((await load('en-US')).error(e)).toBe(e.message)
  })
  it('a file over a limit says it is too large', async () => {
    const e = await rejection(await zip({ '[Content_Types].xml': `<Types>${' '.repeat(4 * 1024 * 1024 + 1)}</Types>` }))
    expect(e.message).toMatch(/^This file was not opened: /)
    expect((await load('de')).error(e)).toBe(german('errors.tooLarge'))
  })
  it('a limit that mentions the central directory says too large, not that it is no Office file', async () => {
    expect((await load('de')).error(new PackageError('resource-limit', 'central directory of 9 bytes exceeds the limit of 8'))).toBe(german('errors.tooLarge'))
  })
  it.each<[string, string]>([
    ['end of central directory record not found', german('errors.notOffice')],
    ['This large spreadsheet could not be read: corrupt deflate stream: invalid distance (xl/workbook.xml)', german('errors.damaged')],
    ['odd', 'Diese Datei konnte nicht geöffnet werden. (odd)'],
  ])('a parse-error is worded by what it says: %s', async (message, text) => {
    expect((await load('de')).error(refusal('parse-error', message))).toBe(text)
  })
  it('a code the table does not know keeps the general line', async () => {
    expect((await load('de')).error(new StreamSessionError('manifest-invalid'))).toBe('Diese Datei konnte nicht geöffnet werden. (manifest-invalid)')
  })
  it("a host's own error with one of our codes is not one of ours", async () => {
    expect((await load('de')).error(Object.assign(new Error('odd'), { code: 'quota' }))).toBe('Diese Datei konnte nicht geöffnet werden. (odd)')
  })

  it('is shown with a general line when it is not a known one', async () => {
    expect((await load('de')).error(new Error('odd'))).toBe('Diese Datei konnte nicht geöffnet werden. (odd)')
    expect((await load('de')).error('odd')).toBe('Diese Datei konnte nicht geöffnet werden. (odd)')
    expect((await load('en-US')).error(new Error('odd'))).toBe('odd')
  })
  it.each([undefined, 'en-GB', 'de'])('is a text even when its message is not one (locale %s)', async (locale) => {
    for (const [name, code] of [['PackageError', 'quota'], ['StreamSessionError', 'connect-failed']]) {
      const said = (await load(locale))!.error({ name, code, message: { detail: 'full' } })
      expect(typeof said, `${name} ${code}: ${JSON.stringify(said)}`).toBe('string')
    }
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

  const limits = { rows: 1e9, cells: 1e9 }
  /** Its formulas do not fit in what is left for working them out, so the saved values are shown. */
  const saved = async () => loadOfficeSource(xlsxBytes({ sheetData: Array.from({ length: 15_000 }, (_, i) => `<row r="${i + 1}"><c r="A${i + 1}"><v>${i}</v></c><c r="B${i + 1}"><f>A${i + 1}+1</f><v>${i + 1}</v></c></row>`).join(''), fullCalcOnLoad: true }), { profile: 'D', limits: { object: limits } })
  /** One formula that gives too many values. */
  const spilling = async () => loadOfficeFile(xlsxBytes({ sheetData: '<row r="1"><c r="A1"><f>SEQUENCE(200000,1)</f></c></row>' }))
  const MC = 'xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"'
  const wrapped = async () => loadOfficeFile(buildZip(xlsxEntries({}).map((e) => e.name === 'xl/worksheets/sheet1.xml'
    ? { ...e, data: `<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" ${MC}><mc:AlternateContent><mc:Choice Requires="x"><sheetData><row r="1"><c r="A1"><v>1</v></c></row></sheetData></mc:Choice></mc:AlternateContent></worksheet>` } : e)).bytes)

  it.each([
    ['a damaged workbook', damaged, 'Diese Datei ist möglicherweise beschädigt; einige Inhalte können fehlerhaft sein'],
    ['a large workbook', large, 'Große Datei – im Kompatibilitätsmodus geöffnet'],
    ['a workbook too large to calculate', saved, 'Gespeicherte Werte werden angezeigt – 15.000 Formeln wurden nicht neu berechnet (Datei zu groß)'],
    ['a workbook with a formula over the limit', spilling, 'Gespeicherte Werte werden angezeigt – 1 Formel wurde nicht neu berechnet (Limit für die Formelauswertung erreicht)'],
    ['a workbook with hidden cell data', wrapped, 'Einige Zelldaten in xl/worksheets/sheet1.xml sind in mc:AlternateContent eingeschlossen und werden nicht angezeigt'],
  ])('%s says so in the language, and in English what it said', async (_name, open, text) => {
    const doc = await open()
    expect((await load('de')).notices(doc)).toEqual([text])
    expect(documentNotices(doc)).toHaveLength(1)
    expect((await load('en-US')).notices(doc)).toEqual(documentNotices(doc))
  }, 30_000)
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

