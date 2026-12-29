/** A file's own default Asian font and language settings, read from what the content policy leaves of the package. */
import { describe, expect, it } from 'bun:test'
import { OfficePackage } from '../../src/core/zip'
import { readCjkDefaults } from '../src/cjk-document'
import { admit, projectPackage } from '../src/policy'
import { cjkDocx, cjkPptx, cjkXlsx, type DocxOptions, type XlsxOptions } from './fixtures/cjk-files'

async function defaultsOf(bytes: Uint8Array) {
  const admitted = admit(bytes)
  if (!admitted.ok) throw new Error(admitted.code)
  const { pkg } = await projectPackage(await OfficePackage.load(bytes), admitted.format, 'visible-only')
  return readCjkDefaults(pkg, admitted.format)
}

describe('Word', () => {
  const cases: Array<[string, Omit<DocxOptions, 'lines'>, object]> = [
    ['document default', { defaultFont: 'MS Mincho' }, { font: 'ja-JP' }],
    ['theme', { themeFont: '新細明體' }, { font: 'zh-TW' }],
    ['default before theme', { defaultFont: '바탕', themeFont: '新細明體' }, { font: 'ko-KR' }],
    ['theme behind an unlisted default', { defaultFont: 'Calibri', themeFont: '新細明體' }, { font: 'zh-TW' }],
    ['theme language before default language', { themeLang: 'ja-JP', defaultLang: 'zh-CN' }, { setting: 'ja-JP' }],
    ['default language', { defaultLang: 'zh-TW' }, { setting: 'zh-TW' }],
    ['font and setting both', { defaultFont: 'SimSun', themeLang: 'ja-JP' }, { font: 'zh-CN', setting: 'ja-JP' }],
    ['none', {}, {}],
    ['no styles or settings part', { parts: { 'word/styles.xml': undefined, 'word/settings.xml': undefined, 'word/_rels/document.xml.rels': undefined } }, {}],
    ['settings part missing, styles kept', { defaultFont: 'SimSun', parts: { 'word/settings.xml': undefined } }, { font: 'zh-CN' }],
  ]
  it.each(cases)('%s', async (_name, o, want) => expect(await defaultsOf(await cjkDocx({ lines: [], ...o }))).toEqual(want))

  it('a part that cannot be read counts as absent', async () => {
    const pkg = await OfficePackage.load(await cjkDocx({ lines: [], defaultFont: 'SimSun', themeLang: 'ja-JP' }))
    const xml = pkg.xml.bind(pkg)
    pkg.xml = (path) => path === 'word/settings.xml' ? Promise.reject(new Error('unreadable')) : xml(path)
    expect(await readCjkDefaults(pkg, 'docx')).toEqual({ font: 'zh-CN' })
  })
})

describe('Excel', () => {
  const cases: Array<[Omit<XlsxOptions, 'lines'>, object]> = [
    [{ defaultFont: '新細明體' }, { font: 'zh-TW' }], [{ charset: 128 }, { setting: 'ja-JP' }], [{ charset: 129 }, { setting: 'ko-KR' }],
    [{ charset: 134 }, { setting: 'zh-CN' }], [{ charset: 136 }, { setting: 'zh-TW' }], [{ charset: 0 }, {}], [{}, {}],
    [{ parts: { 'xl/styles.xml': undefined } }, {}],
  ]
  it.each(cases)('%o', async (o, want) => expect(await defaultsOf(await cjkXlsx({ lines: [], ...o }))).toEqual(want))
})

it('PowerPoint has none: its text carries its own language', async () => expect(await defaultsOf(await cjkPptx({ lines: [] }))).toEqual({}))
