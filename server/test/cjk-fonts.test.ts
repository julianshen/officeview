/** The font table: a Chinese, Japanese or Korean font name gives a language and a style, and the order languages win in. */
import { expect, it } from 'bun:test'
import { chooseLanguage, cjkFont, cjkLanguage, needsCjkFont, serverLanguage } from '../src/cjk-fonts'

it.each([
  ['SimSun', 'zh-CN', 'serif'], ['宋体', 'zh-CN', 'serif'], ['新宋体', 'zh-CN', 'serif'], ['仿宋', 'zh-CN', 'serif'], ['楷体', 'zh-CN', 'serif'],
  ['Microsoft YaHei', 'zh-CN', 'sans'], ['微软雅黑', 'zh-CN', 'sans'], ['黑体', 'zh-CN', 'sans'], ['等线', 'zh-CN', 'sans'], ['PingFang SC', 'zh-CN', 'sans'],
  ['PMingLiU', 'zh-TW', 'serif'], ['新細明體', 'zh-TW', 'serif'], ['細明體', 'zh-TW', 'serif'], ['標楷體', 'zh-TW', 'serif'], ['微軟正黑體', 'zh-TW', 'sans'],
  ['MingLiU_HKSCS', 'zh-HK', 'serif'], ['細明體_HKSCS', 'zh-HK', 'serif'], ['PingFang HK', 'zh-HK', 'sans'],
  ['MS Mincho', 'ja-JP', 'serif'], ['ＭＳ 明朝', 'ja-JP', 'serif'], ['ＭＳ Ｐ明朝', 'ja-JP', 'serif'], ['游明朝', 'ja-JP', 'serif'],
  ['ＭＳ Ｐゴシック', 'ja-JP', 'sans'], ['MS UI Gothic', 'ja-JP', 'sans'], ['游ゴシック', 'ja-JP', 'sans'], ['メイリオ', 'ja-JP', 'sans'],
  ['Batang', 'ko-KR', 'serif'], ['바탕', 'ko-KR', 'serif'], ['바탕체', 'ko-KR', 'serif'], ['궁서', 'ko-KR', 'serif'], ['맑은 고딕', 'ko-KR', 'sans'], ['굴림', 'ko-KR', 'sans'], ['돋움', 'ko-KR', 'sans'],
  ['Noto Serif CJK TC', 'zh-TW', 'serif'], ['Source Han Sans K', 'ko-KR', 'sans'], ['@simsun', 'zh-CN', 'serif'],
] as const)('%s', (name, language, style) => expect(cjkFont(name)).toEqual({ language, style }))
it('knows no other font', () => { for (const n of ['Calibri', 'Arial', 'sans-serif', '', undefined]) expect(cjkFont(n)).toBeUndefined() })
it('reads language names', () => {
  const of = (...t: string[]) => t.map(cjkLanguage)
  expect(of('zh', 'zh-Hans', 'zh_SG', 'zh-CN')).toEqual(['zh-CN', 'zh-CN', 'zh-CN', 'zh-CN'])
  expect(of('zh_TW.UTF-8', 'zh-Hant', 'zh-Hant-HK', 'zh-MO')).toEqual(['zh-TW', 'zh-TW', 'zh-HK', 'zh-HK'])
  expect(of('ja', 'ja_JP.eucJP', 'ko-KR')).toEqual(['ja-JP', 'ja-JP', 'ko-KR'])
  expect(of('en-US', 'C.UTF-8', 'inherit', '')).toEqual([undefined, undefined, undefined, undefined])
})
it('reads a hostile language name in linear time', () => {
  const started = performance.now()
  expect(cjkLanguage('zh-' + '.\n'.repeat(200_000))).toBe('zh-CN')
  expect(cjkLanguage('.\n'.repeat(200_000))).toBeUndefined()
  expect(performance.now() - started).toBeLessThan(500)
})
it('takes the first evidence in the design order', () => {
  const font = { language: 'ja-JP', style: 'serif' } as const, file = { font: 'zh-TW', setting: 'zh-CN' } as const, server = 'ko-KR' as const
  expect(chooseLanguage({ requested: 'zh-HK', font, file, server })).toBe('zh-HK')
  expect(chooseLanguage({ requested: 'en-US', font, file, server })).toBe('ja-JP')
  expect(chooseLanguage({ requested: 'inherit', file, server })).toBe('zh-TW')
  expect(chooseLanguage({ requested: 'inherit', file: { setting: 'zh-CN' }, server })).toBe('ko-KR')
  expect(chooseLanguage({ requested: 'inherit', file: { setting: 'zh-CN' } })).toBe('zh-CN')
  expect(chooseLanguage({ requested: 'en-US' })).toBe('en-US')
  expect(chooseLanguage({ requested: 'inherit' })).toBe('inherit')
})
it('finds text the font pack cannot draw', () => {
  for (const t of ['a直', 'かな', '한국', 'ㄅ', '。', 'Ａ', '𠀋']) expect(needsCjkFont(t)).toBe(true)
  for (const t of ['', 'Größe', '“quoted” – 1…', 'ไทย', 'עברית']) expect(needsCjkFont(t)).toBe(false)
})
it('reads the server language as the canvas does: LC_ALL, then LANG', () => {
  expect(serverLanguage({ LANG: 'ja_JP.UTF-8' })).toBe('ja-JP')
  expect(serverLanguage({ LANG: 'ja_JP.UTF-8', LC_ALL: 'zh_TW.UTF-8' })).toBe('zh-TW')
  expect(serverLanguage({ LANG: 'ja_JP.UTF-8', LC_ALL: '' })).toBe('ja-JP')
  expect(serverLanguage({ LANG: 'ja_JP.UTF-8', LC_ALL: 'C' })).toBeUndefined()
  expect(serverLanguage({})).toBeUndefined()
})
