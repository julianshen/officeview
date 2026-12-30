/**
 * Chinese, Japanese and Korean fonts (docs/superpowers/specs/2026-12-29-server-cjk-fonts-design.md). The host draws
 * their text with Noto CJK: the canvas language picks the regional shapes, and the family picks serif or sans.
 */
import { isEastAsianScript } from '../../src/docx/east-asian'

export type CjkLanguage = 'zh-CN' | 'zh-TW' | 'zh-HK' | 'ja-JP' | 'ko-KR'
export interface CjkFont { language: CjkLanguage; style: 'serif' | 'sans' }
/** What a file says about its Asian text: `font`, the language of its default Asian font; `setting`, its language settings. */
export interface CjkDefaults { font?: CjkLanguage; setting?: CjkLanguage }

/** Part of the layout fingerprint: raise it when the table, the families or the order changes what is drawn. */
export const CJK_TABLE_VERSION = 2

/** The installed families. Skia lists each once, under its Japanese name, for all five regions. */
export const NOTO = { serif: 'Noto Serif CJK JP', sans: 'Noto Sans CJK JP' } as const

/** Brush fonts (KaiTi, DFKai-SB, Gungsuh) count as serif, the nearer of the two styles. */
const FAMILIES: Record<CjkLanguage, Record<CjkFont['style'], readonly string[]>> = {
  'zh-CN': {
    serif: ['SimSun', '宋体', 'NSimSun', '新宋体', 'SimSun-ExtB', 'FangSong', '仿宋', 'KaiTi', '楷体', 'Songti SC', 'STSong', 'Noto Serif SC', 'Noto Serif CJK SC', 'Source Han Serif SC'],
    sans: ['Microsoft YaHei', '微软雅黑', 'Microsoft YaHei UI', 'SimHei', '黑体', 'DengXian', '等线', 'DengXian Light', '等线 Light', 'PingFang SC', 'Heiti SC', 'Noto Sans SC', 'Noto Sans CJK SC', 'Source Han Sans SC'],
  },
  'zh-TW': {
    serif: ['PMingLiU', '新細明體', 'MingLiU', '細明體', 'PMingLiU-ExtB', 'MingLiU-ExtB', 'DFKai-SB', '標楷體', 'Songti TC', 'Noto Serif TC', 'Noto Serif CJK TC', 'Source Han Serif TC'],
    sans: ['Microsoft JhengHei', '微軟正黑體', 'Microsoft JhengHei UI', 'PingFang TC', 'Heiti TC', 'Noto Sans TC', 'Noto Sans CJK TC', 'Source Han Sans TC'],
  },
  'zh-HK': {
    serif: ['MingLiU_HKSCS', '細明體_HKSCS', 'PMingLiU_HKSCS', '新細明體_HKSCS', 'MingLiU_HKSCS-ExtB', 'Noto Serif HK', 'Noto Serif CJK HK', 'Source Han Serif HC'],
    sans: ['PingFang HK', 'Noto Sans HK', 'Noto Sans CJK HK', 'Source Han Sans HC'],
  },
  'ja-JP': {
    serif: ['MS Mincho', 'MS 明朝', 'MS PMincho', 'MS P明朝', 'Yu Mincho', '游明朝', 'Hiragino Mincho Pro', 'Hiragino Mincho ProN', 'ヒラギノ明朝 Pro', 'ヒラギノ明朝 ProN', 'Noto Serif JP', 'Noto Serif CJK JP', 'Source Han Serif'],
    sans: ['MS Gothic', 'MS ゴシック', 'MS PGothic', 'MS Pゴシック', 'MS UI Gothic', 'Yu Gothic', '游ゴシック', 'Yu Gothic UI', 'Yu Gothic Light', '游ゴシック Light', 'Meiryo', 'メイリオ', 'Meiryo UI', 'Hiragino Sans', 'Hiragino Kaku Gothic Pro', 'Hiragino Kaku Gothic ProN', 'ヒラギノ角ゴ Pro', 'ヒラギノ角ゴ ProN', 'Noto Sans JP', 'Noto Sans CJK JP', 'Source Han Sans'],
  },
  'ko-KR': {
    serif: ['Batang', '바탕', 'BatangChe', '바탕체', 'Gungsuh', '궁서', 'GungsuhChe', '궁서체', 'Noto Serif KR', 'Noto Serif CJK KR', 'Source Han Serif K'],
    sans: ['Malgun Gothic', '맑은 고딕', 'Gulim', '굴림', 'GulimChe', '굴림체', 'Dotum', '돋움', 'DotumChe', '돋움체', 'Apple SD Gothic Neo', 'Noto Sans KR', 'Noto Sans CJK KR', 'Source Han Sans K'],
  },
}

/** One spelling per name: full-width letters and half-width kana folded, case ignored, a vertical font's `@` dropped. */
const fold = (family: string) => family.normalize('NFKC').trim().replace(/^@/, '').toLowerCase()

const TABLE = new Map<string, CjkFont>()
for (const [language, styles] of Object.entries(FAMILIES) as Array<[CjkLanguage, (typeof FAMILIES)[CjkLanguage]]>) {
  for (const style of ['serif', 'sans'] as const) for (const family of styles[style]) TABLE.set(fold(family), { language, style })
}

/** The language and style of a listed font, or undefined for any other. */
export function cjkFont(family: string | undefined): CjkFont | undefined {
  return family ? TABLE.get(fold(family)) : undefined
}

/** The region a language name stands for (BCP 47 `zh-Hant-HK`, or a POSIX locale `zh_HK.UTF-8`); undefined for any other language. */
export function cjkLanguage(tag: string | undefined): CjkLanguage | undefined {
  const [language, ...rest] = (tag ?? '').slice(0, 64).split(/[.@]/, 1)[0]!.toLowerCase().split(/[-_]/)
  if (language === 'ja') return 'ja-JP'
  if (language === 'ko') return 'ko-KR'
  if (language !== 'zh') return undefined
  if (rest.includes('hk') || rest.includes('mo')) return 'zh-HK'
  return rest.includes('tw') || rest.includes('hant') ? 'zh-TW' : 'zh-CN'
}

/** The server's own language, read in the order the canvas reads it for `lang = 'inherit'`. */
export function serverLanguage(env: Record<string, string | undefined> = process.env): CjkLanguage | undefined {
  return cjkLanguage(env.LC_ALL || env.LANG)
}

/** The server's language as the canvas gets it: `sr-RS` for `sr_RS.UTF-8`; `en-US` for any English and where none is set. */
export function serverTag(env: Record<string, string | undefined> = process.env): string {
  const own = cjkLanguage(env.LC_ALL || env.LANG)
  const [, language, country] = /^([a-z]{2,3})(?:[-_]([a-z]{2}))?(?![a-z])/i.exec(env.LC_ALL || env.LANG || '') ?? []
  if (own || !language || language.toLowerCase() === 'en') return own ?? 'en-US'
  return language.toLowerCase() + (country ? `-${country.toUpperCase()}` : '')
}

/** Whether a run's language can have letter forms of its own (Serbian italics): its text keeps it, and only Asian text
 * takes a region. English has none, and files name it on any text. */
export const hasOwnForms = (tag: string): boolean => tag !== '' && tag !== 'inherit' && !/^en\b/i.test(tag) && !cjkLanguage(tag)

/** The canvas language for the next text. `requested` is what the painter set: a run's own language, or `inherit`, which
 * is never passed on: the canvas would read it from more settings (`LANGUAGE`) than the layout fingerprint covers. */
export function chooseLanguage(o: { requested: string; font?: Pick<CjkFont, 'language'>; file?: CjkDefaults; server?: CjkLanguage; fallback?: string }): string {
  if (cjkLanguage(o.requested)) return o.requested
  return o.font?.language ?? o.file?.font ?? o.server ?? o.file?.setting ?? (o.requested === '' || o.requested === 'inherit' ? o.fallback ?? 'en-US' : o.requested)
}

/** Whether `text` holds a character no font of the pack has: Chinese, Japanese or Korean letters, marks and full-width forms. */
export function needsCjkFont(text: string): boolean {
  for (const ch of text) if (isEastAsianScript(ch.codePointAt(0)!)) return true
  return false
}

export type CjkScript = 'han' | 'kana' | 'hangul'
/** The scripts of the characters `needsCjkFont` finds; shared punctuation and full-width forms count as Chinese. */
export function cjkScripts(text: string): Set<CjkScript> {
  const scripts = new Set<CjkScript>()
  for (const ch of text) if (isEastAsianScript(ch.codePointAt(0)!)) scripts.add(/\p{sc=Hangul}/u.test(ch) ? 'hangul' : /[\p{sc=Hiragana}\p{sc=Katakana}]/u.test(ch) ? 'kana' : 'han')
  return scripts
}
