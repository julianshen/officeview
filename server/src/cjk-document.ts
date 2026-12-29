/**
 * What one file says about its Chinese, Japanese and Korean text, and the scope that carries it: every layout and
 * paint of a file runs inside `inDocument`, so the contexts it uses (its own or a shared measuring one) read the
 * defaults of the file they serve, also while two files' work interleaves on one worker.
 */
import { AsyncLocalStorage } from 'node:async_hooks'
import { attrs, getChildren, type XmlNode } from '../../src/core/xml'
import type { OfficePackage } from '../../src/core/zip'
import { readRunProperties, readTheme } from '../../src/docx/styles'
import { partRelationships } from '../../src/drawing/parts'
import { cjkFont, cjkLanguage, type CjkDefaults, type CjkLanguage } from './cjk-fonts'

const scope = new AsyncLocalStorage<CjkDefaults | undefined>()

/** Runs `fn`, and everything it awaits, with a file's defaults in force; `undefined` puts none in force. */
export const inDocument = <T>(defaults: CjkDefaults | undefined, fn: () => T): T => scope.run(defaults, fn)

export const currentDefaults = (): CjkDefaults | undefined => scope.getStore()

/** A part's XML; one that is missing or cannot be read says nothing. */
const partXml = (pkg: OfficePackage, path: string | undefined): Promise<XmlNode | undefined> =>
  path ? pkg.xml(path).catch(() => undefined) : Promise.resolve(undefined)

/** The `charset` values Excel stores with a font for the four legacy code pages. */
const CHARSETS: Readonly<Record<string, CjkLanguage>> = { 128: 'ja-JP', 129: 'ko-KR', 134: 'zh-CN', 136: 'zh-TW' }

async function docxDefaults(pkg: OfficePackage): Promise<{ font?: CjkLanguage; setting?: CjkLanguage }> {
  const related = [...(await partRelationships(pkg, 'word/document.xml')).values()]
  const target = (type: string) => related.find((r) => r.type?.endsWith(`/${type}`))?.path
  const [styles, themeRoot, settings] = await Promise.all([partXml(pkg, 'word/styles.xml'), partXml(pkg, target('theme')), partXml(pkg, target('settings') ?? 'word/settings.xml')])
  const run = getChildren(getChildren(getChildren(styles, 'docDefaults')[0], 'rPrDefault')[0], 'rPr')[0]
  const theme = readTheme(themeRoot)
  return {
    font: (cjkFont(readRunProperties(run, theme).runFonts?.eastAsia) ?? cjkFont(theme.fonts.get('minorEastAsia')))?.language,
    setting: cjkLanguage(attrs(getChildren(settings, 'themeFontLang')[0]).eastAsia) ?? cjkLanguage(attrs(getChildren(run, 'lang')[0]).eastAsia),
  }
}

async function xlsxDefaults(pkg: OfficePackage): Promise<{ font?: CjkLanguage; setting?: CjkLanguage }> {
  const root = await partXml(pkg, 'xl/styles.xml')
  const first = getChildren(getChildren(root, 'fonts')[0], 'font')[0]
  return { font: cjkFont(attrs(getChildren(first, 'name')[0]).val)?.language, setting: CHARSETS[String(attrs(getChildren(first, 'charset')[0]).val)] }
}

/** What a file says about its Asian text. A PowerPoint file says it on each run, which the painter passes on itself. */
export async function readCjkDefaults(pkg: OfficePackage, format: 'docx' | 'xlsx' | 'pptx'): Promise<CjkDefaults> {
  const { font, setting } = format === 'docx' ? await docxDefaults(pkg) : format === 'xlsx' ? await xlsxDefaults(pkg) : {}
  return { ...(font ? { font } : {}), ...(setting ? { setting } : {}) }
}
