import { globSync, readFileSync } from 'node:fs'
import { act, cleanup, render, waitFor } from '@testing-library/react'
import { afterEach, describe, expect, it } from 'vitest'
import InteractiveSheetDoc from '../src/components/xlsx/InteractiveSheetDoc'
import { cfText } from '../src/components/xlsx/sheetWords'
import { marked } from '../src/debug/marked'
import { sheet } from '../src/i18n/en/sheet'
import { fmt } from '../src/i18n/fmt'
import de from '../src/i18n/locales/de'
import es from '../src/i18n/locales/es'
import ja from '../src/i18n/locales/ja'
import ko from '../src/i18n/locales/ko'
import zhCN from '../src/i18n/locales/zh-CN'
import zhTW from '../src/i18n/locales/zh-TW'
import { TextContext } from '../src/i18n/react'
import { EN, say } from '../src/i18n/say'
import type { TextSource } from '../src/i18n/types'
import { describeCfUnavailable, describeCfWin, type CfDescriptor } from '../src/xlsx/cf/describe'
import { CF_LIMITS } from '../src/xlsx/cf/limits'
import { FIRST_PAINT_TEST, FIRST_PAINT_WAIT } from './helpers/viewer-timing'
import { workbookOf } from './helpers/xlsx-find'

const source = (tag: string, table: object): TextSource => ({ tag, table: table as TextSource['table'], f: fmt(tag) })
const TW = source('zh-TW', zhTW), CN = source('zh-CN', zhCN)
const words = (what: CfDescriptor | undefined, s: TextSource = EN) => what && cfText(say(s, sheet), what.facts)

/** Every kind of description: its key, and the English and the Traditional Chinese of before. */
const CASES: [string, CfDescriptor | undefined, string, string][] = [
  ['cf-unavailable', describeCfUnavailable(), 'Conditional formatting unavailable', '無法使用設定格式化的條件'],
  ['cf-unavailable', describeCfWin({}, new Set(['fill']), undefined), 'Conditional formatting unavailable', '無法使用設定格式化的條件'],
  ['cf-unavailable', describeCfWin({}, undefined, 'cf-unsupported-rule'), 'Conditional formatting unavailable', '無法使用設定格式化的條件'],
  ['cf:fill', describeCfWin({ 'fill.bg': 'FFFFC7CE' }, undefined, undefined), 'Conditional formatting applied: fill', '已套用設定格式化的條件：填滿'],
  ['cf:border+fill+font+numfmt', describeCfWin({ 'numFmt.code': '0', 'font.bold': true, 'fill.bg': 'x', 'border.top': 'thin' }, undefined, undefined), 'Conditional formatting applied: border, fill, font, number format', '已套用設定格式化的條件：框線、填滿、字型、數值格式'],
  ['cf:dataBar', describeCfWin({}, undefined, undefined, undefined, { fraction: 0.72 }), 'Data bar, 72% of range', '資料橫條 72%'],
  ['cf:iconSet', describeCfWin({}, undefined, undefined, undefined, undefined, { bucket: 1, buckets: 3 }), 'Icon 2 of 3', '圖示 2/3'],
  ['cf:dataBar+iconSet', describeCfWin({}, undefined, undefined, undefined, { fraction: 0.72 }, { bucket: 1, buckets: 3 }), 'Data bar, 72% of range, Icon 2 of 3', '資料橫條 72%、圖示 2/3'],
  ['cf:colorScale', describeCfWin({}, undefined, undefined, { fraction: 0.72 }), 'Color scale, 72% of range', '色階 72%'],
]
afterEach(cleanup)

describe('what a screen reader hears about a conditional format', () => {
  it.each(CASES)('%s reads as before in English and in Traditional Chinese', (key, what, english, chinese) => {
    expect(what?.key).toBe(key)
    expect(words(what)).toBe(english)
    expect(words(what, TW)).toBe(chinese)
  })

  it('zh-CN is Simplified Chinese, and every language has its own words', () => {
    expect(words(CASES[5]![1], CN)).toBe('数据条 72%')
    expect(words(CASES[8]![1], CN)).toBe('色阶 72%')
    for (const [key, what, english] of CASES)
      for (const [tag, table] of Object.entries({ 'zh-CN': zhCN, 'zh-TW': zhTW, ja, ko, de, es })) expect(words(what, source(tag, table)), `${tag} ${key}`).not.toBe(english)
    for (const [key, what] of CASES) expect(words(what, source('de', marked)), key).toMatch(/^⟦.*⟧$/)
  })

  it('a description past the length limit is cut to its first part', () => {
    const long = (n: number) => 'x'.repeat(n), max = CF_LIMITS.descriptorUnits
    const over = (texts: Record<string, () => string>): TextSource => ({ ...EN, over: texts } as unknown as TextSource)
    expect(words(CASES[7]![1], over({ 'sheet.cfBarIcon': () => long(max + 1) }))).toBe('Data bar, 72% of range')
    expect(words(CASES[4]![1], over({ 'sheet.cfAppliedTo': () => long(max + 1) }))).toBe('Conditional formatting applied')
    expect(words(CASES[5]![1], over({ 'sheet.cfBar': () => long(max + 1) }))).toBe('Conditional formatting applied')
  })

  it('the language follows the interface, not the workbook, and changes in place', FIRST_PAINT_TEST, async () => {
    const doc = workbookOf([{ sheetId: 's', cells: [{ row: 0, col: 0, value: 1 }, { row: 1, col: 0, value: 9 }] }])
    const target = doc.sheets[0]!
    target.semantics = { ...target.semantics, locale: 'zh-TW' } as typeof target.semantics
    target.conditionalFormatting = { diagnostics: [], rules: [{ id: 0, priority: 1, documentOrder: 0, stopIfTrue: false, ranges: [{ firstRow: 0, lastRow: 1, firstCol: 0, lastCol: 0 }], writes: new Set(['fill']), dxf: { 'fill.bg': 'FFFFC7CE' },
      definition: { kind: 'cellIs', operator: 'greaterThan', operands: [{ kind: 'number', value: 5 }], dialect: 'base', formulas: [] } }] } as unknown as typeof target.conditionalFormatting
    const at = (s: TextSource) => <TextContext.Provider value={s}><InteractiveSheetDoc doc={doc} /></TextContext.Provider>
    const ui = render(at(EN)), cell = () => [...ui.container.querySelectorAll('[role=gridcell]')].map((c) => c.textContent).find((c) => c?.includes('9; '))?.replace(/^.*(?=9; )/, '')
    await waitFor(() => expect(cell()).toBe('9; Conditional formatting applied: fill'), FIRST_PAINT_WAIT)
    await act(async () => { ui.rerender(at(CN)) })
    await waitFor(() => expect(cell()).toBe('9; 已应用条件格式：填充'))
  })

  it('the server and the worker never ask for a description', () => {
    for (const file of globSync(['server/src/**/*.ts', 'src/worker/**/*.ts'])) expect(readFileSync(file, 'utf8'), file).not.toMatch(/\.describe\??\.?\(|cf\/describe/)
  })
})
