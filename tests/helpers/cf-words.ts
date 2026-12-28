import { cfText } from '../../src/components/xlsx/sheetWords'
import { sheet } from '../../src/i18n/en/sheet'
import { fmt } from '../../src/i18n/fmt'
import zhTW from '../../src/i18n/locales/zh-TW'
import { EN, say } from '../../src/i18n/say'
import type { TextSource } from '../../src/i18n/types'
import type { CfDescriptor } from '../../src/xlsx/cf/describe'

export const TW: TextSource = { tag: 'zh-TW', table: zhTW, f: fmt('zh-TW') }
/** What a reader hears about a cell's conditional format, beside its key. */
export const heard = (what: CfDescriptor | undefined, source: TextSource = EN): { key: string; text: string } | undefined =>
  what && { key: what.key, text: cfText(say(source, sheet), what.facts) }
