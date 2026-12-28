export type Locale = 'en-US' | 'en-GB' | 'zh-CN' | 'zh-TW' | 'zh-HK' | 'ja' | 'ko' | 'de' | 'es'

/** Places whose English follows British spelling. */
const BRITISH = ['gb', 'au', 'nz', 'ie', 'in', 'za', 'ca']

/**
 * The supported language nearest a BCP 47 tag, in any case and with `-` or `_`; undefined when there is none. What
 * follows a single letter (`-u-ca-gregory`, `-x-hk`) says nothing about the region, so it is not read.
 */
export function resolveLocale(tag: string): Locale | undefined {
  const [language, ...rest] = tag.toLowerCase().split(/[-_]\w[-_]/)[0].split(/[-_]/)
  const has = (part: string) => rest.includes(part)
  if (language === 'en') return BRITISH.some(has) ? 'en-GB' : 'en-US'
  if (language === 'zh') {
    if (has('hans')) return 'zh-CN'
    if (has('hk') || has('mo')) return 'zh-HK'
    return has('hant') || has('tw') ? 'zh-TW' : 'zh-CN'
  }
  return language === 'ja' || language === 'ko' || language === 'de' || language === 'es' ? language : undefined
}
