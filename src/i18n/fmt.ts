import type { Fmt } from './types'

/** The project compiles against ES2020, whose types do not include `Intl.ListFormat` yet. */
type ListFormat = new (locale: string) => { format(items: readonly string[]): string }

export function fmt(locale: string): Fmt {
  // Kept, because a long document's thumbnails each write a number.
  let plain: Intl.NumberFormat | undefined
  const num = (n: number, o?: Intl.NumberFormatOptions) => (o ? new Intl.NumberFormat(locale, o) : plain ??= new Intl.NumberFormat(locale)).format(n)
  return {
    num,
    // To a whole percent first: 1.275 is 127.49… times 100, and Intl alone would say 128%.
    percent: (n) => num(Math.round(n * 100) / 100, { style: 'percent' }),
    plural: (n, forms) => (new Intl.PluralRules(locale).select(n) === 'one' && forms.one) || forms.other,
    list: (items) => new (Intl as unknown as { ListFormat: ListFormat }).ListFormat(locale).format(items),
    time: (d) => new Intl.DateTimeFormat(locale, { hour: 'numeric', minute: '2-digit' }).format(d),
  }
}
