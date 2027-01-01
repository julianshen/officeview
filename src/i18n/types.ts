import type { DrawnWords } from '../drawing/drawnText'
import type { controls } from './en/controls'
import type { core } from './en/core'
import type { errors } from './en/errors'
import type { macroRun } from './en/macroRun'
import type { macros } from './en/macros'
import type { python } from './en/python'
import type { paged } from './en/paged'
import type { pivot } from './en/pivot'
import type { sheet } from './en/sheet'
import type { show } from './en/show'
import type { stream } from './en/stream'

/** Numbers, plurals, lists and times written the way one language writes them. */
export interface Fmt {
  num(n: number, o?: Intl.NumberFormatOptions): string
  /** A ratio: 0.72 is "72%". */
  percent(n: number): string
  /** The form for `n`. A language without a singular gives only `other`. */
  plural(n: number, forms: { one?: string; other: string }): string
  list(items: readonly string[]): string
  /** Hours and minutes. */
  time(d: Date): string
}

export type Message = string | ((args: never, f: Fmt) => string)
export type Area = Record<string, Message>

/** The shape a translation of `A` takes. A translated message may use the formatter even where the English does not. */
type Loose<A> = { [K in keyof A]: A[K] extends (args: infer P, ...rest: never[]) => string ? (args: P, f: Fmt) => string : string }

/**
 * Every message of the viewer, by id. While the package is below 1.0, ids and arguments may change in a minor version;
 * the changelog lists them.
 */
export type ViewerMessages = Loose<typeof core> & Loose<typeof controls> & Loose<typeof paged> & Loose<typeof stream> & Loose<typeof macros> & Loose<typeof python> & Loose<typeof macroRun> & Loose<typeof errors> & Loose<typeof sheet> & Loose<typeof pivot> & Loose<typeof show>

export type Args<M> = M extends (args: infer A, f: Fmt) => string ? (unknown extends A ? [] : [A]) : []
/** Gives the text of one message of an area. */
export type T<A> = <K extends keyof A & string>(key: K, ...args: Args<A[K]>) => string

/** Names a message, for code that must not hold translated text itself. */
export interface TextRef { id: string; args?: Record<string, unknown> }

/** Where text comes from: the host's own messages, then the loaded language, then English. */
export interface TextSource {
  /** The language of the text. Absent when the host set none. */
  tag?: string
  table: Partial<ViewerMessages>
  over?: Partial<ViewerMessages>
  f: Fmt
  /** The text painted into pages. Nothing where the painters' own English applies: no language, no texts of the host. */
  drawn?(over?: Partial<ViewerMessages>): DrawnWords | undefined
}
