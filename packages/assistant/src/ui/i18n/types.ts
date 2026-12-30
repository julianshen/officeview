import type { english } from './english'

/** Counts and plurals written the way one language writes them. */
export interface Fmt {
  num(n: number): string
  /** The form for `n`. A language without a singular gives only `other`. */
  plural(n: number, forms: { one?: string; other: string }): string
}

/** The shape a translation takes. A translated message may use the formatter even where the English does not. */
type Loose<A> = { [K in keyof A]: A[K] extends (args: infer P, ...rest: never[]) => string ? (args: P, f: Fmt) => string : string }

/** Every message of the assistant, by id. While the package is below 1.0, ids and arguments may change in a minor version. */
export type AssistantMessages = Loose<typeof english>

type Args<M> = M extends (args: infer A, f: Fmt) => string ? [A] : []
/** Gives the text of one message. */
export type T = <K extends keyof AssistantMessages>(key: K, ...args: Args<AssistantMessages[K]>) => string

/** Where text comes from: the host's own messages, then the loaded language, then English. */
export interface Source {
  /** The language of the text. Absent when none is set. */
  tag?: string
  table: Partial<AssistantMessages>
}
