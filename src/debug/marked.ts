/**
 * A test language, never built: every message in brackets and at least 40% longer. On a page shown with it, text
 * without brackets did not come from a message, and a layout that holds it has room for any real language.
 */
import { controls } from '../i18n/en/controls'
import { core } from '../i18n/en/core'
import { errors } from '../i18n/en/errors'
import { macroRun } from '../i18n/en/macroRun'
import { macros } from '../i18n/en/macros'
import { paged } from '../i18n/en/paged'
import { python } from '../i18n/en/python'
import { pivot } from '../i18n/en/pivot'
import { sheet } from '../i18n/en/sheet'
import { show } from '../i18n/en/show'
import { stream } from '../i18n/en/stream'
import type { Fmt, ViewerMessages } from '../i18n/types'

/** Every message in American English. */
export const english: ViewerMessages = { ...core, ...controls, ...paged, ...stream, ...macros, ...python, ...macroRun, ...errors, ...sheet, ...pivot, ...show }

const FILLER = 'lorem ipsum dolor sit amet consetetur sadipscing elitr sed diam '
function mark(text: string): string {
  const more = Math.ceil(text.length * 0.4)
  return `⟦${text} ${FILLER.repeat(Math.ceil(more / FILLER.length)).slice(0, more).trim() || 'x'}⟧`
}

export const marked = Object.fromEntries(Object.entries(english).map(([key, m]: [string, unknown]) =>
  [key, typeof m === 'string' ? mark(m) : (args: never, f: Fmt) => mark((m as (args: never, f: Fmt) => string)(args, f))])) as unknown as ViewerMessages
