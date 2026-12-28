/**
 * The paged status (Precision Paper §3): page or slide position, plus the
 * word count for Word-like documents. It lives in the desk band under the
 * pages: a pill at the left when the band has room for it (`pill`), otherwise
 * one line above the dock (`line`). The band's height comes from the eager
 * metrics, so the status replaces the placeholder slot without moving anything.
 */
import { useContext, type ReactElement } from 'react'
import { paged } from '../../i18n/en/paged'
import { TextContext, useText } from '../../i18n/react'
import type { PagedBand } from './metrics'
import { Tick } from '../motion/presets'
import { PILL } from '../ui/chrome'

export type PagedKind = 'document' | 'slides' | 'sheet-pages'

const TEXT = 'ov:text-sm ov:text-muted ov:whitespace-nowrap ov:overflow-hidden ov:tabular-nums ov:select-none'
/** Half the band less the dock's half and a gap: the pill never reaches the dock. */
const AS_PILL = `${PILL.replace(' ov:text-text', '')} ov:absolute ov:left-3 ov:top-3 ov:max-w-[calc(50%-200px)] ov:gap-2 ov:px-3 ${TEXT}`
const AS_LINE = `ov:absolute ov:inset-x-0 ov:top-0 ov:h-6 ov:flex ov:items-center ov:justify-center ov:gap-2 ov:px-3 ${TEXT}`

export function PagedStatus({ kind, current, total, words, band = 'pill' }: { kind: PagedKind; current: number; total: number; words: number | null; band?: PagedBand }): ReactElement {
  const t = useText(paged), tag = useContext(TextContext)?.tag, at = { n: current, total }
  return (
    <div
      lang={tag}
      data-testid="officeview-status"
      data-officeview-chrome=""
      data-band={band}
      className={band === 'pill' ? AS_PILL : AS_LINE}
    >
      {band === 'pill' && <span aria-hidden="true" className="ov:size-2 ov:shrink-0 ov:rounded-full ov:bg-ring" />}
      {/* A stable position span; the keyed text inside it ticks on each page change. */}
      <span data-testid="officeview-status-position"><Tick k={total > 0 ? current : 0}>{kind === 'slides' ? (total > 0 ? t('paged.slideOf', at) : t('paged.slideNone')) : total > 0 ? t('paged.pageOf', at) : t('paged.pageNone')}</Tick></span>
      {kind === 'document' && (
        <>
          {' '}<span aria-hidden="true">·</span>{' '}
          {/* fixed min-width: the count arriving never moves the line */}
          <span data-testid="officeview-word-count" className="ov:min-w-20 ov:overflow-hidden ov:text-ellipsis">{words === null ? t('paged.wordsPending') : t('paged.words', { n: words })}</span>
        </>
      )}
    </div>
  )
}
