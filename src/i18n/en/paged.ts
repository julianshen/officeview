import type { Fmt } from '../types'

type N = { n: number }
type Of = { n: number; total: number }
/** `count` is left out when the number of charts is not known. */
type Charts = { n: number; count?: number }
type Match = { n: number; match: number }

/** English for Word and PowerPoint pages, and for sheets shown as pages. */
export const paged = {
  'paged.toolbar': 'Document toolbar',
  'paged.loading': 'Loading pages',
  'paged.slides': 'Slides',
  'paged.pages': 'Pages',
  'paged.slideThumbs': 'Slide thumbnails',
  'paged.pageThumbs': 'Page thumbnails',
  'paged.prevSlide': 'Previous slide',
  'paged.prevPage': 'Previous page',
  'paged.nextSlide': 'Next slide',
  'paged.nextPage': 'Next page',
  'paged.slide': ({ n }: N) => `Slide ${n}`,
  'paged.page': ({ n }: N) => `Page ${n}`,
  'paged.slideOf': ({ n, total }: Of) => `Slide ${n} of ${total}`,
  'paged.pageOf': ({ n, total }: Of) => `Page ${n} of ${total}`,
  'paged.slideShort': ({ n, total }: Of) => `Slide ${n} / ${total}`,
  'paged.slideNone': 'Slide —',
  'paged.pageNone': 'Page —',
  'paged.words': ({ n }: N, f: Fmt) => `${f.num(n)} words`,
  'paged.wordsPending': '— words',
  'paged.fit': 'Fit to width',
  'paged.copySelection': 'Copy selection',
  'paged.copy': 'Copy',
  'paged.selectAll': 'Select all',
  'paged.share': 'Share',
  'paged.selectionMenu': 'Selection',
  'paged.more': 'More options',
  'paged.copied': 'Copied',
  'paged.copyBlocked': 'Copy blocked — press ⌘C',
  'paged.presentHint': 'From the current slide',
  'paged.presentOptions': 'Present options',
  'paged.fromBeginning': 'From beginning',
  'paged.fromCurrent': 'From current slide',
  'paged.presenterView': 'Presenter View',
  'paged.find': 'Find',
  'paged.findResults': 'Find results',
  'paged.findClose': 'Close Find results',
  'paged.findIndexing': 'Indexing…',
  'paged.findNone': 'No matches',
  'paged.findCount': ({ n }: N) => `${n} ${n === 1 ? 'match' : 'matches'}`,
  /** Where a match is, in front of its line of text. */
  'paged.findSlide': ({ n }: N) => `s.${n}`,
  'paged.findPage': ({ n }: N) => `p.${n}`,
  'paged.slideMatch': ({ n, match }: Match) => `Slide ${n}, match ${match}`,
  'paged.pageMatch': ({ n, match }: Match) => `Page ${n}, match ${match}`,
  'paged.prev': 'Previous',
  'paged.next': 'Next',
  'paged.slideCharts': ({ n, count }: Charts) => `Charts on slide ${n}${count === undefined ? '' : ` (${count})`}`,
  'paged.pageCharts': ({ n, count }: Charts) => `Charts on page ${n}${count === undefined ? '' : ` (${count})`}`,
  'paged.sheetCharts': ({ n, count }: Charts) => `Charts on sheet ${n}${count === undefined ? '' : ` (${count})`}`,
  'paged.printDismiss': 'Dismiss print notice',
}
