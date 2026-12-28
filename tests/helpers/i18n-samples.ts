import type { ViewerMessages } from '../../src/i18n/types'

export type FnKeys = { [K in keyof ViewerMessages]: ViewerMessages[K] extends string ? never : K }[keyof ViewerMessages]
/** One sample for each message with arguments. Numbers stay under 1,000, so no separator hides them. */
export const SAMPLES: { [K in FnKeys]: Parameters<ViewerMessages[K]>[0] } = {
  'core.page': { w: 816, h: 999 },
  'core.tooLarge': { name: 'Data' },
  'controls.noMatches': { note: 'NOTE' },
  'controls.matchOf': { n: 2, total: 14, note: 'NOTE' },
  'controls.darkened': { color: '#5B4CAD' },
  'paged.slide': { n: 3 },
  'paged.page': { n: 3 },
  'paged.slideOf': { n: 3, total: 10 },
  'paged.pageOf': { n: 3, total: 10 },
  'paged.slideShort': { n: 3, total: 10 },
  'paged.words': { n: 12 },
  'paged.findCount': { n: 14 },
  'paged.findSlide': { n: 3 },
  'paged.findPage': { n: 3 },
  'paged.slideMatch': { n: 3, match: 2 },
  'paged.pageMatch': { n: 3, match: 2 },
  'paged.slideCharts': { n: 3, count: 2 },
  'paged.pageCharts': { n: 3, count: 2 },
  'paged.sheetCharts': { n: 3, count: 2 },
  'errors.open': { detail: 'DETAIL' },
  'errors.notOffice': { raw: 'RAW' },
  'errors.damaged': { raw: 'RAW' },
  'errors.openDocument': { kind: 'spreadsheet' },
  'errors.notOpened': { detail: 'DETAIL' },
  'errors.download': { status: 'HTTP 404' },
}
