import type { ViewerMessages } from '../../src/i18n/types'

export type FnKeys = { [K in keyof ViewerMessages]: ViewerMessages[K] extends string ? never : K }[keyof ViewerMessages]
/** One sample for each message with arguments. Numbers stay under 1,000, so no separator hides them. */
export const SAMPLES: { [K in FnKeys]: Parameters<ViewerMessages[K]>[0] } = {
  'core.page': { w: 816, h: 999 },
  'core.tooLarge': { name: 'Data' },
  'controls.noMatches': { note: 'NOTE' },
  'controls.matchOf': { n: 2, total: 14, note: 'NOTE' },
  'controls.darkened': { color: '#5B4CAD' },
  'errors.open': { detail: 'DETAIL' },
  'errors.notOffice': { raw: 'RAW' },
  'errors.damaged': { raw: 'RAW' },
  'errors.openDocument': { kind: 'spreadsheet' },
  'errors.notOpened': { detail: 'DETAIL' },
  'errors.download': { status: 'HTTP 404' },
}
