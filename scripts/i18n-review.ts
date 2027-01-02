/**
 * Sheets for people who check a translation of the interface: one CSV file for each language of the viewer, and one
 * for each language of the assistant (`assistant-<tag>.csv`), which is a package of its own.
 *
 *   bun scripts/i18n-review.ts <folder>
 *
 * The sheets are made from the message tables, so make new ones instead of keeping them.
 */
import { mkdirSync, writeFileSync } from 'node:fs'
import { join, resolve } from 'node:path'
import { english as assistantEnglish } from '../packages/assistant/src/ui/i18n/english'
import { fmt as assistantFmt } from '../packages/assistant/src/ui/i18n/load'
import assistantDe from '../packages/assistant/src/ui/i18n/locales/de'
import assistantEs from '../packages/assistant/src/ui/i18n/locales/es'
import assistantJa from '../packages/assistant/src/ui/i18n/locales/ja'
import assistantKo from '../packages/assistant/src/ui/i18n/locales/ko'
import assistantZhCN from '../packages/assistant/src/ui/i18n/locales/zh-CN'
import assistantZhTW from '../packages/assistant/src/ui/i18n/locales/zh-TW'
import type { AssistantMessages } from '../packages/assistant/src/ui/i18n/types'
import { english } from '../src/debug/marked'
import { fmt } from '../src/i18n/fmt'
import de from '../src/i18n/locales/de'
import enGB from '../src/i18n/locales/en-GB'
import es from '../src/i18n/locales/es'
import ja from '../src/i18n/locales/ja'
import ko from '../src/i18n/locales/ko'
import zhCN from '../src/i18n/locales/zh-CN'
import zhHK from '../src/i18n/locales/zh-HK'
import zhTW from '../src/i18n/locales/zh-TW'
import type { Fmt, ViewerMessages } from '../src/i18n/types'
import { SAMPLES, type FnKeys } from '../tests/helpers/i18n-samples'

type Key = keyof ViewerMessages
type AreaOf<K> = K extends `${infer A}.${string}` ? A : never

const TABLES = { 'zh-CN': zhCN, 'zh-TW': zhTW, 'zh-HK': zhHK, ja, ko, de, es, 'en-GB': enGB } satisfies Record<string, Partial<ViewerMessages>>
type ReviewLocale = keyof typeof TABLES
export const LOCALES = Object.keys(TABLES) as ReviewLocale[]

/** Where a reader meets the messages of each area. */
const WHERE: Record<AreaOf<Key>, string> = {
  core: 'Shown while a file opens, and in place of a sheet that is too large',
  controls: 'Search, zoom, print and the Appearance card, on every kind of file',
  paged: 'Page toolbar, status line and thumbnails',
  stream: 'Pages streamed from a server: search, copy and print',
  macros: 'The panel that shows the macros of a file',
  python: 'The panel that shows the Python code and saved results of a workbook',
  macroRun: 'The panel that runs macros: what a person reads before agreeing to run code',
  errors: 'A file that does not open, and notices about one that does',
  sheet: 'The spreadsheet viewer: headers, tabs, sort, filter, status line and notices',
  pivot: 'Pivot tables, slicers and timelines in a spreadsheet: buttons, menus, dialogs and notices',
  show: 'A slide show: Presenter View, the menu and notices over the slides, and what a screen reader hears',
}
/** Values that read better in a sentence than the ones the tests use. */
const VALUES = {
  'controls.noMatches': {},
  'controls.matchOf': { n: 2, total: 14 },
  'errors.open': { detail: 'technical message' },
  'sheet.refused': { detail: 'technical message' },
  'controls.chartWhyOther': { detail: 'technical message' },
  'sheet.failed': { detail: 'technical message' },
  'sheet.notice': { detail: 'technical message' },
  'sheet.loadFailed': { detail: 'technical message' },
  'sheet.loadFailedStorage': { detail: 'technical message' },
  'macroRun.fault': { detail: 'technical name' },
  'pivot.failed': { detail: 'technical message' },
  'pivot.dayInMonth': { month: 'MAR', d: 5 },
  'pivot.monthInYear': { month: 'MAR', y: '2024' },
  'pivot.periodInYear': { y: '2024', period: 'MAR' },
  'pivot.periodRange': { from: 'MAR', to: 'MAY' },
} satisfies { [K in FnKeys]?: (typeof SAMPLES)[K] }

type Technical = { [K in FnKeys]: 'raw' extends keyof (typeof SAMPLES)[K] ? K : never }[FnKeys] | 'errors.open' | 'sheet.failed' | 'sheet.notice' | 'sheet.ruleAll' | 'pivot.failed' | 'macroRun.fault' | 'controls.chartWhyOther'
/** In English these show the technical message as it is. This is what the translations say in its place. */
const MEANING: Record<Technical, string> = {
  'errors.open': 'This file could not be opened. (technical message)',
  'show.windowFailed': 'The presenter window could not be set up; presenting single-screen.',
  'show.mediaRefused': 'The browser did not play this audio or video. The show continues.',
  'show.mediaCodec': 'The browser cannot play audio or video in this format.',
  'show.mediaError': 'An error occurred while playing audio or video. The show continues.',
  'show.noteTransition': 'A transition is shown differently than in PowerPoint.',
  'show.noteEffect': 'An animation is shown differently than in PowerPoint.',
  'show.noteStatic': 'Slides are shown without animations and transitions.',
  'show.noteMemory': 'There is not enough graphics memory. Part of the show has lower quality or is simplified.',
  'show.noteEquation': 'An equation is shown as the picture saved in the file.',
  'show.noteLink': 'A link cannot be opened during the show.',
  'show.noteMedia': 'An audio or a video is not played, or differently than in PowerPoint.',
  'show.noteSettings': 'A slide show setting of this file is not applied.',
  'show.noteNotes': 'The speaker notes are too long and are not shown completely.',
  'show.notePaint': 'Part of the display could not be drawn.',
  'show.noteOther': 'Part of the show is different than in PowerPoint.',
  'errors.notOffice': 'This file could not be opened. It may not be an Office file, may have a password, or may be damaged.',
  'errors.damaged': 'This file could not be opened because it is damaged or incomplete.',
  'errors.tooLarge': 'This file is too large or too complex to open.',
  'errors.needsStorage': 'Opening this file needs browser storage, which is not available.',
  'errors.storageFull': 'This file needs more browser storage than is free.',
  'errors.sessionEnded': 'This session has ended.',
  'errors.connectFailed': 'The document server cannot be reached.',
  'errors.accessRefused': 'You do not have access to this document.',
  'errors.serverBusy': 'The document server is busy. Try again shortly.',
  'errors.streamFormat': 'The document server cannot show this kind of file.',
  'controls.chartWhyOther': 'This chart cannot be drawn (technical message)',
  'controls.chartWhyType': 'This type of chart is not supported',
  'controls.chartWhySurface': '3-D surface charts are not supported',
  'controls.chartWhyMap': 'Map charts are not supported',
  'controls.chartWhyCombined': 'This combination of chart types is not supported',
  'controls.chartWhySeveral': 'Funnel and waterfall charts with several series are not supported',
  'controls.chartWhyBins': 'Automatic overflow and underflow bins of a histogram are not supported',
  'controls.chartWhyEmpty': 'This chart has no data',
  'controls.chartWhyData': 'The data of this chart is not available',
  'controls.chartWhyRange': 'The values of this chart are out of range',
  'controls.chartWhyAxes': 'The axes of this chart cannot be placed',
  'controls.chartWhyRead': 'This chart could not be read',
  'controls.chartWhyLarge': 'This chart is too large',
  'controls.chartWhyMemory': 'There is not enough memory for this chart',
  'controls.chartWhyStopped': 'Reading the data of the chart was canceled',
  'sheet.failed': 'The operation could not be completed. (technical message)',
  'sheet.notice': 'Part of this sheet may not be shown completely. (technical message)',
  'sheet.hasMerged': 'This range contains merged cells.',
  'sheet.hasArray': 'This range contains an array formula.',
  'sheet.hasSpill': 'This range contains a formula that fills several cells.',
  'sheet.outsideData': 'The same rows also have data in columns outside the range.',
  'sheet.hasDrawing': 'This would affect a picture or shape.',
  'sheet.noFormulaValue': 'The values of some formulas are not available.',
  'sheet.stillLoading': 'The data is still loading. Wait, then try again.',
  'sheet.memory': 'There is not enough memory for this. Choose a smaller range.',
  'sheet.textMemory': 'There is not enough memory to show this text. Zoom in, or close other views.',
  'sheet.noCell': 'Select a cell first.',
  'sheet.noData': 'There is no data here. Select a cell inside the data.',
  'sheet.manyRegions': 'This sheet has several blocks of data. Select a cell inside one of them.',
  'sheet.manyTables': 'This cell belongs to more than one table.',
  'sheet.badDate': 'Enter a date as YYYY-MM-DD.',
  'sheet.badNumber': 'Enter a number.',
  'sheet.badWildcard': '~ must be followed by *, ? or ~.',
  'sheet.badLevels': 'Choose 1 to 8 sort levels.',
  'sheet.badColumns': 'Choose different columns inside the range.',
  'sheet.badOrder': 'The first value cannot be greater than the second.',
  'sheet.timeout': 'The query was stopped after 120 seconds. Try again, or choose a smaller range.',
  'sheet.changed': 'The data or the view changed. Try again.',
  'sheet.busy': 'Too many requests. Try again shortly.',
  'sheet.stopped': 'The operation was canceled.',
  'sheet.valuesChanged': 'The values changed. Check the list and try again.',
  'sheet.manyValues': 'Too many values are selected for this viewing mode.',
  'sheet.selectionLarge': 'The selection is too large for this viewing mode.',
  'sheet.noTypedFilter': 'This filter is not available in this viewing mode.',
  'sheet.ruleAll': 'Filtered by values. (Which values is not known here.)',
  'sheet.pickCell': 'Select a cell inside the data.',
  'sheet.badRange': 'This range cannot be used. Choose another range.',
  'sheet.badRule': 'This sort or filter cannot be used. Check the settings.',
  'sheet.unsupported': 'This operation is not available here.',
  'sheet.readFailed': 'The data could not be read. Try again.',
  'sheet.sheetLarge': 'This sheet is too large to sort or filter in this viewing mode.',
  'sheet.manySorted': 'Too many sheets are sorted or filtered. Clear the sort and filter of another sheet first.',
  'sheet.manyHits': 'There are too many matches. Narrow the search.',
  'sheet.copyLarge': 'There is too much to copy. Choose a smaller range.',
  'macroRun.fault': 'The macro operation could not be completed. (technical name)',
  'pivot.failed': 'This pivot table cannot be changed. (technical message)',
  'pivot.asSaved': 'This pivot table is shown as it was saved and cannot be changed.',
  'pivot.overlap': 'With this change the pivot table would cover other cells.',
  'pivot.memory': 'There is not enough memory for this change.',
  'pivot.manyItems': 'This grouping makes too many items. Use a larger interval.',
  'pivot.allHidden': 'Keep at least one item.',
  'pivot.twoFilters': 'A label or date filter cannot be used together with a value or top 10 filter on one field.',
  'pivot.changed': 'The pivot table changed meanwhile. Try again.',
  'pivot.noFieldList': 'The field list of this pivot table is turned off.',
  'pivot.onlyNumbers': 'Only number fields can be grouped by number.',
  'pivot.hasFilter': 'This field already has another filter. Clear it first, then try again.',
  'pivot.controlUnsupported': 'This slicer or timeline cannot be used to filter here.',
  'pivot.controlFailed': 'The filter could not be applied. Try again.',
}

function say(table: Partial<ViewerMessages>, tag: string, key: Key): string {
  const message = table[key] as string | ((args: unknown, f: Fmt) => string)
  return typeof message === 'string' ? message : message({ ...SAMPLES, ...VALUES }[key as FnKeys], fmt(tag))
}

/** The rows of one language's sheet, its heading first. A partial table lists only its own messages. */
export function rows(tag: ReviewLocale): string[][] {
  const table: Partial<ViewerMessages> = TABLES[tag]
  return [['Key', 'English', 'Translation', 'Where'], ...(Object.keys(table) as Key[]).map((key) =>
    [key, MEANING[key as Technical] ?? say(english, 'en-US', key), say(table, tag, key), WHERE[key.split('.')[0] as AreaOf<Key>]])]
}

export const ASSISTANT = { 'zh-CN': assistantZhCN, 'zh-TW': assistantZhTW, ja: assistantJa, ko: assistantKo, de: assistantDe, es: assistantEs } satisfies Record<string, AssistantMessages>
const ASSISTANT_WHERE: Record<AreaOf<keyof AssistantMessages>, string> = {
  ui: "The assistant's button, panel and callout",
  pencil: 'What a screen reader says for the pencil',
  hide: 'What a screen reader says for the button that hides the assistant in a slide show',
  step: 'A line in the conversation: what the assistant is doing or did',
  why: 'Why a step failed, after the colon of its line',
}

/** One text of the assistant, with values that read well in a sentence. */
function assistantSay(table: AssistantMessages, tag: string, key: keyof AssistantMessages): string {
  const message = table[key] as string | ((args: unknown, f: ReturnType<typeof assistantFmt>) => string)
  return typeof message === 'string' ? message : message({ n: 4, m: 3, c: 12, name: 'Budget', range: 'A1:D20', query: 'Q3', title: table['ui.title'], why: table['why.copy'] }, assistantFmt(tag))
}

/** The rows of the assistant's sheet in one language, its heading first. */
export function assistantRows(tag: keyof typeof ASSISTANT): string[][] {
  return [['Key', 'English', 'Translation', 'Where'], ...(Object.keys(assistantEnglish) as (keyof AssistantMessages)[]).map((key) =>
    [key, assistantSay(assistantEnglish, 'en-US', key), assistantSay(ASSISTANT[tag], tag, key), ASSISTANT_WHERE[key.split('.')[0] as AreaOf<keyof AssistantMessages>]])]
}

/** CSV text that Excel opens as UTF-8. */
export function csv(table: readonly (readonly string[])[]): string {
  const cell = (text: string) => /[",\r\n]/.test(text) ? `"${text.replace(/"/g, '""')}"` : text
  return `\uFEFF${table.map((row) => `${row.map(cell).join(',')}\r\n`).join('')}`
}

if (import.meta.main) {
  const folder = process.argv[2]
  if (!folder) {
    console.error('usage: bun scripts/i18n-review.ts <folder>')
    process.exit(1)
  }
  mkdirSync(folder, { recursive: true })
  for (const tag of LOCALES) writeFileSync(join(folder, `${tag}.csv`), csv(rows(tag)))
  const assistant = Object.keys(ASSISTANT) as (keyof typeof ASSISTANT)[]
  for (const tag of assistant) writeFileSync(join(folder, `assistant-${tag}.csv`), csv(assistantRows(tag)))
  console.log(`${LOCALES.length + assistant.length} sheets in ${resolve(folder)}`)
}
