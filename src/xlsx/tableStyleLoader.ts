/** Tiny eager bridge into the table-style painter chunk. */
import type { XlsxSheet } from './types'
import type { RegionStyleLayer } from './tableStyles/regionLayer'
import { sheetHasRegionStyles } from './pivots/stub'
import { ensurePivotEngine, pivotEngine } from './pivotLoader'

type RegionFactory = (sheet: XlsxSheet) => RegionStyleLayer | undefined
let factory: RegionFactory | undefined
let pending: Promise<void> | undefined

export function registerTableStyleEngine(value: RegionFactory): void { factory = value }
/** Drop a cached table/pivot region layer after the caller replaces live pivot definitions. */
export function invalidateRegionStyles(sheet: XlsxSheet | { invalidateRegionStyles(sheetId: string): void }, sheetId?: string): void {
  if ('invalidateRegionStyles' in sheet) {
    // A worker-backed workbook keys its layers by sheet: without the id nothing could be dropped.
    if (sheetId === undefined) throw new TypeError('invalidateRegionStyles: a worker-backed workbook needs a sheet id')
    sheet.invalidateRegionStyles(sheetId)
    return
  }
  sheet.regionStyles = undefined
  sheet.regionStylesResolved = false
}
function load(): Promise<void> {
  return pending ??= import('./tableStyles/regionLayer').then(() => {}).catch(error => { pending = undefined; throw error })
}
export function preloadTableStyles(): Promise<void> { return load() }
/** Builds the sheets' table and pivot layers; one whose `signal` aborts while the chunks load builds and installs none. */
export async function ensureTableStyleEngine(sheets: readonly XlsxSheet[], signal?: AbortSignal): Promise<void> {
  if (!sheets.some(sheetHasRegionStyles)) return
  try { await preloadTableStyles() } catch { return }
  if (signal?.aborted) return
  // Pivot regions join the layer from the pivots chunk; a failed load leaves the tables.
  await ensurePivotEngine(sheets)
  if (signal?.aborted) return
  for (const sheet of sheets) {
    if (!sheetHasRegionStyles(sheet)) continue
    if (sheet.regionStylesResolved) continue
    sheet.regionStyles = build(sheet)
    sheet.regionStylesResolved = true
  }
}

/** The factory, failing closed per sheet: a throw leaves that sheet unstyled with one diagnostic, never the workbook. */
function build(sheet: XlsxSheet): RegionStyleLayer | undefined {
  try { return factory?.(sheet) } catch (cause) {
    const pivot = Boolean(sheet.pivotTables?.length)
    const feature = pivot ? 'pivot-display-failed' : 'table-style-failed'
    const detail = cause instanceof Error ? `: ${cause.message.slice(0, 128)}` : ''
    const list = (sheet.diagnostics ??= [])
    if (!list.some(item => item.feature === feature)) {
      list.push({ kind: 'unsupported', feature, message: `${pivot ? 'Pivot' : 'Table'} styles of "${sheet.name}" could not be built${detail}; cells paint with their stored formatting only.` })
    }
    sheet.regionStylesResolved = true
    return undefined
  }
}

export function isTableStyleEngineLoaded(): boolean { return factory !== undefined }

/** Synchronous static renderer access: only a prior preload/getPaintables call can enable it. */
export function regionStylesFor(sheet: XlsxSheet): RegionStyleLayer | undefined {
  if (!sheetHasRegionStyles(sheet)) return undefined
  if (sheet.regionStylesResolved) return sheet.regionStyles
  if (!factory) return undefined
  sheet.regionStyles = build(sheet)
  // Without the pivots chunk a pivot sheet's layer is tables-only: not final. A failed build is final.
  sheet.regionStylesResolved ||= !sheet.pivotTables?.length || pivotEngine() !== undefined
  return sheet.regionStyles
}
