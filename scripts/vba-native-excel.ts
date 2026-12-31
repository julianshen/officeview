/**
 * Recalculates one generated, macro-free workbook in Excel for Mac and returns the saved file.
 *
 * Data!Z1 must hold =37+5 without a saved value. The caller validates the package before and the saved values after.
 * Refuses to run while any workbook is open. Changes no Excel setting and never brings Excel to the front.
 */
import type { InvoiceScale } from '../tests/helpers/vba-invoice-layout'
import { businessBook, readBusinessBook } from './vba-business-grid'
import { precisionBook } from './excel-precision-grid'
import { probeBook } from './vba-native-probes'
import { execFileSync } from 'node:child_process'
import { randomUUID } from 'node:crypto'
import { existsSync, mkdtempSync, readFileSync, realpathSync, rmSync, writeFileSync } from 'node:fs'
import { basename, dirname, join } from 'node:path'
import { fileURLToPath } from 'node:url'
import { osa, q, runScript, waitFor, workbookNames } from './xlsx-refs/excel'

const ROOT = realpathSync(join(dirname(fileURLToPath(import.meta.url)), '..'))

/** Resolves the workbook by its unique name and raises an error unless its full path is ours too. */
const ours = (path: string) => [
  `set wb to workbook "${q(basename(path))}"`,
  'set p to (full name of wb as string)',
  'if p does not start with "/" then set p to POSIX path of p',
  `if p is not "${q(path)}" then error "the workbook path is not ours"`,
]
// With no workbooks Excel can return "missing value" for the names list.
// Require an explicit zero count instead of guessing whether Excel is busy.
const empty = () => runScript(['return count of workbooks']) === '0'
const alone = 'if (count of workbooks) is not 1 then error "another workbook is open"'

export function calculateScript(path: string): string[] {
  return [
    alone,
    ...ours(path),
    'if read only of wb then error "Excel opened the file read-only"',
    'set z to range "Z1" of worksheet "Data" of wb',
    'if (formula of z as string) is not "=37+5" then error "Data!Z1 is not the sentinel formula"',
    'calculate full',
    'if value of z is not 42 then error "the sentinel is not 42"',
    'return version as string',
  ]
}
export function saveScript(path: string): string[] {
  return [alone, ...ours(path), 'set saved of wb to false', 'save wb']
}

export async function recalculate(kind: 'baseline' | 'precision' | 'business' | 'business-expanded' | 'edges' | 'subtotals' | 'dashboard' | 'calculated' | 'multi' | 'invoice' | 'invoice-unfiltered' = 'baseline', scale?: InvoiceScale): Promise<{ bytes: Uint8Array; version: string }> {
  let bytes: Uint8Array
  let filters: string[] = []
  if (kind === 'invoice' || kind === 'invoice-unfiltered') {
    const grid = await import('./vba-calculated-grid')
    bytes = await grid.invoiceBook(scale)
    await grid.readInvoice(bytes, false, scale)
    const last = scale ? scale[0] + 1 : 6
    if (kind === 'invoice') filters = ['autofilter range (range "A1:H' + last + '" of worksheet "Data" of wb) field 1 criteria1 "Unpaid"']
  } else if (kind === 'calculated' || kind === 'multi') {
    const multi = kind === 'multi'
    const grid = await import('./vba-calculated-grid')
    bytes = await grid.calculatedBook(multi)
    await grid.readCalculated(bytes, false, multi)
    filters = ['autofilter range (range "' + (multi ? 'A1:G5' : 'A1:D5') + '" of worksheet "Data" of wb) field 1 criteria1 "Unpaid"']
  } else if (kind === 'dashboard') {
    const grid = await import('./vba-dashboard-grid')
    bytes = await grid.dashboardBook()
    await grid.readDashboard(bytes, false)
    filters = grid.filterCommands()
  } else if (kind === 'subtotals') {
    const { subtotalBook, readSubtotals } = await import('./vba-subtotal-grid')
    bytes = await subtotalBook()
    await readSubtotals(bytes, false)
  } else if (kind === 'edges') {
    const { edgeBook, readEdgeBook } = await import('./vba-edge-grid')
    bytes = await edgeBook()
    await readEdgeBook(bytes, false)
  } else if (kind === 'business' || kind === 'business-expanded') {
    const expanded = kind === 'business-expanded'
    bytes = await businessBook(expanded)
    await readBusinessBook(bytes, false, expanded)
  } else bytes = kind === 'precision' ? await precisionBook() : await probeBook('excel')
  const excel = existsSync('/Applications/Microsoft Excel.app') ? '/Applications/Microsoft Excel.app' : 'Microsoft Excel'
  // Asking a closed Excel for its workbooks would start it.
  const running = osa(['application "' + excel + '" is running'])
  if (running !== 'false' && !empty())
    throw new Error('Excel has an open workbook or is busy; nothing was opened')

  const dir = mkdtempSync(join(ROOT, '.vba-native-'))
  const name = `vba-native-${randomUUID()}.xlsx`, path = join(dir, name)
  const close = () => {
    runScript([...ours(path), 'close wb saving no'])
    waitFor(() => empty() || workbookNames()?.includes(name) === false, 'close ' + name)
  }
  let mayBeOpen = false
  try {
    writeFileSync(path, bytes, { flag: 'wx', mode: 0o600 })
    // Launch Services gives Excel's sandbox access to the file; -g keeps Excel behind. A failed request opens nothing.
    execFileSync('open', ['-g', '-a', excel, path])
    mayBeOpen = true
    waitFor(() => {
      const names = workbookNames()
      if (names?.some(each => each !== name)) throw new Error('another workbook was opened during the run')
      return names?.length === 1
    }, `open ${name}`)
    const script = calculateScript(path)
    script.splice(script.indexOf('calculate full'), 0, ...filters)
    const version = runScript(script)
    runScript(saveScript(path))
    close()
    mayBeOpen = false
    const saved = new Uint8Array(readFileSync(path))
    if (Buffer.from(saved).equals(bytes)) throw new Error('Excel did not save the workbook')
    return { bytes: saved, version }
  } catch (error) {
    if (!mayBeOpen) throw error
    try {
      close()
      mayBeOpen = false
    } catch (cleanup) {
      throw new Error(`${error}; cleanup failed: ${cleanup}; Excel may still have our file open, so it was kept: ${path}`)
    }
    throw error
  } finally {
    if (!mayBeOpen) rmSync(dir, { recursive: true, force: true })
  }
}
