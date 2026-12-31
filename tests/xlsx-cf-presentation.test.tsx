/**
 * Task 9: CF-aware derived text, semantic cache generations and accessible
 * descriptions. Oracle provenance: expected strings come from the
 * stage1-numfmt-accessibility seed hypothesis (`1.25` via CF DXF `0.00`,
 * control `1.3` via cell `0.0`); the case is recipe-pending, never Excel-measured.
 * Mounted tests drive the real component path (real budgets, real scopes,
 * blank cells, StrictMode, sheet switches).
 */
import { heard, TW } from './helpers/cf-words'
import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest'
import { act, fireEvent, render } from '@testing-library/react'
import React from 'react'
import { GridSemantics } from '../src/components/xlsx/GridSemantics'
import InteractiveSheetDoc from '../src/components/xlsx/InteractiveSheetDoc'
import { gridFixture } from './helpers/xlsx-grid-fixture'
import {
  SemanticPresentationCache,
  cfTextKeyFor,
  formatCellPresentation,
  liveScopeFor,
  withCfDescription,
  type CfPresentationInput,
} from '../src/components/xlsx/formatPresentation'
import { prepareCfTextScope } from '../src/xlsx/cf/text'
import { describeCfUnavailable, describeCfWin, type CfDescriptor } from '../src/xlsx/cf/describe'
import { cellDisplayText } from '../src/xlsx/render'
import type { XlsxCell, XlsxDocument, XlsxSheet } from '../src/xlsx/types'
import type { FormatBudget } from '../src/xlsx/view/formatWorkspace'
import type { EffectiveFormatScope } from '../src/xlsx/view/formatWorkspace'
import { FindError } from '../src/xlsx/view/find'
import type { CfRule } from '../src/xlsx/cf/model'

function trackingBudget(refuse = false): { budget: FormatBudget; net: () => number; settled: object[] } {
  let held = 0
  const retained = new Map<object, number>()
  const settled: object[] = []
  const budget: FormatBudget = {
    reserve: bytes => { held += bytes; if (refuse) { held -= bytes; throw new FindError('resource-limit', 'refused') } },
    release: bytes => { held -= bytes },
    retain: (targets, bytes, commit) => { for (const target of targets) retained.set(target, (retained.get(target) ?? 0) + bytes); commit() },
    settle: target => { settled.push(target); held -= retained.get(target) ?? 0; retained.delete(target) },
  }
  return { budget, net: () => held, settled }
}

const cellIsRule = (dxf: Record<string, string>, writes: string[]): CfRule => ({
  id: 0,
  priority: 1,
  documentOrder: 0,
  stopIfTrue: false,
  ranges: [{ firstRow: 0, lastRow: 600, firstCol: 0, lastCol: 0 }],
  writes: new Set(writes),
  dxf,
  definition: { kind: 'cellIs', operator: 'greaterThan', operands: [{ kind: 'number', value: 1 }], dialect: 'base', formulas: [] },
})

function numFmtSheet(code: string, locale = 'en-US'): XlsxSheet {
  const cell = (row: number, col: number, value: number): XlsxCell => ({
    ref: `R${row}C${col}`, row, col, styleIndex: 0, style: { numFmtId: 0, formatCode: '0.0' }, value, hasCachedValue: true,
  })
  return {
    name: 'CF',
    sheetId: 'cf',
    rows: [
      { index: 0, cells: [cell(0, 0, 1.25), cell(0, 1, 0.5)] },
      { index: 500, cells: [cell(500, 0, 1.25)] },
    ],
    cols: [],
    merges: [],
    mergeRanges: [],
    semantics: { dateSystem: '1900', unicode: true, locale, timeZone: 'UTC', epochNowMs: 0 },
    conditionalFormatting: {
      diagnostics: [],
      rules: [cellIsRule({ 'numFmt.code': code }, ['numFmt'])],
    },
  } as unknown as XlsxSheet
}

const scopeFor = (sheet: XlsxSheet, budget: FormatBudget) =>
  prepareCfTextScope(sheet, {
    rects: [{ r0: 0, r1: 600, c0: 0, c1: 0 }],
    signal: new AbortController().signal,
    budget,
  })

const inputOf = (scope: { gen: number; effectiveStyle: (row: number, col: number, base: XlsxCell['style']) => XlsxCell['style']; describe?: (row: number, col: number) => CfDescriptor | undefined }, cell: XlsxCell): CfPresentationInput => {
  const style = scope.effectiveStyle(cell.row, cell.col, cell.style)
  const desc = scope.describe?.(cell.row, cell.col)
  return { gen: scope.gen, style, descriptorKey: desc?.key, description: desc?.facts }
}

describe('same 1.25 value changes 0.0 to 0.00 across CF generations', () => {
  it('formats, finds and caches the CF number format, dropping the stale entry', async () => {
    const live = trackingBudget()
    const sheet = numFmtSheet('0.00')
    const scope = await scopeFor(sheet, live.budget)
    expect(scope).toBeDefined()
    expect(scope!.bytes).toBeGreaterThan(0)
    const [hit, control, far] = [sheet.rows[0]!.cells[0]!, sheet.rows[0]!.cells[1]!, sheet.rows[1]!.cells[0]!]
    expect(cellDisplayText(sheet, { value: hit.value, style: hit.style })).toBe('1.3')
    const effective = scope!.effectiveStyle(0, 0, hit.style)
    expect(cellDisplayText(sheet, { value: hit.value, style: effective })).toBe('1.25')
    // Outside the painted viewport band the same prepared generation applies.
    expect(cellDisplayText(sheet, { value: far.value, style: scope!.effectiveStyle(500, 0, far.style) })).toBe('1.25')
    // Non-matching control keeps base formatting and has no descriptor.
    expect(cellDisplayText(sheet, { value: control.value, style: scope!.effectiveStyle(0, 1, control.style) })).toBe('0.5')
    expect(heard(scope!.describe(0, 1))).toBeUndefined()

    const { budget, settled } = trackingBudget()
    const cache = new SemanticPresentationCache(sheet, budget)
    const first = cache.get(hit, inputOf(scope!, hit))
    expect(first.text).toBe('1.25')

    // Same value and cell, next CF generation: stale entry is dropped and settled.
    const next = numFmtSheet('0.000')
    const scope2 = await scopeFor(next, live.budget)
    expect(scope2).toBeDefined()
    expect(scope2!.gen).not.toBe(scope!.gen)
    const effective2 = scope2!.effectiveStyle(0, 0, hit.style)
    const desc2 = scope2!.describe(0, 0)
    const second = cache.get(hit, { gen: scope2!.gen, style: effective2, descriptorKey: desc2?.key, description: desc2?.facts })
    expect(cellDisplayText(sheet, { value: hit.value, style: effective2 })).toBe('1.250')
    expect(second.text).toBe('1.250')
    expect(second.text).not.toBe(first.text)
    expect(settled.map(entry => (entry as { text?: string }).text)).toContain('1.25')
    scope!.dispose()
    scope2!.dispose()
    cache.dispose()
    expect(live.net()).toBe(0)
  })
})

/** Mounted viewer document with a CF fill rule over stored and blank cells. */
function mountedCfDoc(): XlsxDocument {
  return {
    sheets: [{
      name: 'CF',
      sheetId: 'cf',
      rows: [{ index: 0, cells: [{ ref: 'A1', row: 0, col: 0, styleIndex: 0, style: { numFmtId: 0, formatCode: '0.0' }, value: 2, hasCachedValue: true }] }],
      cols: [],
      merges: [],
      mergeRanges: [],
      semantics: { dateSystem: '1900', unicode: true, locale: 'zh-TW', timeZone: 'UTC', epochNowMs: 0 },
      conditionalFormatting: {
        diagnostics: [],
        rules: [{
          id: 0,
          priority: 1,
          documentOrder: 0,
          stopIfTrue: false,
          ranges: [{ firstRow: 0, lastRow: 2, firstCol: 0, lastCol: 1 }],
          writes: new Set(['numFmt', 'fill']),
          dxf: { 'numFmt.code': '0.00', 'fill.bg': 'FFFFC7CE' },
          definition: { kind: 'cellIs', operator: 'greaterThan', operands: [{ kind: 'number', value: 1 }], dialect: 'base', formulas: [] },
        }],
      },
    }],
    tables: [],
  } as unknown as XlsxDocument
}

describe('mounted viewer exposes CF text and localized state through the real path', () => {
  it('stored CF cell names carry CF text plus the reviewed descriptor', async () => {
    const ui = render(<InteractiveSheetDoc doc={mountedCfDoc()} />)
    try {
      const cell = await ui.findByRole('gridcell', { name: /Conditional formatting applied: fill/ }, { timeout: 10_000 })
      expect(cell.textContent).toContain('2')
      const tabbable = [...ui.container.querySelectorAll('[tabindex]')].filter(node => node.getAttribute('tabindex') !== '-1')
      expect(tabbable).toHaveLength(1)
      expect(tabbable[0]!.getAttribute('role')).toBe('grid')
    } finally {
      ui.unmount()
    }
  })

  it('a blank CF cell announces its state, and StrictMode mounts agree', async () => {
    const renderOnce = async () => {
      const ui = render(<React.StrictMode><InteractiveSheetDoc doc={mountedCfDoc()} /></React.StrictMode>)
      try {
        // B2 is unstored but inside the rule range: base text with the
        // fail-closed state, reached through the real scope, not a hand build.
        const blank = await ui.findByRole('gridcell', { name: /B2, value .*Conditional formatting unavailable/ }, { timeout: 10_000 })
        expect(blank.textContent).not.toContain('FFFFC7CE')
        const stored = await ui.findByRole('gridcell', { name: /Conditional formatting applied: fill/ }, { timeout: 10_000 })
        expect(stored.textContent).toContain('2')
      } finally {
        ui.unmount()
      }
    }
    await renderOnce()
  })

  it('a sheet switch drops the previous scope immediately', async () => {
    const plain: XlsxDocument = {
      sheets: [{ name: 'P', sheetId: 'p', rows: [{ index: 0, cells: [{ ref: 'A1', row: 0, col: 0, value: 2, hasCachedValue: true }] }], cols: [], merges: [], mergeRanges: [] }],
      tables: [],
    } as unknown as XlsxDocument
    const ui = render(<InteractiveSheetDoc doc={mountedCfDoc()} />)
    try {
      await ui.findByRole('gridcell', { name: /Conditional formatting applied: fill/ }, { timeout: 10_000 })
      ui.rerender(<InteractiveSheetDoc doc={plain} />)
      // No stale CF text or descriptor may survive synchronously after the switch.
      const names = ui.getAllByRole('gridcell').map(cell => cell.getAttribute('aria-label') ?? cell.textContent ?? '')
      expect(names.some(name => name.includes('Conditional'))).toBe(false)
      expect(names.some(name => name.includes('2'))).toBe(true)
    } finally {
      ui.unmount()
    }
  })

  it('a changed CF generation refreshes derived text instead of reusing the old scope', async () => {
    const ui = render(<InteractiveSheetDoc doc={mountedCfDoc()} />)
    try {
      await ui.findByRole('gridcell', { name: /A1, value 2\.00/ }, { timeout: 10_000 })
      // Same value, same coordinates, new rule generation (0.000): the cached
      // key must change or the stale 0.00 formatting would persist.
      const next = mountedCfDoc()
      const sheet = next.sheets[0] as unknown as XlsxSheet
      sheet.conditionalFormatting = {
        diagnostics: [],
        rules: [{
          id: 0, priority: 1, documentOrder: 0, stopIfTrue: false,
          ranges: [{ firstRow: 0, lastRow: 2, firstCol: 0, lastCol: 1 }],
          writes: new Set(['numFmt']),
          dxf: { 'numFmt.code': '0.000' },
          definition: { kind: 'cellIs', operator: 'greaterThan', operands: [{ kind: 'number', value: 1 }], dialect: 'base', formulas: [] },
        }],
      }
      ui.rerender(<InteractiveSheetDoc doc={next} />)
      const updated = await ui.findByRole('gridcell', { name: /A1, value 2\.000/ }, { timeout: 10_000 })
      expect(updated.textContent).toContain('2.000')
    } finally {
      ui.unmount()
    }
  }, 30_000)
})

describe('scope consumption is gated by the requested key', () => {
  it('withholds a stale scope until the matching preparation publishes', () => {
    const scope = { gen: 1 } as unknown as EffectiveFormatScope
    expect(liveScopeFor({ key: 'a', scope }, 'a')).toBe(scope)
    // Delayed replacement, sheet switch and cleared state all stay on base.
    expect(liveScopeFor({ key: 'a', scope }, 'b')).toBeUndefined()
    expect(liveScopeFor({ key: 'a', scope: undefined }, 'a')).toBeUndefined()
    expect(liveScopeFor(null, 'a')).toBeUndefined()
    expect(liveScopeFor({ key: 'a', scope }, undefined)).toBeUndefined()
  })

  it('includes the CF definition generation in the producer key', () => {
    const rects = [{ r0: 0, r1: 0, c0: 0, c1: 0 }]
    const base = { sheetId: 's', valueGen: 1, cfGen: 11, locale: 'en-US', rects }
    expect(cfTextKeyFor(base)).toBe(cfTextKeyFor({ ...base }))
    // Same sheet, value generation, locale and rects — but changed rules.
    expect(cfTextKeyFor({ ...base, cfGen: 12 })).not.toBe(cfTextKeyFor(base))
    expect(cfTextKeyFor({ ...base, sheetId: 't' })).not.toBe(cfTextKeyFor(base))
  })
})

describe('red-fill-only alert has bounded zh-TW text and no added tab stop', () => {
  const redFillSheet = (): XlsxSheet => {
    const sheet = numFmtSheet('0.00')
    sheet.conditionalFormatting = {
      diagnostics: [],
      rules: [cellIsRule({ 'fill.bg': 'FFFFC7CE' }, ['fill'])],
    }
    sheet.semantics = { ...(sheet.semantics as object), locale: 'zh-TW' } as XlsxSheet['semantics']
    return sheet
  }

  it('names the reviewed localized state without raw values or new tab stops', async () => {
    const sheet = redFillSheet()
    const win = { 'fill.bg': 'FFFFC7CE' }
    const direct = heard(describeCfWin(win, undefined, undefined), TW)
    expect(direct?.text).toBe('已套用設定格式化的條件：填滿')
    expect(direct!.text.length).toBeLessThanOrEqual(128)
    expect(direct!.text).not.toContain('FFFFC7CE')

    const { budget } = trackingBudget()
    const scope = await scopeFor(sheet, budget)
    expect(scope).toBeDefined()
    const desc = heard(scope!.describe(0, 0), TW)
    expect(desc?.key).toBe(direct?.key)
    expect(desc?.text).toBe('已套用設定格式化的條件：填滿')

    const name = withCfDescription('2', desc?.text)
    expect(name).toContain('已套用設定格式化的條件：填滿')
    const ui = render(<GridSemantics {...gridFixture({ cellPresentation: () => ({ text: withCfDescription('2', desc?.text) }) })} />)
    try {
      const cells = ui.getAllByRole('gridcell', { name: /已套用設定格式化的條件：填滿/ })
      expect(cells.length).toBeGreaterThan(0)
      for (const found of cells) expect(found.textContent).toContain('2')
      const tabbable = [...ui.container.querySelectorAll('[tabindex]')].filter(node => node.getAttribute('tabindex') !== '-1')
      expect(tabbable).toHaveLength(1)
      expect(tabbable[0]!.getAttribute('role')).toBe('grid')
    } finally {
      ui.unmount()
      scope!.dispose()
    }
  })

  it('error/unknown CF announces unavailable once, never rule internals', async () => {
    const sheet = redFillSheet()
    sheet.conditionalFormatting = {
      diagnostics: [],
      rules: [{
        id: 0,
        priority: 1,
        documentOrder: 0,
        stopIfTrue: false,
        ranges: [{ firstRow: 0, lastRow: 0, firstCol: 0, lastCol: 0 }],
        writes: new Set(['numFmt']),
        dxf: { 'numFmt.code': '0.00' },
        definition: { kind: 'unresolved', type: 'expression', reason: 'cf-unsupported-rule' } as const,
      }],
    }
    const unavailable = heard(describeCfUnavailable(), TW)
    expect(unavailable?.text).toBe('無法使用設定格式化的條件')

    const { budget, net } = trackingBudget()
    const scope = await scopeFor(sheet, budget)
    expect(scope).toBeDefined()
    // The unresolved state itself is admitted: bytes exceed the bare workspace.
    expect(scope!.bytes).toBeGreaterThan(2048)
    const cell = sheet.rows[0]!.cells[0]!
    // Withheld to base formatting, never a guessed or neighboring result.
    expect(cellDisplayText(sheet, { value: cell.value, style: scope!.effectiveStyle(0, 0, cell.style) })).toBe('1.3')
    const desc = heard(scope!.describe(0, 0), TW)
    expect(desc?.text).toBe('無法使用設定格式化的條件')
    const name = withCfDescription('1.3', desc?.text)
    expect(name.split('無法使用設定格式化的條件')).toHaveLength(2)
    expect(name).not.toContain('expression')
    expect(name).not.toContain('cf-unsupported-rule')
    expect(name).not.toContain('0.00')
    scope!.dispose()
    expect(net()).toBe(0)
  })

  it('a sheet-wide unresolved rule admits every retained per-cell state', async () => {
    // 1,000 blank cells under an unevaluatable expression rule: each copied
    // unresolved state must be admitted before it is retained, and the live
    // scope must survive service disposal with its full retained bytes.
    const cells: XlsxCell[] = []
    for (let row = 0; row < 1000; row++) cells.push({ ref: `A${row + 1}`, row, col: 0, styleIndex: 0, value: null, hasCachedValue: true })
    const sheet = {
      name: 'CF',
      sheetId: 'cf',
      rows: [{ index: 0, cells }],
      cols: [],
      mergeRefs: [],
      mergeRanges: [],
      conditionalFormatting: {
        diagnostics: [],
        rules: [{
          id: 0,
          priority: 1,
          documentOrder: 0,
          stopIfTrue: false,
          ranges: [{ firstRow: 0, lastRow: 999, firstCol: 0, lastCol: 0 }],
          writes: new Set(['numFmt']),
          dxf: { 'numFmt.code': '0.00' },
          definition: { kind: 'unresolved', type: 'expression', reason: 'cf-unsupported-rule' } as const,
        }],
      },
    } as unknown as XlsxSheet
    const { budget, net } = trackingBudget()
    const one = trackingBudget()
    const single = await prepareCfTextScope(sheet, {
      rects: [{ r0: 0, r1: 0, c0: 0, c1: 0 }],
      signal: new AbortController().signal,
      budget: one.budget,
    })
    expect(single).toBeDefined()
    const perCell = single!.bytes - 2048
    expect(perCell).toBeGreaterThan(0)
    single!.dispose()
    expect(one.net()).toBe(0)
    const scope = await prepareCfTextScope(sheet, {
      rects: [{ r0: 0, r1: 999, c0: 0, c1: 0 }],
      signal: new AbortController().signal,
      budget,
    })
    expect(scope).toBeDefined()
    expect(scope!.bytes).toBe(2048 + 1000 * perCell)
    // The last cell still announces unavailable from live retained state.
    expect(heard(scope!.describe(999, 0))?.text).toBe('Conditional formatting unavailable')
    expect(cellDisplayText(sheet, { value: null, style: scope!.effectiveStyle(999, 0, undefined) })).toBe('')
    scope!.dispose()
    expect(net()).toBe(0)
  })

  it('a sheet-level unresolved sentinel admits every retained per-cell state', async () => {
    // Over-cap sheets withhold the whole preparation as one unresolved outcome
    // per cell: each copied state must be admitted before it is retained.
    const cells: XlsxCell[] = []
    for (let row = 0; row < 100; row++) cells.push({ ref: `A${row + 1}`, row, col: 0, styleIndex: 0, value: row, hasCachedValue: true })
    const sheet = {
      name: 'CF',
      sheetId: 'cf',
      rows: [{ index: 0, cells }],
      cols: [],
      mergeRefs: [],
      mergeRanges: [],
      conditionalFormatting: {
        diagnostics: [],
        rules: [{
          id: 0, priority: 1, documentOrder: 0, stopIfTrue: false,
          ranges: [{ firstRow: 0, lastRow: 99, firstCol: 0, lastCol: 0 }],
          writes: new Set(['numFmt']),
          dxf: { 'numFmt.code': '0.00' },
          definition: { kind: 'cellIs', operator: 'greaterThan', operands: [{ kind: 'number', value: 1 }], dialect: 'base', formulas: [] },
        }],
        unresolvedSheet: { reason: 'cf-resource-limit', writes: 'ALL' as const },
      },
    } as unknown as XlsxSheet
    const { budget, net } = trackingBudget()
    const scope = await prepareCfTextScope(sheet, {
      rects: [{ r0: 0, r1: 99, c0: 0, c1: 0 }],
      signal: new AbortController().signal,
      budget,
    })
    expect(scope).toBeDefined()
    // Exact admission: workspace plus one retained entry per requested cell.
    // (measureCfCellBytes over {properties:{}} plus the 17-char reason.)
    expect(scope!.bytes).toBe(2048 + 100 * (24 + 24 + 24 + 40 + 16 + (16 + 17 * 2)))
    expect(heard(scope!.describe(99, 0))?.text).toBe('Conditional formatting unavailable')
    expect(cellDisplayText(sheet, { value: 99, style: scope!.effectiveStyle(99, 0, undefined) })).toBe('99')
    scope!.dispose()
    expect(net()).toBe(0)
  })
})

describe('format budget refusal releases descriptor workspace', () => {
  it('zero budget refuses allocation; lifecycles return to baseline', async () => {
    const sheet = numFmtSheet('0.00')
    const refusing = trackingBudget(true)
    await expect(scopeFor(sheet, refusing.budget)).rejects.toMatchObject({ name: 'PackageError', code: 'resource-limit' })
    expect(refusing.net()).toBe(0)

    const live = trackingBudget()
    const scope = await scopeFor(sheet, live.budget)
    expect(scope).toBeDefined()
    expect(scope!.bytes).toBeGreaterThan(0)
    const { budget, settled, net } = trackingBudget()
    const cache = new SemanticPresentationCache(sheet, budget)
    const cell = sheet.rows[0]!.cells[0]!
    const first = cache.get(cell, inputOf(scope!, cell))
    expect(first.text).toBe('1.25')
    // A refused presentation never caches and never charges.
    const refused = formatCellPresentation(sheet, cell, refusing.budget)
    expect(refused).toMatchObject({ text: 'Value unavailable (formatting memory budget).', state: 'error' })
    scope!.dispose()
    cache.dispose()
    // Settled exactly once: dispose is idempotent and releases the entry charge.
    expect(settled.map(entry => (entry as { text?: string }).text)).toContain('1.25')
    const settledCount = settled.length
    cache.dispose()
    scope!.dispose()
    expect(settled).toHaveLength(settledCount)
    expect(live.net()).toBe(0)
    expect(net()).toBe(0)

    // Long rule internals never reach accessible names.
    const longFormula = `IF(${ 'A1>1,'.repeat(400)}TRUE)`
    expect(longFormula.length).toBeGreaterThan(1000)
    const name = withCfDescription('1.3', heard(describeCfUnavailable(), TW)?.text)
    expect(name).not.toContain(longFormula.slice(0, 32))
    expect(name.length).toBeLessThanOrEqual(128)
  })

  it('chunks large viewport rects so preparation does not exceed admitted batch', async () => {
    const fs = await import('node:fs')
    const path = await import('node:path')
    const { OfficePackage } = await import('../src/core/zip')
    const { parseXlsx } = await import('../src/xlsx/parse')
    const xlsxPath = path.resolve(__dirname, 'fixtures/xlsx-cf/stage1-numfmt-accessibility.xlsx')
    const bytes = new Uint8Array(fs.readFileSync(xlsxPath))
    const doc = await parseXlsx(await OfficePackage.load(bytes))
    const sheet = doc.sheets[0]!
    const { budget } = trackingBudget()
    // A single large rect of 66 rows x 27 cols = 1782 cells (typical 50% zoom viewport)
    const scope = await prepareCfTextScope(sheet, {
      rects: [{ r0: 0, r1: 65, c0: 0, c1: 26 }],
      signal: new AbortController().signal,
      budget,
    })
    expect(scope).toBeDefined()
    const styleB2 = scope!.effectiveStyle(1, 1, undefined)
    expect(styleB2?.formatCode).toBe('0.00')
    expect(styleB2?.fillColor).toBe('FFFFC7CE')
    scope?.dispose()
  })

  it('refuses a single rect over the per-call prepared-cell cap instead of slicing it', async () => {
    const fs = await import('node:fs')
    const path = await import('node:path')
    const { OfficePackage } = await import('../src/core/zip')
    const { parseXlsx } = await import('../src/xlsx/parse')
    const bytes = new Uint8Array(fs.readFileSync(path.resolve(__dirname, 'fixtures/xlsx-cf/stage1-numfmt-accessibility.xlsx')))
    const sheet = (await parseXlsx(await OfficePackage.load(bytes))).sheets[0]!
    const { budget } = trackingBudget()
    await expect(prepareCfTextScope(sheet, {
      rects: [{ r0: 0, r1: 1048575, c0: 0, c1: 0 }],
      signal: new AbortController().signal,
      budget,
    })).rejects.toMatchObject({ code: 'resource-limit' })
  })
})

describe('regression bot P2: clockGen in cfTextKey', () => {
  it('includes clockGen (and, PR #81 bot P2, the dependency generation) in the display text scope key', () => {
    const fs = require('node:fs')
    const src = fs.readFileSync('src/components/xlsx/InteractiveSheetDoc.tsx', 'utf8')
    expect(src).toMatch(/cfTextKeyFor\(\{[^}]*rects: cfTextRects \}\), remote\?\.merges\(activeSheetId\)\.gen \?\? -1, tickGen, cfDepGen \?\? null\]/)
  })
})

describe('the midnight tick re-prepares only sheets that read the clock (S5-M, Ruling M2)', () => {
  /** One mounted resident sheet (parsed, so the parse's `clockFree` fact is real) under a clock 10 s before local midnight;
   * resolves with how many CF paint preparations the tick caused. */
  async function preparationsAcrossMidnight(doc: XlsxDocument): Promise<{ before: number; after: number }> {
    const { createObjectWorkbookSource } = await import('../src/xlsx/view/source')
    const paint = await import('../src/xlsx/cf/render')
    const { SheetTileRenderer } = await import('../src/components/xlsx/sheetTiles')
    const source = createObjectWorkbookSource(doc, `tick-${Math.random()}`)
    vi.useFakeTimers({ toFake: ['setTimeout', 'clearTimeout', 'Date'], now: new Date(2026, 5, 10, 23, 59, 50) })
    const actual = paint.prepareCfPaint
    let calls = 0
    const spy = vi.spyOn(paint, 'prepareCfPaint').mockImplementation(async (s, options) => { calls++; return actual(s, options) })
    const presented = vi.spyOn(SheetTileRenderer.prototype, 'present')
    const ui = render(<InteractiveSheetDoc doc={doc} source={source} />)
    try {
      await vi.waitFor(() => expect(presented).toHaveBeenCalled())
      await act(async () => { await vi.advanceTimersByTimeAsync(2000) })
      const before = calls
      await act(async () => { await vi.advanceTimersByTimeAsync(15_000) })
      await act(async () => { await vi.advanceTimersByTimeAsync(2000) })
      return { before, after: calls }
    } finally { ui.unmount(); spy.mockRestore(); presented.mockRestore(); vi.useRealTimers() }
  }

  it('a TODAY() or timePeriod rule sheet is prepared again once at the tick; a sheet with no clock-dependent rule is not', async () => {
    const { load, withPaint, workbookBytes, cfBlock, exprRule, cellIsRule } = await import('./helpers/cf-views')
    const cells = { A1: 1, A2: 2, A3: 3 }
    // Parsed under evidence, the TODAY() expression compiles and reports that it reads the clock; a timePeriod rule always does.
    const today = await withPaint(() => load(workbookBytes(cells, cfBlock('A1:A3', exprRule('$A1=TODAY()', 1, 0))), 'cached'))
    const period = await load(workbookBytes(cells, cfBlock('A1:A3', '<cfRule type="timePeriod" timePeriod="today" priority="1" dxfId="1"><formula>FLOOR(A1,1)=TODAY()</formula></cfRule>')), 'cached')
    const plain = await load(workbookBytes(cells, cfBlock('A1:A3', cellIsRule('greaterThan', '1', 1, 0))), 'cached')
    expect(today.sheet.conditionalFormatting?.clockFree).toBeUndefined()
    expect(period.sheet.conditionalFormatting?.clockFree).toBeUndefined()
    expect(plain.sheet.conditionalFormatting?.clockFree).toBe(true)
    for (const [name, l] of [['TODAY()', today], ['timePeriod', period]] as const) {
      const r = await preparationsAcrossMidnight(l.doc)
      expect(r.after, `${name} sheet re-prepares at the tick`).toBeGreaterThan(r.before)
    }
    const free = await preparationsAcrossMidnight(plain.doc)
    expect(free.before).toBeGreaterThan(0)
    expect(free.after, 'a clock-free sheet sees no tick: zero preparations').toBe(free.before)
  })
})

describe('a formula rule announces what its Stage 1 twin announces and adds no tab stop (S5-Q, Lesson 10)', () => {
  it('the accessible name and the focus order are the twin\'s, with no formula text', async () => {
    const { load, withPaint, workbookBytes, cfBlock, exprRule, cellIsRule, textLeg, frameHosts } = await import('./helpers/cf-views')
    const bytes = workbookBytes({ A2: 1, A3: 2, C2: 1, C3: 2, E2: 1, E3: 2 }, cfBlock('C2:C3', exprRule('$A2&gt;1', 1, 0)) + cfBlock('E2:E3', cellIsRule('greaterThan', '1', 2, 0)))
    await withPaint(async () => {
      const l = await load(bytes, 'cached')
      const legs = await textLeg(l, ['C3', 'E3'], { hosts: frameHosts() })
      const formula = legs.get('C3')!.desc!, twin = legs.get('E3')!.desc!
      expect(formula).toBe(twin)
      const text = formula.split('|')[1]!
      expect(text).toBe('Conditional formatting applied: fill')
      expect(text).not.toMatch(/[=$]|[A-Z]\d|\(/)
      const tabbableOf = (name: string): string[] => {
        const ui = render(<GridSemantics {...gridFixture({ cellPresentation: () => ({ text: withCfDescription('2', name) }) })} />)
        try { return [...ui.container.querySelectorAll('[tabindex]')].filter(node => node.getAttribute('tabindex') !== '-1').map(node => node.getAttribute('role') ?? '') } finally { ui.unmount() }
      }
      expect(tabbableOf(text)).toEqual(['grid'])
      expect(tabbableOf(text)).toEqual(tabbableOf(undefined as unknown as string))
    })
  })
})

describe('the mounted viewer forwards the context: accessible names and copy (fix round 1 #5)', () => {
  const NOW = Date.UTC(2026, 10, 16, 12), SERIAL = Math.floor(NOW / 86_400_000) + 25569
  type Helpers = typeof import('./helpers/cf-views')
  // Cell names carry the CF state once the viewer's text scope is prepared; count those preparations so a mount reads
  // the name after they settle, however long the runner takes.
  // Keyed by the mount's workbook source, so concurrent mounts never read each other's progress.
  const textPreparations = new Map<unknown, { pending: number; settled: number }>()
  const preparationsOf = (source: unknown) => textPreparations.get(source) ?? textPreparations.set(source, { pending: 0, settled: 0 }).get(source)!
  beforeEach(async () => {
    const text = await import('../src/xlsx/cf/text')
    const prepare = text.prepareCfTextScope
    vi.spyOn(text, 'prepareCfTextScope').mockImplementation((...args) => {
      const progress = preparationsOf(args[1].workbook)
      progress.pending++
      return prepare(...args).finally(() => { progress.pending--; progress.settled++ })
    })
  })
  afterEach(() => { vi.restoreAllMocks() })
  /** Mounts `doc` (resident store), waits until the viewer's CF text preparations settle, returns the cell's accessible name and the copy text of `copyAt`. */
  async function mounted(doc: XlsxDocument, ref: string, options: { copyAt?: string } = {}): Promise<{ name: string; copied?: string }> {
    const { createObjectWorkbookSource } = await import('../src/xlsx/view/source')
    const source = createObjectWorkbookSource(doc, `mounted-${Math.random()}`)
    let copied: string | undefined
    const writeText = vi.fn(async (text: string) => { copied = text })
    Object.defineProperty(navigator, 'clipboard', { configurable: true, value: { writeText } })
    const ui = render(<InteractiveSheetDoc doc={doc} source={source} />)
    try {
      const cell = () => ui.queryAllByRole('gridcell', { name: new RegExp(`^${ref}, value `) })[0] ?? null
      await vi.waitFor(() => expect(cell()?.getAttribute('aria-label') ?? cell()?.textContent ?? '').toMatch(/Conditional formatting|value \S/), { timeout: 20_000 })
      const progress = preparationsOf(source)
      await vi.waitFor(() => { expect(progress.settled).toBeGreaterThan(0); expect(progress.pending).toBe(0) }, { timeout: 60_000 })
      // A settled scope re-renders the grid; its effects may start a newer preparation, which must settle too.
      await act(async () => {})
      await vi.waitFor(() => expect(progress.pending).toBe(0), { timeout: 60_000 })
      const name = cell()?.getAttribute('aria-label') ?? cell()?.textContent ?? ''
      if (options.copyAt) {
        fireEvent.change(ui.getByRole('textbox', { name: 'Go To cell' }), { target: { value: options.copyAt } })
        fireEvent.click(ui.getByRole('button', { name: 'Go To' }))
        fireEvent.click(ui.getByRole('button', { name: 'Copy selection' }))
        await vi.waitFor(() => expect(writeText).toHaveBeenCalled(), { timeout: 10_000 })
      }
      return { name, ...(copied !== undefined ? { copied } : {}) }
    } finally { ui.unmount(); Reflect.deleteProperty(navigator, 'clipboard') }
  }
  const APPLIED = /Conditional formatting applied/, UNAVAILABLE = /unavailable/i
  const policyDoc = async (h: Helpers, policy: 'cached' | 'engine') => (await h.load(h.workbookBytes(
    { A2: 1, A3: 2, A4: 3, C2: 1, C3: 2, C4: 3, B2: { f: 'A2*2' }, B3: { f: 'A3*2' }, B4: { f: 'A4*2' } }, h.cfBlock('C2:C4', h.exprRule('$B2&gt;3', 1, 2))), policy)).doc

  it('policy: an uncached footprint is announced and copied formatted under the engine policy, and withheld (base text) under the cached one', async () => {
    const h = await import('./helpers/cf-views')
    await h.withPaint(async () => {
      const engine = await mounted(await policyDoc(h, 'engine'), 'C4', { copyAt: 'C4' })
      expect(engine.name).toMatch(APPLIED); expect(engine.copied).toBe('3.00')
      const cached = await mounted(await policyDoc(h, 'cached'), 'C4', { copyAt: 'C4' })
      // The batch that reads an uncached formula value fails closed whole: base text, nothing applied.
      expect(cached.name).not.toMatch(APPLIED); expect(cached.copied).toBe('3')
    })
  }, 90_000)

  it('clock: TODAY() is announced for the day the consumer samples; a day after the load it is withheld, or announced under the rules-tick reading', async () => {
    const h = await import('./helpers/cf-views')
    const { CF_ACROSS_MIDNIGHT_CAP, injectCfAcrossMidnightReadings } = await import('../src/xlsx/cf/midnight')
    const caps = h.REGISTERED.filter(id => !id.startsWith('formula:calc-manual-'))
    const bytes = h.workbookBytes({ ...Object.fromEntries([-1, 0, 1].map((d, i) => [`A${i + 2}`, SERIAL + d])), C2: 0, C3: 0, C4: 0 }, h.cfBlock('C2:C4', h.exprRule('$A2=TODAY()', 1, 0)))
    const doc = (await h.load(bytes, 'cached')).doc
    vi.useFakeTimers({ toFake: ['Date'], now: NOW })
    try {
      await h.withPaint(async () => {
        expect((await mounted(doc, 'C3')).name, 'today').toMatch(APPLIED)
        expect((await mounted(doc, 'C2')).name, 'yesterday is not today').not.toMatch(APPLIED)
      }, caps)
      vi.setSystemTime(NOW + 86_400_000)
      // The across-midnight follow-up: the document was loaded on NOW's day; unregistered, the next day withholds the clock rule.
      await h.withPaint(async () => {
        expect((await mounted(doc, 'C3')).name, 'a day later').not.toMatch(APPLIED)
        expect((await mounted(doc, 'C4')).name, 'a day later, withheld').toMatch(UNAVAILABLE)
      }, caps)
      injectCfAcrossMidnightReadings({ [CF_ACROSS_MIDNIGHT_CAP]: 'rules-tick' })
      try {
        await h.withPaint(async () => {
          expect((await mounted(doc, 'C4')).name, 'tomorrow is today a day later (rules-tick)').toMatch(APPLIED)
        }, [...caps, CF_ACROSS_MIDNIGHT_CAP])
      } finally { injectCfAcrossMidnightReadings(null) }
    } finally { vi.useRealTimers() }
  }, 120_000)

  it('manual calculation: the saved values are announced with the capability, and the rule is withheld without it', async () => {
    const h = await import('./helpers/cf-views')
    await h.withPaint(async () => {
      // The mounted viewer reads the wall clock: the document is loaded on that day.
      const doc = (await h.load(h.inputBytes('stage5-calc-manual'), 'cached', undefined, Date.now())).doc
      expect((await mounted(doc, 'C2')).name).toMatch(APPLIED)
      expect((await mounted(doc, 'C3')).name).not.toMatch(APPLIED)
    })
    await h.withPaint(async () => {
      const doc = (await h.load(h.inputBytes('stage5-calc-manual'), 'cached', undefined, Date.now())).doc
      expect((await mounted(doc, 'C2')).name).toMatch(UNAVAILABLE)
    }, h.REGISTERED.filter(id => !id.startsWith('formula:calc-manual-')))
  }, 90_000)

  it('scrolled (viewport) paint: a whole-column formula rule evaluates under the document policy and workbook the viewer holds', async () => {
    const h = await import('./helpers/cf-views')
    const { createObjectWorkbookSource } = await import('../src/xlsx/view/source')
    const { SheetTileRenderer } = await import('../src/components/xlsx/sheetTiles')
    await h.withPaint(async () => {
      // `C:C` is open-ended, so the interactive viewer prepares it per viewport (cfNeedsViewport), not through the asset lease.
      const l = await h.load(h.workbookBytes({ A2: 1, A3: 2, A4: 3, C2: 1, C3: 2, C4: 3, B2: { f: 'A2*2' }, B3: { f: 'A3*2' }, B4: { f: 'A4*2' }, ...Object.fromEntries(Array.from({ length: 300 }, (_, i) => [`B${i + 5}`, 5])) }, h.cfBlock('C:C', h.exprRule('$B1&gt;3', 1, 0))), 'engine')
      const frames: import('../src/components/xlsx/sheetTiles').SheetFrame[] = []
      const present = SheetTileRenderer.prototype.present
      const spy = vi.spyOn(SheetTileRenderer.prototype, 'present').mockImplementation(function (this: InstanceType<typeof SheetTileRenderer>, ctx, frame) { frames.push(frame); return present.call(this, ctx, frame) })
      const paint = await import('../src/xlsx/cf/render')
      const calls: Array<Parameters<typeof paint.prepareCfPaint>[1]> = [], viewportBatches: Array<Awaited<ReturnType<typeof paint.prepareCfPaint>>> = []
      const actual = paint.prepareCfPaint
      const paintSpy = vi.spyOn(paint, 'prepareCfPaint').mockImplementation(async (sheet, options) => { calls.push(options); const out = await actual(sheet, options); if (options?.viewport) viewportBatches.push(out); return out })
      const ui = render(<InteractiveSheetDoc doc={l.doc} source={createObjectWorkbookSource(l.doc, `viewport-${Math.random()}`)} />)
      try {
        await vi.waitFor(() => expect(calls.length).toBeGreaterThan(0), { timeout: 20_000 })
        expect(calls.some(c => c?.viewport), 'the scrolled path is the one taken').toBe(true)
        // The batch the viewport path itself prepared (not the asset lease's) evaluates the formula: C4 (B4 = 6 > 3) paints, C2 does not.
        await vi.waitFor(() => expect(viewportBatches.length).toBeGreaterThan(0), { timeout: 20_000 })
        expect(viewportBatches[0]?.layer.styleAt(3, 2, undefined)?.fillColor).toBeDefined()
        expect(viewportBatches[0]?.layer.styleAt(1, 2, undefined)?.fillColor).toBeUndefined()
        // A scroll prepares the next viewport through the component's own effect (the first batch came from the asset lease): its
        // batch must evaluate the formula under the same context.
        const before = viewportBatches.length
        await act(async () => { const scroller = ui.getByTestId('officeview-sheet-scroller'); scroller.scrollTop = 2000; fireEvent.scroll(scroller); await new Promise(r => setTimeout(r, 300)) })
        await vi.waitFor(() => expect(viewportBatches.length).toBeGreaterThan(before), { timeout: 20_000 })
        // B holds 5 in every far row, so the rule is true down the scrolled region: the batch the scroll prepared paints some of it.
        const scrolled = viewportBatches.at(-1)
        expect(Array.from({ length: 150 }, (_, i) => scrolled?.layer.styleAt(40 + i, 2, undefined)?.fillColor).some(c => c !== undefined)).toBe(true)
        await vi.waitFor(() => expect(frames.some(f => f.assets?.conditionalFormatting?.layer.styleAt(3, 2, undefined)?.fillColor)).toBe(true), { timeout: 20_000 })
        expect(frames.some(f => f.assets?.conditionalFormatting?.layer.styleAt(1, 2, undefined)?.fillColor), 'C2 (B2 = 2, not > 3) never paints').toBe(false)
      } finally { ui.unmount(); spy.mockRestore(); paintSpy.mockRestore() }
    })
  }, 60_000)

  it('cross-sheet: the other sheet is read through the workbook the viewer holds, and withheld when it is absent', async () => {
    const h = await import('./helpers/cf-views')
    await h.withPaint(async () => {
      const l = await h.load(h.fixtureBytes('stage5-cross-sheet'), 'cached', 'Sheet1')
      const names = await Promise.all(['B2', 'B3', 'B4', 'B5'].map(async ref => (await mounted(l.doc, ref)).name))
      expect(names.some(n => APPLIED.test(n)), 'the cross-sheet rule paints from Sheet2').toBe(true)
      const alone = { ...l.doc, sheets: [l.sheet] } as XlsxDocument
      const lonely = await Promise.all(['B2', 'B3', 'B4', 'B5'].map(async ref => (await mounted(alone, ref)).name))
      expect(lonely.some(n => APPLIED.test(n))).toBe(false)
    })
  }, 120_000)
})
