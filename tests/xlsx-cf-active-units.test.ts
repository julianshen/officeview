// @vitest-environment node
/**
 * Ruling S3-I1-UNITS (owner, 2026-11-14): a CF preparation's per-call work is capped in deterministic work units
 * (`CF_LIMITS.activeUnits`), never in wall time. The clock drives the cooperative yield only, so the result, the
 * refusal and the unit count of every budget-driven path are the same under a frozen clock and under one that
 * advances 1,000 ms per read.
 */
import { heard } from './helpers/cf-words'
import { afterEach, describe, expect, it, vi } from 'vitest'
import { CF_LIMITS, createCfMemory, createCfWorkBudget, type CfWorkBudget } from '../src/xlsx/cf/limits'
import { createCfService } from '../src/xlsx/cf/service'
import { createResidentCfSource } from '../src/xlsx/cf/statistics'
import { prepareCfPaint, residentSource } from '../src/xlsx/cf/render'
import { prepareCfTextScope } from '../src/xlsx/cf/text'
import { cfRulesVersion, prepareCfRemote } from '../src/xlsx/view/pagedSource'
import type { CfRule, CfStamp, SourceRect } from '../src/xlsx/cf/model'
import type { XlsxCell, XlsxSheet } from '../src/xlsx/types'
import type { FormatBudget } from '../src/xlsx/view/formatWorkspace'
import { barRule, barSheet, withBars } from './helpers/cf-bars'

const frozen = (): (() => number) => () => 0
const racing = (): (() => number) => { let t = 0; return () => (t += 1000) }
/** Every default budget (per-call, bounds, statistics) reads `performance.now()`: drive them all from `clock`. */
async function underClock<T>(clock: () => number, run: () => Promise<T>): Promise<T> {
  const spy = vi.spyOn(performance, 'now').mockImplementation(clock)
  try { return await run() } finally { spy.mockRestore() }
}
afterEach(() => { vi.restoreAllMocks() })

const ROWS = 60
const rect = (firstRow: number, lastRow: number): SourceRect => ({ firstRow, lastRow, firstCol: 0, lastCol: 0 })
const cells = (n: number): XlsxCell[] => Array.from({ length: n }, (_, r) => ({ ref: `A${r + 1}`, row: r, col: 0, value: (r * 37) % 101, styleIndex: 0, hasCachedValue: true }) as XlsxCell)
function rules(rows: number): CfRule[] {
  const all = rect(0, rows - 1), base = { dialect: 'base', formulas: [] } as const
  return [
    { id: 1, priority: 1, documentOrder: 0, stopIfTrue: false, ranges: [all], writes: new Set(['font.bold']), dxf: { 'font.bold': true },
      definition: { kind: 'cellIs', operator: 'greaterThan', operands: [{ kind: 'number', value: 50 }], ...base } },
    { id: 2, priority: 2, documentOrder: 1, stopIfTrue: false, ranges: [all], writes: new Set(['fill']), dxf: { 'fill.pattern': 'solid', 'fill.bg': 'FF00FF00' },
      definition: { kind: 'top10', rank: 5, percent: false, bottom: false, ...base } },
    { id: 3, priority: 3, documentOrder: 2, stopIfTrue: false, ranges: [all], writes: new Set(['colorScale', 'fill']),
      definition: { kind: 'colorScale', points: [{ bound: { type: 'min' }, argb: 0xfff8696b }, { bound: { type: 'max' }, argb: 0xff63be7b }], ...base } },
    { ...barRule(all, {}, 4) },
  ] as CfRule[]
}
function sheet(rows = ROWS): XlsxSheet {
  const all = cells(rows)
  return {
    name: 'U', sheetId: 'u', rows: all.map((cell, r) => ({ index: r, cells: [cell] })), cols: [{ min: 0, max: 0, widthChars: 200 / 7 }],
    merges: [], mergeRanges: [], conditionalFormatting: { diagnostics: [], rules: rules(rows) },
  } as unknown as XlsxSheet
}
const stampOf = (s: XlsxSheet): CfStamp => ({ owner: 'units', sheetId: s.sheetId!, workbookValueGen: 1, cfGen: cfRulesVersion(s.conditionalFormatting!), viewGen: 1, structureGen: 1, clockGen: 1 })
const formatBudget = { reserve: () => {}, release: () => {}, retain: (_t: unknown, _b: unknown, commit: () => void) => { commit() }, settle: () => {} } as unknown as FormatBudget

/** One `prepareCf` call through the service; returns every cell's outcome, or the refusal, and the per-call units. */
async function serviceRun(source: 'render' | 'statistics', budget?: () => CfWorkBudget) {
  const s = sheet(), stamp = stampOf(s), memory = createCfMemory()
  const service = createCfService(s.conditionalFormatting!, memory, { evidence: { allows: () => true }, ...(budget ? { budget } : {}) })
  const src = source === 'render' ? residentSource(s, stamp, memory, 'engine') : createResidentCfSource(s.rows.flatMap(r => r.cells), s.sheetId!, stamp, memory)
  try {
    const lease = await service.prepareCf({ stamp, sourceRects: [rect(0, ROWS - 1)], signal: new AbortController().signal, grantBytes: CF_LIMITS.scratchBytes }, src)
    const out = Array.from({ length: ROWS }, (_, r) => lease.value.at(r, 0))
    lease.release()
    return JSON.stringify(out, (_k, v) => v instanceof Set ? [...v] : v)
  } catch (error) { return `refused ${(error as { code?: string }).code ?? (error as Error).message}` } finally { service.dispose() }
}

describe('S3-I1-UNITS: a per-call budget refuses on work units, never on wall time', () => {
  it('a budget whose clock advances 1,000 ms per read admits the same work as a frozen one', () => {
    for (const now of [frozen(), racing()]) {
      const budget = createCfWorkBudget({ now })
      for (let i = 0; i < 300; i++) {
        const spent = budget.spend(1)
        expect(spent).not.toBe('refused')
        if (spent === 'yield') budget.resume()
      }
      expect(budget.units).toBe(300)
    }
  })

  it('a call at exactly CF_LIMITS.activeUnits admits; one unit more refuses, under either clock', () => {
    expect(Number.isSafeInteger(CF_LIMITS.activeUnits) && CF_LIMITS.activeUnits > 0).toBe(true)
    for (const now of [frozen(), racing()]) {
      const budget = createCfWorkBudget({ now })
      let left = CF_LIMITS.activeUnits
      while (left > 0) {
        const n = Math.min(left, 128), spent = budget.spend(n)
        expect(spent).not.toBe('refused')
        if (spent === 'yield') budget.resume()
        left -= n
      }
      expect(budget.units).toBe(CF_LIMITS.activeUnits)
      expect(budget.spend(1)).toBe('refused')
      expect(budget.spend(0)).toBe('refused') // a refusal is final
    }
  })

  it('units spent while paused (before resume) still count, so the count cannot depend on when the clock yields', () => {
    const budget = createCfWorkBudget({ now: racing() })
    expect(budget.spend(5)).toBe('yield')
    expect(budget.spend(7)).toBe('yield')
    expect(budget.units).toBe(12)
  })

  it('a whole-scan budget keeps its own CF_LIMITS.workUnits cap, separate from the per-call cap', () => {
    const scan = createCfWorkBudget({ now: frozen(), scan: true })
    for (let n = 0; n < 7812; n++) { expect(scan.spend(128)).toBe('yield'); scan.resume() }
    expect(scan.spend(64)).toBe('continue'); expect(scan.units).toBe(CF_LIMITS.workUnits)
    expect(scan.spend(1)).toBe('refused')
    const capped = createCfWorkBudget({ now: frozen(), scan: true, maxUnits: 10 })
    expect(capped.spend(10)).toBe('continue'); expect(capped.spend(1)).toBe('refused')
  })
})

describe('S3-I1-UNITS: every budget-driven path gives the same result under a frozen and a racing clock', () => {
  it('prepareCf (default per-call, bounds and statistics budgets) over both resident sources', async () => {
    await withBars(async () => {
      for (const source of ['render', 'statistics'] as const) {
        const still = await underClock(frozen(), () => serviceRun(source))
        const fast = await underClock(racing(), () => serviceRun(source))
        expect(still.startsWith('refused'), source).toBe(false)
        expect(fast, source).toBe(still)
      }
    })
  })

  it('the per-call unit count is the same under both clocks', async () => {
    await withBars(async () => {
      for (const source of ['render', 'statistics'] as const) {
        const counts: number[] = []
        for (const now of [frozen(), racing()]) {
          let budget: CfWorkBudget | undefined
          expect(await serviceRun(source, () => (budget = createCfWorkBudget({ now })))).not.toMatch(/^refused/)
          counts.push(budget!.units)
        }
        expect(counts[0], source).toBeGreaterThan(0)
        expect(counts[1], source).toBe(counts[0])
      }
    })
  })

  it('the text path (multi-chunk), the paint path and the paged wire path', async () => {
    await withBars(async () => {
      const rows = 2_500
      const text = async () => {
        // A multi-chunk bar scope (1,000-cell chunks sharing one statistics scan), as the text-stats tests use.
        const scope = await prepareCfTextScope(barSheet(cells(rows).map(c => c.value as number)), { rects: [{ r0: 0, r1: rows - 1, c0: 0, c1: 0 }], signal: new AbortController().signal, budget: formatBudget })
        if (!scope) return 'unavailable'
        const out = Array.from({ length: rows }, (_, r) => [heard(scope.describe(r, 0)), scope.effectiveStyle(r, 0, undefined)])
        scope.dispose()
        return JSON.stringify(out)
      }
      const paint = async () => {
        const batch = await prepareCfPaint(sheet())
        if (!batch) return 'unavailable'
        const out = Array.from({ length: ROWS }, (_, r) => [batch.barAt(r, 0), batch.layer.styleAt(r, 0, undefined)])
        batch.dispose()
        return JSON.stringify(out)
      }
      const wire = async () => {
        const s = sheet(), st = stampOf(s), memory = createCfMemory()
        const reply = await prepareCfRemote({ rects: [{ r0: 0, r1: ROWS - 1, c0: 0, c1: 0 }], stamp: { ...st }, grantBytes: 1 << 22 }, s.sheetId!, residentSource(s, st, memory, 'engine'), s.conditionalFormatting!, memory)
        return JSON.stringify(reply)
      }
      for (const [name, run] of [['text', text], ['paint', paint], ['wire', wire]] as const) {
        const still = await underClock(frozen(), run)
        const fast = await underClock(racing(), run)
        expect(still, name).not.toBe('unavailable')
        // Each path must actually paint or describe CF here, so the comparison is not two empty results.
        expect(still, name).toMatch(name === 'paint' ? /fillColor/ : /dataBar/)
        expect(fast, name).toBe(still)
      }
    })
  }, 60_000)
})

describe('S3-I1-UNITS: the default per-call budget refuses deterministically past CF_LIMITS.activeUnits', () => {
  // A colour scale checks its scope against every sheet merge: ranges x merges units (service blockScope), so the
  // merge count moves the call's units one for one. Merges far from the rule leave the result unchanged.
  const merges = (n: number): SourceRect[] => Array.from({ length: n }, (_, i) => ({ firstRow: 1000 + i * 2, lastRow: 1001 + i * 2, firstCol: 5, lastCol: 6 }))
  const scaleSheet = (): XlsxSheet => ({ ...sheet(10), conditionalFormatting: { diagnostics: [], rules: [rules(10)[2]!] } } as unknown as XlsxSheet)
  async function run(mergeCount: number, budget?: () => CfWorkBudget): Promise<string> {
    const s = scaleSheet(), stamp = stampOf(s), memory = createCfMemory()
    const service = createCfService(s.conditionalFormatting!, memory, { evidence: { allows: () => true }, merges: merges(mergeCount), ...(budget ? { budget } : {}) })
    try {
      const lease = await service.prepareCf({ stamp, sourceRects: [rect(0, 9)], signal: new AbortController().signal, grantBytes: CF_LIMITS.scratchBytes }, residentSource(s, stamp, memory, 'engine'))
      const out = JSON.stringify(Array.from({ length: 10 }, (_, r) => lease.value.at(r, 0)))
      lease.release()
      return out
    } catch (error) { return `refused ${(error as { code?: string }).code}: ${(error as Error).message}` } finally { service.dispose() }
  }

  it('the call at exactly the cap admits and one unit over refuses with the existing code', async () => {
    // Count the call's units with one merge on an unlimited scan budget, then size the merges to land on the cap.
    let counter: CfWorkBudget | undefined
    const reference = await run(1, () => (counter = createCfWorkBudget({ now: frozen(), scan: true, maxUnits: 10_000_000 })))
    expect(reference).not.toMatch(/^refused/)
    const atCap = 1 + CF_LIMITS.activeUnits - counter!.units
    expect(atCap).toBeGreaterThan(1)
    for (const clock of [frozen(), racing()]) {
      expect(await underClock(clock, () => run(atCap))).toBe(reference)
      expect(await underClock(clock, () => run(atCap + 1))).toBe('refused resource-limit: CF preparation exceeds its admitted batch')
    }
  }, 60_000)
})

describe('Task 26 (Lesson 9): icon rules keep the largest production call under CF_LIMITS.activeUnits / 5', () => {
  const th = (type: 'num' | 'percent' | 'percentile', value: number) => ({ bound: { type, value }, gte: true })
  const iconDef = (thresholds: ReturnType<typeof th>[], custom?: { set: '3Flags' | 'NoIcons'; iconId: number }[]) => ({
    kind: 'iconSet', dialect: 'base', formulas: [], set: '3Arrows', thresholds, reverse: false, showValue: true, percentAttr: true, sheetRightToLeft: false, ...(custom ? { custom } : {}),
  })
  const ROWS_POPULATED = 5_000
  function iconSheet(): XlsxSheet {
    const all = rect(0, ROWS_POPULATED - 1)
    const defs = [
      iconDef([th('percentile', 0), th('percentile', 33), th('percentile', 67)]),
      iconDef([th('percent', 0), th('percent', 33), th('percent', 67)]),
      iconDef([th('num', 0), th('num', 1000), th('num', 3000)]),
      iconDef([th('num', 0), th('num', 2000), th('num', 4000)], [{ set: '3Flags', iconId: 2 }, { set: 'NoIcons', iconId: 0 }, { set: '3Flags', iconId: 0 }]),
    ]
    const rules = defs.map((definition, i) => ({ id: i + 1, priority: i + 1, documentOrder: i, stopIfTrue: false, ranges: [all], writes: new Set(['iconSet']), definition })) as unknown as CfRule[]
    const rows = Array.from({ length: ROWS_POPULATED }, (_, r) => ({ index: r, cells: [{ ref: `A${r + 1}`, row: r, col: 0, value: r, styleIndex: 0, hasCachedValue: true } as XlsxCell] }))
    return { name: 'I', sheetId: 'i', rows, cols: [], merges: [], mergeRanges: [], conditionalFormatting: { diagnostics: [], rules } } as unknown as XlsxSheet
  }

  it('1,000 text-path cells and 256 paint-path cells, four icon rules each', async () => {
    const { injectCfIconSelections } = await import('../src/xlsx/cf/evidence')
    injectCfIconSelections({ 'icon:thresholds-percentile-inc-exc': 'inc' })
    try {
      for (const cellsPerCall of [1000, 256]) {
        const s = iconSheet(), stamp = stampOf(s), memory = createCfMemory()
        let counter: CfWorkBudget | undefined
        const service = createCfService(s.conditionalFormatting!, memory, { evidence: { allows: () => true },
          budget: () => (counter = createCfWorkBudget({ now: frozen(), scan: true, maxUnits: 10_000_000 })) })
        const lease = await service.prepareCf({ stamp, sourceRects: [rect(1000, 1000 + cellsPerCall - 1)], signal: new AbortController().signal, grantBytes: CF_LIMITS.scratchBytes }, residentSource(s, stamp, memory, 'engine'))
        let icons = 0
        for (let r = 1000; r < 1000 + cellsPerCall; r++) { const o = lease.value.at(r, 0); if (o.kind === 'ready' && o.value.visual?.iconSet) icons++ }
        lease.release(); service.dispose()
        expect(icons, `${cellsPerCall} cells`).toBe(cellsPerCall) // the full icon path ran on every cell
        expect(counter!.units, `${cellsPerCall} cells`).toBeLessThanOrEqual(CF_LIMITS.activeUnits / 5)
      }
    } finally { injectCfIconSelections(null) }
  }, 60_000)
})

describe('Task 34 (Lesson 9): formula rules keep the largest production call under CF_LIMITS.activeUnits / 5', () => {
  // Four formula rules over a populated 5,000-row column, one of them COUNTIF($A:$A,...). The per-call budget pays the
  // service's own preparation and every per-cell formula call (the bounded calls Task 35 runs inside prepareCf); the
  // snapshot build pays from its attempt budget and the hoist scans from scan budgets, as Ruling S5-HOIST "Budgets" fixes.
  const ROWS_POPULATED = 5_000
  it('1,000 text-path and 256 paint-path cells, four formula rules each, one COUNTIF($A:$A,...)', async () => {
    const { compileCfFormula, isCfFormulaRefusal, cfEvaluationContextFor, cfDocumentEvaluationOf } = await import('../src/xlsx/cf/formula')
    const evaluation = cfEvaluationContextFor(cfDocumentEvaluationOf({ calc: undefined, valuePolicy: 'cached', semantics: { dateSystem: '1900', timeZone: 'UTC' } } as never), () => Date.UTC(2026, 10, 16))
    const all = rect(0, ROWS_POPULATED - 1)
    const texts = ['COUNTIF($A:$A,A1)>1', 'A1>AVERAGE($A:$A)', 'MOD(A1,3)=0', 'AND(A1>10,A1<50)']
    const rules = texts.map((text, i) => {
      const out = compileCfFormula(text, { row: 0, col: 0 }, createCfMemory())
      if (isCfFormulaRefusal(out)) throw new Error(text)
      return { id: i + 1, priority: i + 1, documentOrder: i, stopIfTrue: false, ranges: [all], writes: new Set(['fill']), dxf: { 'fill.pattern': 'solid', 'fill.bg': 'FFFF0000' },
        definition: { kind: 'expression', formula: out.value, sourceType: 'expression', dialect: 'base', formulas: [text] } } as unknown as CfRule
    })
    const rows = Array.from({ length: ROWS_POPULATED }, (_, r) => ({ index: r, cells: [{ ref: `A${r + 1}`, row: r, col: 0, value: (r * 37) % 97, styleIndex: 0, hasCachedValue: true } as XlsxCell] }))
    const s = { name: 'F', sheetId: 'f', rows, cols: [], merges: [], mergeRanges: [], conditionalFormatting: { diagnostics: [], rules } } as unknown as XlsxSheet
    // Task 35: measured through one real prepareCf, whose formula arm now runs every per-cell call (no composed estimate).
    const measure = async (cellsPerCall: number, withFormulas: boolean) => {
      const stamp = stampOf(s), memory = createCfMemory()
      const counter = createCfWorkBudget({ now: frozen(), scan: true, maxUnits: 10_000_000 })
      let scanUnits = 0
      const scan = (): CfWorkBudget => {
        const b = createCfWorkBudget({ now: frozen(), scan: true })
        return { get units() { return b.units }, get remaining() { return b.remaining }, spend(n: number) { scanUnits += n; return b.spend(n) }, resume: () => b.resume() }
      }
      const service = createCfService(s.conditionalFormatting!, memory, { evidence: { allows: () => true }, ...(withFormulas ? { evaluation } : {}), budget: () => counter, statisticsBudget: scan })
      const request = rect(1000, 1000 + cellsPerCall - 1)
      const source = residentSource(s, stamp, memory, 'engine')
      const lease = await service.prepareCf({ stamp, sourceRects: [request], signal: new AbortController().signal, grantBytes: CF_LIMITS.scratchBytes }, source)
      let painted = 0, unresolved = 0
      for (let i = 0; i < cellsPerCall; i++) {
        const o = lease.value.at(1000 + i, 0)
        if (o.kind === 'ready' && Object.keys(o.value.properties).length > 0) painted++
        if (o.kind === 'unresolved' || (o.kind === 'ready' && o.value.unresolvedWrites)) unresolved++
      }
      lease.release(); service.dispose()
      return { units: counter.units, scanUnits, painted, unresolved }
    }
    for (const cellsPerCall of [1000, 256]) {
      const real = await measure(cellsPerCall, true), plain = await measure(cellsPerCall, false)
      // Every cell evaluated: nothing is withheld, and the rules paint some cells.
      expect(real.unresolved, `${cellsPerCall} cells`).toBe(0)
      expect(real.painted, `${cellsPerCall} cells`).toBeGreaterThan(0)
      expect(real.units, `${cellsPerCall} cells`).toBeLessThanOrEqual(CF_LIMITS.activeUnits / 5)
      expect(real.units - plain.units, `${cellsPerCall} cells: the formula calls`).toBeGreaterThan(0)
      console.info(`[calibration] ${cellsPerCall} cells x 4 formula rules: prepareCf pacing ${real.units} units (formula arm ${real.units - plain.units}), scan budgets ${real.scanUnits}`)
    }
  }, 60_000)
})
