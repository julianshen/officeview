import { createHash } from 'node:crypto'
import { it, expect } from 'vitest'
import { Parser } from '../src/worker/vba/parser'
import { OfficePackage } from '../src/core/zip'
import { parseXlsx } from '../src/xlsx/parse'
import { controlsFor } from '../src/xlsx/vba/bindings'
import { WorkbookSnapshot } from '../src/xlsx/vba/overlay'
import { VBA_CASES, buildVbaCase } from './helpers/vba-cases'
import hashes from './helpers/vba-case-hashes.json'

it('pins every workbook once and counts workflow families separately for each track', () => {
  expect(VBA_CASES.map(item => item.id).sort()).toEqual(Object.keys(hashes).sort())
  for (const [track, inputs, families] of [['B', 95, 24], ['F', 103, 25]] as const) {
    const cases = VBA_CASES.filter(item => ('button' in item.target ? 'B' : 'F') === track)
    expect(cases).toHaveLength(inputs)
    expect(new Set(cases.map(item => item.workflow))).toEqual(new Set(Array.from({ length: families }, (_, i) => track + (i + 1))))
  }
})

it.each(VBA_CASES)('preserves the input and entry for $id', async item => {
  const bytes = await buildVbaCase(item)
  expect(createHash('sha256').update(bytes).digest('hex')).toBe(hashes[item.id as keyof typeof hashes])
  const doc = await parseXlsx(await OfficePackage.load(bytes))
  const snapshot = new WorkbookSnapshot(doc)
  const sheet = doc.sheets[0]
  expect(doc.semantics?.dateSystem).toBe(item.date1904 ? '1904' : '1900')
  expect(sheet.rows.flatMap(row => row.cells.filter(c => c.style?.numFmtId === 14).map(c => c.ref))).toEqual(item.dateCells ?? [])
  expect(Object.fromEntries(sheet.rows.flatMap(row => row.cells.map(c => [c.ref, c.value])))).toEqual(item.input)
  if ('button' in item.target) {
    expect(controlsFor(sheet)).toMatchObject([{ label: item.target.button, binding: { name: item.entry.toLowerCase() } }])
  } else {
    const col = item.target.cell.charCodeAt(0) - 65
    const target = { sheet: 0, row: 1, col }
    if (item.lines) {
      expect(doc.sheets[1].name).toBe(item.lines.name)
      expect(Object.fromEntries(doc.sheets[1].rows.flatMap(row => row.cells.map(c => [c.ref, c.value])))).toEqual(item.lines.input)
      const plan = snapshot.reviewChain(target, new Map(), [{ index: 0, name: item.entry, fn: true, rangeArgs: [true] }])
      expect(plan.addresses).toEqual(["'Order Lines'!A2", "'Order Lines'!A3", "'Data'!C2", "'Data'!D2"])
      expect(plan.inputs).toEqual(["'Order Lines'!A2:A3"])
    } else if (item.workflow === 'F25') {
      const plan = snapshot.reviewChain(target, new Map(), [{ index: 0, name: item.entry, fn: true }])
      expect(plan.addresses).toEqual(['B2', 'C2', 'D2', 'E2', 'F2'])
      expect(plan.summaries).toEqual(['AVERAGE', 'MIN', 'MAX', 'COUNT'])
    } else if (item.workflow === 'F24') {
      const plan = snapshot.reviewChain(target, new Map(), [{ index: 0, name: item.entry, fn: true }])
      expect(plan.addresses).toEqual(['C2', 'D2', 'E2', 'F2'])
      expect(plan.rounding).toEqual([
        { fn: 'ROUND', cells: ['C2'] }, { fn: 'ROUNDUP', cells: ['D2'] }, { fn: 'ROUNDDOWN', cells: ['E2'] },
      ])
    } else if (item.workflow === 'F23') {
      const plan = snapshot.reviewChain(target, new Map(), [{ index: 0, name: item.entry, fn: true }])
      expect(plan.addresses).toEqual(['C2', 'D2', 'E2'])
      expect(plan.products).toEqual(['C2'])
      expect(plan.inputs).toEqual(['A2:A5', 'B2:B5'])
    } else if (item.workflow === 'F22') {
      const plan = snapshot.reviewChain(target, new Map(), [{ index: 0, name: item.entry, fn: true }])
      expect(plan.addresses).toEqual(['E2', 'F2', 'G2'])
      expect(plan.inputs).toEqual(['B2:B5', 'C2:C5', 'C2:C4', 'A2:A4'])
      expect(plan.lookups).toEqual(['MATCH'])
      expect(plan.hasIndex).toBe(true)
      expect(plan.xlookups).toEqual([{ cell: 'F2', fallback: 0 }])
      expect(plan.textKeys).toEqual(['D2'])
    } else if (item.workflow === 'F20' || item.workflow === 'F21') {
      const plan = snapshot.reviewChain(target, new Map(), [{ index: 0, name: item.entry, fn: true }])
      expect(plan.addresses).toEqual(['E2', 'F2', 'G2', 'H2', 'I2'])
      expect(plan.aggregates).toEqual(item.workflow === 'F21'
        ? ['AVERAGEIF', 'AVERAGEIFS', 'MINIFS', 'MAXIFS']
        : ['SUMIF', 'COUNTIF', 'SUMIFS', 'COUNTIFS'])
      expect(plan.inputs).toEqual(['A2:A5', 'B2:B5', 'C2:C5'])
      expect(plan.textKeys).toEqual(['D2'])
    } else if (item.workflow === 'F18' || item.workflow === 'F19') {
      const plan = snapshot.reviewChain(target, new Map(), [{ index: 0, name: item.entry, fn: true }])
      expect(plan.addresses).toEqual(['D2', 'E2', 'F2'])
      expect(plan.inputs).toEqual(['A2:A5', 'A2:B5'])
      expect(plan.lookups).toEqual(['MATCH', 'VLOOKUP'])
      expect(plan.textKeys).toEqual(item.workflow === 'F19' ? ['C2'] : [])
    } else if (item.workflow === 'F13' || item.workflow === 'F14' || item.workflow === 'F15' || item.workflow === 'F17') {
      const rangeArgs = item.workflow === 'F15' || item.workflow === 'F17' ? [true, false] : []
      const plan = snapshot.reviewChain(target, new Map(), [{ index: 0, name: item.entry, fn: true, rangeArgs }])
      const outputs = { F13: ['C2', 'D2', 'E2'], F14: ['B2', 'C2', 'D2'], F15: ['C2'], F17: ['C2'] }
      expect(plan.addresses).toEqual(outputs[item.workflow])
      if (item.workflow === 'F15' || item.workflow === 'F17') expect(plan.inputs).toEqual(['A2:A4'])
      expect(plan.functions).toEqual([{ module: 0, name: item.entry }])
    } else expect(snapshot.formula(target, new Map())?.name.toLowerCase()).toBe(item.entry.toLowerCase())
  }
  new Parser().module(new TextEncoder().encode(item.source))
})
