// Offline evidence only. No Office automation, input workbooks or source evaluation.
import { createHash } from 'node:crypto'
import { isDeepStrictEqual } from 'node:util'
import { caseAction, caseTable, CASE_CONTEXT, VBA_CASES } from '../tests/helpers/vba-cases'
import hashes from '../tests/helpers/vba-case-hashes.json'
import { BUSINESS_CASES } from '../tests/helpers/vba-business-cases'
import { PROSPECTIVE } from '../tests/helpers/vba-prospective'
import prospectiveHashes from '../tests/helpers/vba-prospective-hashes.json'
import businessHashes from '../tests/helpers/vba-business-hashes.json'

type Value = number | string | boolean | null
type Sheet = { name: string; values: Record<string, Value> }
type Observation = { id: string; sheets: Sheet[]; data: Record<string, string>; lines?: Record<string, string> }
const sha = (s: string) => createHash('sha256').update(s).digest('hex')
function describeCases(cases: typeof VBA_CASES, pins: Record<string, string>) {
  return cases.map(c => ({
    id: c.id, workflow: c.workflow, inputSha256: pins[c.id], sourceSha256: sha(c.source),
    entry: c.entry, target: c.target,
    action: caseAction(c),
    definedNames: c.definedNames ?? [], table: caseTable(c),
    module: CASE_CONTEXT.module, sheet: CASE_CONTEXT.sheet,
    locale: CASE_CONTEXT.locale, dateSystem: c.date1904 ? '1904' : '1900', tolerance: CASE_CONTEXT.tolerance,
    input: c.input, formulas: c.formulas, dateCells: c.dateCells ?? [], outputs: Object.keys(c.changes),
    ...(c.lines ? { lines: { name: c.lines.name, outputs: c.lines.outputs, input: c.lines.input, formulas: c.lines.formulas } } : {}),
  }))
}
export const manifest = describeCases(VBA_CASES, hashes)
const expanded = [...manifest, ...describeCases(BUSINESS_CASES, businessHashes)]
const prospective = describeCases(PROSPECTIVE, prospectiveHashes)
export const prospectiveSuite = { schema: 1, manifestSha256: sha(JSON.stringify(prospective)), cases: prospective }
export const expandedSuite = { schema: 1, manifestSha256: sha(JSON.stringify(expanded)), cases: expanded }
export const suite = { schema: 1, manifestSha256: sha(JSON.stringify(manifest)), cases: manifest }
type CaseIndex = Map<string, typeof manifest[number]>

function check(ok: unknown, label: string): asserts ok {
  if (!ok) throw Error('Invalid VBA evidence: ' + label)
}
function object(value: unknown): asserts value is Record<string, unknown> {
  check(value && typeof value === 'object' && !Array.isArray(value), 'record')
}
function fields(record: unknown, keys: string[]): asserts record is Record<string, unknown> {
  object(record)
  check(isDeepStrictEqual(Object.keys(record).sort(), [...keys].sort()), 'fields')
}
function label(value: unknown): asserts value is string {
  check(typeof value === 'string' && /^[A-Za-z0-9][A-Za-z0-9 ._()+-]{0,79}$/.test(value), 'metadata')
}
function cells(record: unknown, display = false): asserts record is Record<string, Value> {
  object(record)
  for (const [key, value] of Object.entries(record)) {
    const ref = /^([A-Z]{1,3})([1-9][0-9]{0,6})$/.exec(key)
    check(ref && (ref[1].length < 3 || ref[1] <= 'XFD') && Number(ref[2]) <= 1048576, 'address')
    check(typeof value === 'string' ? value.length <= 32768 :
      !display && (value === null || typeof value === 'boolean' || Number.isFinite(value)), 'cell')
  }
}

// Compare the complete recorded surface, including unchanged and neighboring
// cells. Sheet identity, address, scalar type and display text are significant.
function observation(row: unknown, ids: CaseIndex): asserts row is Observation {
  object(row)
  const c = typeof row.id === 'string' && ids.get(row.id)
  check(c && row.id === c.id, 'case')
  fields(row, c.lines ? ['id', 'sheets', 'data', 'lines'] : ['id', 'sheets', 'data'])
  check(Array.isArray(row.sheets) && row.sheets.length === (c.lines ? 2 : 1), 'sheets')
  for (const [i, sheet] of row.sheets.entries()) {
    fields(sheet, ['name', 'values'])
    check(sheet.name === (i ? c.lines?.name : c.sheet), 'sheet')
    cells(sheet.values)
    const text = i ? row.lines : row.data
    cells(text, true)
    const refs = Object.keys(sheet.values)
    check(isDeepStrictEqual(refs.sort(), Object.keys(text).sort()), 'display addresses')
    const required = i ? c.lines! : c
    check([...Object.keys(required.input), ...required.outputs].every(key => Object.prototype.hasOwnProperty.call(text, key)), 'missing cell')
  }
}

type Outcome = 'exact' | 'missing' | 'different'
const counts = () => ({ exact: 0, different: 0, missing: 0 })
const track = () => ({ inputs: counts(), workflows: counts() })

export function compareVba(viewer: unknown, native?: unknown, extended: boolean | 'prospective' = false) {
  const { cases: manifest, manifestSha256 } = extended === 'prospective' ? prospectiveSuite : extended ? expandedSuite : suite
  const ids = new Map(manifest.map(c => [c.id, c]))
  check(ids.size === manifest.length, 'duplicate manifest input')
  fields(viewer, ['schema', 'workerSha256', 'browser', 'cases'])
  label(viewer.browser)
  check(viewer.schema === 1 && typeof viewer.workerSha256 === 'string' && /^[a-f0-9]{64}$/.test(viewer.workerSha256), 'viewer')
  check(Array.isArray(viewer.cases) && viewer.cases.length === manifest.length, 'viewer count')
  const seen = new Map<string, Observation>()
  for (const item of viewer.cases) {
    object(item)
    const { inputSha256, changed, ...row } = item
    observation(row, ids)
    const c = ids.get(row.id)!
    check(c.inputSha256 && inputSha256 === c.inputSha256, 'viewer identity')
    check(Array.isArray(changed) && changed.length, 'overlay')
    const writes = new Set<string>()
    for (const patch of changed) {
      fields(patch, ['sheet', 'address'])
      const sheet = row.sheets.find(s => s.name === patch.sheet)
      check(sheet && typeof patch.address === 'string' && Object.prototype.hasOwnProperty.call(sheet.values, patch.address), 'patch')
      writes.add(sheet.name + '!' + patch.address)
    }
    const expected = c.outputs.map(address => c.sheet + '!' + address)
    if (c.lines) for (const address of c.lines.outputs) expected.push(c.lines.name + '!' + address)
    check(writes.size === changed.length && writes.size === expected.length && expected.every(id => writes.has(id)), 'overlay addresses')
    check(!seen.has(row.id), 'duplicate viewer input')
    seen.set(row.id, row)
  }
  const references = new Map<string, Observation>()
  let office
  if (native !== undefined) {
    fields(native, ['schema', 'manifestSha256', 'platform', 'build', 'locale', 'source', 'cases'])
    check(native.schema === 1 && native.manifestSha256 === manifestSha256, 'manifest')
    label(native.platform)
    label(native.build)
    check(native.locale === CASE_CONTEXT.locale && native.source === 'owner-native-excel-vba', 'source')
    office = { platform: native.platform, build: native.build, locale: native.locale }
    check(Array.isArray(native.cases) && native.cases.length <= manifest.length, 'reference count')
    for (const entry of native.cases) {
      fields(entry, ['inputSha256', 'sourceSha256', 'result'])
      const row = entry.result
      observation(row, ids)
      const c = ids.get(row.id)!
      check(entry.inputSha256 === c.inputSha256 && entry.sourceSha256 === c.sourceSha256, 'case identity')
      check(!references.has(row.id), 'duplicate native input')
      references.set(row.id, row)
    }
  }
  const tracks = { buttons: track(), functions: track() }
  const families = new Map<string, Outcome>()
  const results = manifest.map(c => {
    const actual = seen.get(c.id)!
    const reference = references.get(c.id)
    const outcome: Outcome = !reference ? 'missing' : isDeepStrictEqual(actual, reference) ? 'exact' : 'different'
    const previous = families.get(c.workflow)
    if (!previous || previous === 'exact' || outcome === 'different') families.set(c.workflow, outcome)
    tracks['button' in c.target ? 'buttons' : 'functions'].inputs[outcome]++
    if (!reference) return { id: c.id, outcome, values: outcome, display: outcome }
    const differences = actual.sheets.flatMap(({ name, values }, index) => {
      const other = reference.sheets[index].values
      const shown = index ? actual.lines! : actual.data
      const expected = index ? reference.lines! : reference.data
      return [...new Set([...Object.keys(values), ...Object.keys(other)])].sort().flatMap(address => {
        const value = !Object.is(values[address], other[address]), display = shown[address] !== expected[address]
        return value || display ? [{ sheet: name, address, value, display }] : []
      })
    })
    return { id: c.id, outcome, differences,
      values: differences.some(d => d.value) ? 'different' : 'exact',
      display: differences.some(d => d.display) ? 'different' : 'exact' }
  })
  for (const [name, outcome] of families)
    tracks[name.startsWith('B') ? 'buttons' : 'functions'].workflows[outcome]++
  return { manifestSha256, browser: viewer.browser, workerSha256: viewer.workerSha256, office: office ?? null, tracks, workflows: Object.fromEntries(families), results }
}

// Compare independently of native evidence. A synthetic match must never
// fill a missing native observation or mask a disagreement with one.
export function compareProspective(viewer: unknown, native?: unknown) {
  const comparison = compareVba(viewer, native, 'prospective')
  const cases = new Map((viewer as { cases: Observation[] }).cases.map(item => [item.id, item]))
  const scenarios = new Map<string, { track: string; feature: string; exact: number; different: number }>()
  for (const item of PROSPECTIVE) {
    const actual = cases.get(item.id)!
    const text = Object.fromEntries(Object.entries(item.expected).map(([key, v]) =>
      [key, typeof v === 'boolean' ? String(v).toUpperCase() : String(v)]))
    const row = scenarios.get(item.workflow) ?? { track: caseAction(item), feature: item.entry, exact: 0, different: 0 }
    if (isDeepStrictEqual(actual.sheets, [{ name: 'Data', values: item.expected }]) &&
        isDeepStrictEqual(actual.data, text)) row.exact++
    else row.different++
    scenarios.set(item.workflow, row)
  }
  return { synthetic: Object.fromEntries(scenarios), native: comparison }
}
